"""
Published Datasource Extraction Module

Contains all logic for extracting, processing, and saving Tableau published datasource metadata to Excel.
"""

import os
import logging
import sys
from typing import Dict, List, Any, Optional, Union, Tuple
import zipfile
import tempfile
import shutil
import xml.etree.ElementTree as ET
import tableauserverclient as TSC
import pandas as pd
from datetime import datetime
from dataclasses import dataclass

# Add the parent directory to the path to allow relative imports
sys.path.append(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# Import the MetadataExcelGenerator from the metadata_excel_generator module
from Modules.metadata_excel_generator import save_metadata_to_excel
from Modules.xml_utils import parse_xml, xpath, get_attr
from Modules.published_ds_xml import (
    download_datasource_content,
    parse_xml_root as pdx_parse_xml_root,
    extract_connection_attrs as pdx_extract_connection_attrs,
    extract_tables_and_fields as pdx_extract_tables_and_fields,
)
from Modules.published_ds_excel import (
    prepare_summary_rows,
    prepare_datasource_rows,
    prepare_tables_rows,
    prepare_columns_rows,
    prepare_relationship_rows,
    prepare_worksheets_rows,
    prepare_sheet_filters_rows,
    prepare_source_filters_rows,
)
from Modules.utils import load_config

# Set up logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class PublishedDataSourceExtractor:
    """Extracts metadata from published data sources in Tableau Server/Online."""
    
    def __init__(
        self,
        server_url: str,
        username: str = "",
        password: str = "",
        site_id: str = "",
        pat_name: Optional[str] = None,
        pat_secret: Optional[str] = None,
        auth_mode: str = "pat",  # default to PAT to align with project config
    ):
        """
        Initialize the extractor with Tableau Server connection details.
        
        Args:
            server_url: Tableau Server URL
            username: Username for authentication (for username/password auth)
            password: Password for authentication (for username/password auth)
            site_id: Site ID (empty string for default site)
            pat_name: Personal Access Token name (for PAT auth)
            pat_secret: Personal Access Token secret (for PAT auth)
            auth_mode: Authentication mode: 'pat' or 'user'
        """
        self.server_url = server_url
        self.username = username
        self.password = password
        self.site_id = site_id
        self.pat_name = pat_name
        self.pat_secret = pat_secret
        self.auth_mode = (auth_mode or "pat").lower()
        self.server = None
        self.auth = None
        
    def connect(self) -> bool:
        """Establish connection to Tableau Server."""
        try:
            self.server = TSC.Server(self.server_url, use_server_version=True)
            # Choose auth based on mode and available creds
            if self.auth_mode == "pat":
                # If PAT not provided explicitly, try loading from config
                pat_name = self.pat_name
                pat_secret = self.pat_secret
                if not pat_name or not pat_secret:
                    try:
                        cfg = load_config()
                        pat_name = pat_name or cfg.get("pat_name")
                        pat_secret = pat_secret or cfg.get("pat_secret")
                        # Prefer site from constructor, else config
                        if not self.site_id:
                            self.site_id = cfg.get("site_id", "")
                        if not self.server_url:
                            self.server_url = cfg.get("server_url", self.server_url)
                    except Exception:
                        pass
                if not pat_name or not pat_secret:
                    raise ValueError("PAT credentials not provided and not found in config.")
                self.auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, self.site_id)
            else:
                if not self.username or not self.password:
                    raise ValueError("Username/password not provided for user auth mode.")
                self.auth = TSC.TableauAuth(self.username, self.password, site_id=self.site_id)
            self.server.auth.sign_in(self.auth)
            logging.info(f"Successfully connected to Tableau Server: {self.server_url}")
            return True
        except Exception as e:
            logging.error(f"Failed to connect to Tableau Server: {e}")
            return False
    
    def disconnect(self):
        """Disconnect from Tableau Server."""
        if self.server and self.auth:
            try:
                self.server.auth.sign_out()
                logging.info("Disconnected from Tableau Server")
            except Exception as e:
                logging.error(f"Error during disconnect: {e}")
    
    def _extract_relationships_from_xml(self, relationships_xml: str) -> List[Dict[str, Any]]:
        """
        Extract relationships from the XML representation of a datasource.
        
        Args:
            relationships_xml: XML string containing relationship definitions
            
        Returns:
            List of relationship dictionaries with extracted information
        """
        relationships: List[Dict[str, Any]] = []
        try:
            # Normalize input to an element with namespaces stripped
            if isinstance(relationships_xml, str):
                root = parse_xml(relationships_xml, from_file=False)
            else:
                # Assume it's an Element-like; convert to string then parse for consistency
                try:
                    import xml.etree.ElementTree as _ET
                    root = parse_xml(_ET.tostring(relationships_xml, encoding='utf-8'), from_file=False)  # type: ignore
                except Exception:
                    root = relationships_xml

            # Prefer explicit <relationship> nodes, but also handle legacy <join>/<relation>
            rel_nodes = xpath(root, './/relationship') or []
            join_nodes = xpath(root, './/join') or xpath(root, './/relation') or []

            # Parse relationships model
            for rel_elem in rel_nodes:
                try:
                    rel_data: Dict[str, Any] = {
                        'id': get_attr(rel_elem, 'id', f"rel_{len(relationships)}"),
                        'name': get_attr(rel_elem, 'name', f'Relationship {len(relationships)}'),
                        'type': get_attr(rel_elem, 'type', 'relationship'),
                        'join_type': get_attr(rel_elem, 'join-type', get_attr(rel_elem, 'join_type', 'inner')).lower().capitalize(),
                        'cardinality': (get_attr(rel_elem, 'cardinality', 'many-to-many') or 'many-to-many').replace('-', ' ').title(),
                        'is_active': str(get_attr(rel_elem, 'active', 'true')).lower() == 'true',
                        'is_required': str(get_attr(rel_elem, 'required', 'false')).lower() == 'true',
                        'created': get_attr(rel_elem, 'created', ''),
                        'modified': get_attr(rel_elem, 'modified', ''),
                    }
                    # Extract table references and columns
                    for table_ref in xpath(rel_elem, './/table-reference'):
                        table_type = (get_attr(table_ref, 'type', 'from') or 'from').lower()
                        table_name = get_attr(table_ref, 'table', 'N/A')
                        cols = [get_attr(col, 'column', 'N/A') for col in xpath(table_ref, './/column-reference') if get_attr(col, 'column')]
                        if table_type == 'from':
                            rel_data['from_table'] = table_name
                            if cols:
                                rel_data['from_columns'] = cols
                        else:
                            rel_data['to_table'] = table_name
                            if cols:
                                rel_data['to_columns'] = cols
                    relationships.append(rel_data)
                except Exception as e:
                    logging.warning(f"Error parsing <relationship>: {e}")

            # Parse legacy joins as relationships too
            for join in join_nodes:
                try:
                    rel_data = {
                        'id': get_attr(join, 'id', f"join_{len(relationships)}"),
                        'name': get_attr(join, 'name', f'Join {len(relationships)}'),
                        'type': 'Join',
                        'join_type': get_attr(join, 'type', 'inner').lower().capitalize(),
                        'cardinality': 'Unknown',
                        'is_active': True,
                        'is_required': False,
                        'created': '',
                        'modified': ''
                    }
                    # Attempt to infer left/right tables and columns
                    left = xpath(join, './/left') or []
                    right = xpath(join, './/right') or []
                    if left:
                        tbl = xpath(left[0], './/table')
                        if tbl:
                            rel_data['from_table'] = get_attr(tbl[0], 'name', 'N/A')
                    if right:
                        tbl = xpath(right[0], './/table')
                        if tbl:
                            rel_data['to_table'] = get_attr(tbl[0], 'name', 'N/A')
                    # Conditions (simple case)
                    expr = xpath(join, './/clause') or xpath(join, './/expression')
                    if expr:
                        rel_data['from_columns'] = [get_attr(expr[0], 'key', 'N/A')] if get_attr(expr[0], 'key') else []
                    relationships.append(rel_data)
                except Exception as e:
                    logging.warning(f"Error parsing legacy <join>/<relation>: {e}")

        except Exception as e:
            logging.error(f"Error parsing relationships XML: {str(e)}")

        return relationships
    
    def _extract_connection_attrs_from_file(self, datasource_obj: Any) -> Dict[str, Any]:
        """Download the datasource and parse connection attributes via helper module."""
        if not self.server:
            return {}
        try:
            xml_bytes = download_datasource_content(self.server, datasource_obj)
            if not xml_bytes:
                return {}
            root = pdx_parse_xml_root(xml_bytes)
            return pdx_extract_connection_attrs(root) if root is not None else {}
        except Exception as e:
            logging.debug(f"_extract_connection_attrs_from_file unexpected error: {e}")
            return {}
    
    def _extract_tables_and_fields_from_file(self, datasource_obj: Any) -> Tuple[Dict[str, Dict[str, Any]], List[Dict[str, Any]]]:
        """Download the datasource and extract tables and fields via helper module."""
        if not self.server:
            return {}, []
        try:
            xml_bytes = download_datasource_content(self.server, datasource_obj)
            if not xml_bytes:
                return {}, []
            root = pdx_parse_xml_root(xml_bytes)
            if root is None:
                return {}, []
            return pdx_extract_tables_and_fields(root)
        except Exception as e:
            logging.debug(f"_extract_tables_and_fields_from_file unexpected error: {e}")
            return {}, []
        
    def extract_all_datasources(self) -> List[Dict[str, Any]]:
        """Extract metadata from all published data sources with structured output for Excel."""
        if not self.server:
            logging.error("Not connected to Tableau Server")
            return []

        all_datasources_metadata = []
        site_name = self.site_id if self.site_id else 'Default'

        try:
            # Get all data sources
            all_datasources, _ = self.server.datasources.get()
            logging.info(f"Found {len(all_datasources)} published data sources")

            for datasource in all_datasources:
                try:
                    # Get detailed information for each data source
                    # Populate connections is supported
                    self.server.datasources.populate_connections(datasource)
                    # populate_fields is not available in tableauserverclient 0.38 for datasources; skip gracefully
                    
                    # Initialize and extract relationships for this datasource
                    relationships = []
                    try:
                        # For Tableau Server 2020.2+ with REST API 3.10+, we can get relationships
                        if hasattr(datasource, 'relationships') and datasource.relationships:
                            for rel in datasource.relationships:
                                relationships.append({
                                    'id': getattr(rel, 'id', f"rel_{len(relationships)}"),
                                    'name': getattr(rel, 'name', f'Relationship {len(relationships)}'),
                                    'type': 'Relationship',
                                    'join_type': getattr(rel, 'join_type', 'inner').lower().capitalize(),
                                    'cardinality': getattr(rel, 'cardinality', 'many-to-many').replace('-', ' ').title(),
                                    'is_active': getattr(rel, 'is_active', True),
                                    'is_required': getattr(rel, 'is_required', False),
                                    'created': getattr(rel, 'created_at', ''),
                                    'updated': getattr(rel, 'updated_at', ''),
                                })
                        # If no relationships found, try to extract from XML if available
                        if not relationships and hasattr(datasource, '_relationships_xml'):
                            relationships = self._extract_relationships_from_xml(datasource._relationships_xml)
                    except Exception as e:
                        logging.warning(f"Could not extract relationships for datasource {datasource.name}: {str(e)}")
                        relationships = []

                    # Get project information (use attribute if available; Projects.get_by_id not available in TSC 0.38)
                    project_name = getattr(datasource, 'project_name', 'N/A')
                    
                    # Set site name
                    site_name = self.site_id if self.site_id else ''
                    
                    # Initialize datasource metadata
                    ds_metadata = {
                        'datasource_info': {
                            'id': datasource.id,
                            'name': datasource.name,
                            'content_url': datasource.content_url,
                            'created_at': str(datasource.created_at) if hasattr(datasource, 'created_at') else 'N/A',
                            'updated_at': str(datasource.updated_at) if hasattr(datasource, 'updated_at') else 'N/A',
                            'project_id': datasource.project_id,
                            'project_name': project_name,
                            'site_name': site_name,
                            'is_certified': getattr(datasource, 'is_certified', False),
                            'certification_note': getattr(datasource, 'certification_note', ''),
                            'tags': [tag.label for tag in getattr(datasource, 'tags', [])],
                            'description': getattr(datasource, 'description', '')
                        },
                        'connections': [],
                        'tables': {},
                        'fields': [],
                        'downstream_sheets': []  # to be filled using Metadata API
                    }

                    # Process connections
                    if hasattr(datasource, 'connections') and datasource.connections:
                        # Attempt deep attribute extraction from the datasource file to backfill missing fields
                        xml_conn_attrs = self._extract_connection_attrs_from_file(datasource) or {}
                        def pick(*vals):
                            for v in vals:
                                if v not in (None, '', 'N/A'):
                                    return v
                            return 'N/A'
                        for conn in datasource.connections:
                            connection_data = {
                                'id': getattr(conn, 'id', 'N/A'),
                                'connection_type': pick(getattr(conn, 'connection_type', None), xml_conn_attrs.get('connection_type'), xml_conn_attrs.get('class')),
                                'server_address': pick(getattr(conn, 'server_address', None), xml_conn_attrs.get('server')),
                                'server_port': pick(getattr(conn, 'server_port', None), xml_conn_attrs.get('port')),
                                'username': pick(getattr(conn, 'username', None), xml_conn_attrs.get('username')),
                                'dbname': pick(getattr(conn, 'dbname', None), xml_conn_attrs.get('dbname'), xml_conn_attrs.get('database')),
                                'schema': pick(getattr(conn, 'schema', None), xml_conn_attrs.get('schema')),
                                'query_band': pick(getattr(conn, 'query_band', None)),
                                'ssl_mode': pick(getattr(conn, 'ssl_mode', None)),
                                'service': pick(getattr(conn, 'service', None), xml_conn_attrs.get('sid'), xml_conn_attrs.get('service_name')),
                                'db_class': pick(getattr(conn, 'db_class', None), xml_conn_attrs.get('class')),
                                'db_version': pick(getattr(conn, 'db_version', None)),
                                'warehouse': pick(getattr(conn, 'warehouse', None), xml_conn_attrs.get('warehouse'), xml_conn_attrs.get('wh'))
                            }
                            ds_metadata['connections'].append(connection_data)
                    # If still no connections, create one from XML fallback
                    if not ds_metadata['connections']:
                        xml_conn_attrs = self._extract_connection_attrs_from_file(datasource) or {}
                        if xml_conn_attrs:
                            ds_metadata['connections'].append({
                                'id': 'xml_fallback',
                                'connection_type': xml_conn_attrs.get('connection_type', 'N/A'),
                                'server_address': xml_conn_attrs.get('server', 'N/A'),
                                'server_port': xml_conn_attrs.get('port', 'N/A'),
                                'username': xml_conn_attrs.get('username', 'N/A'),
                                'dbname': xml_conn_attrs.get('dbname', xml_conn_attrs.get('database', 'N/A')),
                                'schema': xml_conn_attrs.get('schema', 'N/A'),
                                'query_band': 'N/A',
                                'ssl_mode': 'N/A',
                                'service': xml_conn_attrs.get('service', xml_conn_attrs.get('sid', xml_conn_attrs.get('service_name', 'N/A'))),
                                'db_class': xml_conn_attrs.get('class', 'N/A'),
                                'db_version': 'N/A',
                                'warehouse': xml_conn_attrs.get('warehouse', xml_conn_attrs.get('wh', 'N/A')),
                            })
                    
                    # Process fields (columns)
                    if hasattr(datasource, 'fields') and datasource.fields:
                        for field in datasource.fields:
                            field_data = {
                                'id': field.id,
                                'name': field.name,
                                'description': getattr(field, 'description', ''),
                                'data_type': getattr(field, 'datatype', 'N/A'),
                                'role': getattr(field, 'role', 'N/A'),
                                'aggregation': getattr(field, 'aggregation', 'N/A'),
                                'default_format': getattr(field, 'default_format', ''),
                                'calculation': getattr(field, 'calculation', None),
                                'is_hidden': getattr(field, 'is_hidden', False),
                                'table': {
                                    'name': getattr(field, 'table_name', 'N/A'),
                                    'type': getattr(field, 'table_type', 'Table')
                                } if hasattr(field, 'table_name') else None
                            }
                            ds_metadata['fields'].append(field_data)
                            if hasattr(field, 'table_name') and getattr(field, 'table_name'):
                                table_key = f"{field.table_name}_{getattr(field, 'table_type', 'Table')}"
                                if table_key not in ds_metadata['tables']:
                                    ds_metadata['tables'][table_key] = {
                                        'name': getattr(field, 'table_name', 'N/A'),
                                        'type': getattr(field, 'table_type', 'Table'),
                                        'connection_type': ds_metadata['connections'][0]['connection_type'] if ds_metadata['connections'] else 'N/A',
                                        'database': ds_metadata['connections'][0]['dbname'] if ds_metadata['connections'] else 'N/A',
                                        'schema': ds_metadata['connections'][0]['schema'] if ds_metadata['connections'] else 'N/A'
                                    }
                    # If fields still empty, fallback to parsing the datasource file
                    if not ds_metadata['fields']:
                        tables_from_file, fields_from_file = self._extract_tables_and_fields_from_file(datasource)
                        if fields_from_file:
                            ds_metadata['fields'].extend(fields_from_file)
                        # Merge tables from file regardless
                        if tables_from_file:
                            for key, tinfo in tables_from_file.items():
                                if key not in ds_metadata['tables']:
                                    ds_metadata['tables'][key] = tinfo
                        # merge tables
                        for k, v in tables_from_file.items():
                            if k not in ds_metadata['tables']:
                                # try enriching from connection info if available
                                if ds_metadata['connections']:
                                    v = {
                                        **v,
                                        'connection_type': ds_metadata['connections'][0].get('connection_type', v.get('connection_type', 'N/A')),
                                        'database': ds_metadata['connections'][0].get('dbname', v.get('database', 'N/A')),
                                        'schema': ds_metadata['connections'][0].get('schema', v.get('schema', 'N/A')),
                                    }
                                ds_metadata['tables'][k] = v
                    
                    # Fetch downstream workbooks and sheets via Metadata API (GraphQL)
                    try:
                        gql = (
                            "query($id: ID!) {\n"
                            "  datasource(id: $id) {\n"
                            "    downstreamWorkbooks(first: 200) {\n"
                            "      nodes {\n"
                            "        name\n"
                            "        projectName\n"
                            "        sheets(first: 500) {\n"
                            "          nodes {\n"
                            "            name\n"
                            "            sheetType\n"
                            "          }\n"
                            "        }\n"
                            "      }\n"
                            "    }\n"
                            "  }\n"
                            "}"
                        )
                        variables = {"id": datasource.id}
                        # TSC supports Metadata API via server.metadata.query
                        resp = None
                        if hasattr(self.server, 'metadata') and hasattr(self.server.metadata, 'query'):
                            resp = self.server.metadata.query(gql, variables)
                        if resp and isinstance(resp, dict):
                            ds_node = resp.get('data', {}).get('datasource', {})
                            wbs = ds_node.get('downstreamWorkbooks', {}).get('nodes', []) if ds_node else []
                            for wb in wbs:
                                wb_name = wb.get('name', 'N/A')
                                sheets = wb.get('sheets', {}).get('nodes', [])
                                for sh in sheets:
                                    ds_metadata['downstream_sheets'].append({
                                        'Workbook Name': wb_name,
                                        'File Type': 'Published Datasource',
                                        'Worksheet Name': sh.get('name', 'N/A'),
                                        'Used Column': 'N/A',
                                        'Visual type': sh.get('sheetType', 'N/A'),
                                        'Dashboard': 'N/A'
                                    })
                        else:
                            logging.info("Metadata API not available or returned no data for downstream sheets.")
                    except Exception as e:
                        logging.warning(f"Metadata API query failed for datasource {datasource.name}: {str(e)}")

                    # Log summary counts for this datasource before storing
                    try:
                        tcnt = len(ds_metadata.get('tables') or {}) if isinstance(ds_metadata.get('tables'), dict) else len(ds_metadata.get('tables') or [])
                        fcnt = len(ds_metadata.get('fields') or [])
                        ccnt = len(ds_metadata.get('connections') or [])
                        logging.info(f"Datasource '{datasource.name}': connections={ccnt}, tables={tcnt}, fields={fcnt}, relationships={len(ds_metadata.get('relationships') or [])}")
                    except Exception:
                        pass

                    all_datasources_metadata.append(ds_metadata)
                    
                except Exception as e:
                    logging.error(f"Error processing datasource {getattr(datasource, 'name', 'Unknown')}: {str(e)}")
                    continue
                    
        except Exception as e:
            logging.error(f"Error retrieving data sources: {str(e)}")
            import traceback
            traceback.print_exc()

        return all_datasources_metadata

# NOTE: Some columns (Warehouse, Table Name, Table Type, Field Type, Formula) may be N/A for certain connections or fields due to Tableau REST API limitations. Richer metadata (e.g., formulas, worksheet relationships) is not available for published datasources via the API.



# === Excel Sheet Preparation Helpers ===

def _prepare_summary_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare summary data for the Summary sheet with statistics about the published datasources.
    ...
    """
    if not metadata:
        return []
    # [Helper logic here — unchanged, move from below]
    # ...
    # [copy full function body from below]
    # ...
    return summary_data

def _prepare_relationships_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare relationships data for the Relationships sheet in the Excel export.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List of dictionaries with EXACT columns requested for Relationships sheet:
        - Relationships ID
        - Relationship Name
        - Source Table
        - Target Table
        - Join Type
        - Cardinality
        - Relationship Type
    """
    relationships = []
    
    for ds_metadata in metadata:
        try:
            ds_info = ds_metadata.get('datasource_info', {})
            ds_name = ds_info.get('name', 'Unnamed Datasource')
            
            # Try to get relationships from the metadata if available
            if 'relationships' in ds_metadata and isinstance(ds_metadata['relationships'], list):
                for rel in ds_metadata['relationships']:
                    if not isinstance(rel, dict):
                        continue
                        
                    # Extract basic relationship info
                    rel_id = rel.get('id', f"rel_{len(relationships)}")
                    rel_name = rel.get('name', f'Relationship {len(relationships)}')
                    rel_type = rel.get('type', 'relationship').lower()

                    join_type = rel.get('join_type', 'inner').title()
                    cardinality = rel.get('cardinality', 'Many to Many')

                    from_table = rel.get('from_table', rel.get('primary_table', 'N/A'))
                    to_table = rel.get('to_table', rel.get('foreign_table', 'N/A'))

                    # Map to EXACT requested columns
                    relationships.append({
                        'Relationships ID': rel_id,
                        'Relationship Name': rel_name,
                        'Source Table': from_table,
                        'Target Table': to_table,
                        'Join Type': join_type,
                        'Cardinality': cardinality,
                        'Relationship Type': 'Relationship' if rel_type == 'relationship' else 'Join',
                    })
            
            # If no relationships found, add a placeholder row
            if not relationships:
                relationships.append({
                    'Relationships ID': 'N/A',
                    'Relationship Name': 'No relationships found',
                    'Source Table': 'N/A',
                    'Target Table': 'N/A',
                    'Join Type': 'N/A',
                    'Cardinality': 'N/A',
                    'Relationship Type': 'N/A',
                })
                
        except Exception as e:
            logging.error(f"Error processing relationships for datasource: {str(e)}")
            relationships.append({
                'Workbook Name': ds_metadata.get('datasource_info', {}).get('name', 'Unknown Datasource'),
                'File Type': 'tdsx',
                'Error': f"Error processing relationships: {str(e)}"
            })
    
    return relationships

def _prepare_worksheets_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare worksheets data for the Worksheets sheet.
    ...
    """
    return []

def _prepare_sheet_filters_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare sheet filters data for the Sheet level filters sheet.
    ...
    """
    return []

def _prepare_source_filters_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare source filters data for the Source level filters sheet.
    ...
    """
    return []

def _prepare_datasource_data_for_excel(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Prepare data source information for the Data Source sheet."""
    result = []
    for ds in metadata:
        ds_info = ds['datasource_info']
        conn_info = ds['connections'][0] if ds['connections'] else {}
        result.append({
            'Datasource ID': ds_info.get('id', 'N/A'),
            'Datasource Name': ds_info.get('name', 'N/A'),
            'Content URL': ds_info.get('content_url', 'N/A'),
            'Project Name': ds_info.get('project_name', 'N/A'),
            'Site Name': ds_info.get('site_name', 'N/A'),
            'Connection Type': conn_info.get('connection_type', 'N/A'),
            'Server': conn_info.get('server_address', 'N/A'),
            'Port': conn_info.get('server_port', 'N/A'),
            'Database': conn_info.get('dbname', 'N/A'),
            'Schema': conn_info.get('schema', 'N/A'),
            'Username': conn_info.get('username', 'N/A'),
            'Warehouse': conn_info.get('warehouse', 'N/A'),
            'Service': conn_info.get('service', 'N/A'),
            'Is Certified': 'Yes' if ds_info.get('is_certified', False) else 'No',
            'Certification Note': ds_info.get('certification_note', ''),
            'Created At': ds_info.get('created_at', 'N/A'),
            'Updated At': ds_info.get('updated_at', 'N/A'),
            'Tags': ', '.join(ds_info.get('tags', [])),
            'Description': ds_info.get('description', 'N/A')
        })
    return result

def _prepare_columns_data_for_excel(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare column information for the Columns sheet.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List of dictionaries with column information
    """
    result = []
    for ds in metadata:
        ds_info = ds.get('datasource_info', {})
        fields = ds.get('fields', [])
        
        # If no fields found, add a default entry
        if not fields:
            result.append({
                'Workbook Name': ds_info.get('name', 'N/A'),
                'File Type': 'Published Datasource',
                'Data Source Name': ds_info.get('name', 'N/A'),
                'From Table': 'N/A',
                'Field Name': 'N/A',
                'Field Type': 'N/A',
                'Measure/Attribute': 'N/A',
                'formula': 'N/A'
            })
        else:
            for field in fields:
                table_name = field.get('table', {}).get('name', 'N/A') if isinstance(field.get('table'), dict) else 'N/A'
                data_type = field.get('data_type', 'N/A')
                
                # Determine if the field is a measure or attribute
                role = field.get('role', '').lower()
                measure_or_attr = 'Measure' if role == 'measure' else 'Attribute'
                
                result.append({
                    'Workbook Name': ds_info.get('name', 'N/A'),
                    'File Type': 'Published Datasource',
                    'Data Source Name': ds_info.get('name', 'N/A'),
                    'From Table': table_name,
                    'Field Name': field.get('name', 'N/A'),
                    'Field Type': data_type,
                    'Measure/Attribute': measure_or_attr,
                    'formula': field.get('calculation', '') or ''
                })
    
    # Ensure we always return at least one row to maintain the sheet structure
    return result if result else [{
        'Workbook Name': 'N/A',
        'File Type': 'Published Datasource',
        'Data Source Name': 'N/A',
        'From Table': 'N/A',
        'Field Name': 'N/A',
        'Field Type': 'N/A',
        'Measure/Attribute': 'N/A',
        'formula': 'N/A'
    }]


def save_to_excel(metadata: List[Dict[str, Any]], output_path: str) -> str:
    """
    Save the extracted metadata to an Excel file using the unified backend.
    
    Args:
        metadata: List of metadata dictionaries (should be in the new structured format)
        output_path: Path where the Excel file will be saved
        
    Returns:
        str: Path to the created Excel file
    """
    logger = logging.getLogger(__name__)
    logger.info(f"Starting save_to_excel with output path: {output_path}")
    logger.debug(f"Input metadata type: {type(metadata)}, length: {len(metadata) if hasattr(metadata, '__len__') else 'N/A'}")
    if hasattr(metadata, '__len__') and len(metadata) > 0:
        logger.debug(f"First item type: {type(metadata[0])}")
        logger.debug(f"First item keys: {list(metadata[0].keys()) if hasattr(metadata[0], 'keys') else 'N/A'}")
    try:
        # Ensure the output directory exists
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        
        # Normalize our internal metadata to the structure expected by metadata preparers
        def _normalize_for_preparer(ds: Dict[str, Any]) -> Dict[str, Any]:
            ds_info = ds.get('datasource_info', {}) if isinstance(ds, dict) else {}
            norm: Dict[str, Any] = {
                'id': ds_info.get('id', ds.get('id', '')),
                'name': ds_info.get('name', ds.get('name', '')),
                'description': ds_info.get('description', ''),
                'created': ds_info.get('created_at') or ds_info.get('created') or '',
                'updated': ds_info.get('updated_at') or ds_info.get('updated') or '',
            }
            # Connection: use first connection if present
            conn = {}
            if isinstance(ds.get('connections'), list) and ds['connections']:
                conn = dict(ds['connections'][0])
            # Also merge xml-derived attrs if we stashed them somewhere (we didn't persist separately), keep as-is
            # Map to expected keys
            norm['connection'] = {
                'class': conn.get('connection_type', conn.get('db_class', 'Unknown')),
                'server': conn.get('server_address', ''),
                'port': conn.get('server_port', ''),
                'username': conn.get('username', ''),
                'schema': conn.get('schema', ''),
                'dbname': conn.get('dbname', conn.get('database', '')),
                'service': conn.get('service', ''),
                'warehouse': conn.get('warehouse', ''),
                'dbclass': conn.get('db_class', ''),
            }
            # Build tables list with columns grouped from fields
            tables_index: Dict[str, Dict[str, Any]] = {}
            # Start from our 'tables' dict if present
            if isinstance(ds.get('tables'), dict):
                for k, t in ds['tables'].items():
                    if not isinstance(t, dict):
                        continue
                    key = f"{t.get('name','N/A')}|{t.get('type','Table')}"
                    tables_index[key] = {
                        'id': key,
                        'name': t.get('name', 'N/A'),
                        'type': t.get('type', 'Table'),
                        'schema': t.get('schema', conn.get('schema', '')),
                        'connection': {
                            'class': norm['connection'].get('class', ''),
                            'server': norm['connection'].get('server', ''),
                            'dbname': norm['connection'].get('dbname', ''),
                        },
                        'columns': []
                    }
            # Add fields as columns under their table
            if isinstance(ds.get('fields'), list):
                for f in ds['fields']:
                    if not isinstance(f, dict):
                        continue
                    tname = None
                    if isinstance(f.get('table'), dict):
                        tname = f['table'].get('name')
                    # Fallback to attributes
                    if not tname:
                        tname = f.get('table_name')
                    ttype = 'Table'
                    key = f"{tname or 'N/A'}|{ttype}"
                    if key not in tables_index:
                        tables_index[key] = {
                            'id': key,
                            'name': tname or 'N/A',
                            'type': ttype,
                            'schema': conn.get('schema', ''),
                            'connection': {
                                'class': norm['connection'].get('class', ''),
                                'server': norm['connection'].get('server', ''),
                                'dbname': norm['connection'].get('dbname', ''),
                            },
                            'columns': []
                        }
                    tables_index[key]['columns'].append({
                        'id': f.get('id', f.get('name', '')),
                        'name': f.get('name', ''),
                        'data_type': f.get('data_type', f.get('datatype', '')),
                        'role': f.get('role', ''),
                        'aggregation': f.get('aggregation', ''),
                        'default_format': f.get('default_format', ''),
                        'calculation': f.get('calculation'),
                        'is_hidden': f.get('is_hidden', False),
                        'description': f.get('description', ''),
                    })
            norm['tables'] = list(tables_index.values())
            # Basic extract placeholder
            norm['extract'] = {'has_extract': False}
            return norm

        normalized_list = []
        for ds in (metadata or []):
            try:
                normalized_list.append(_normalize_for_preparer(ds))
            except Exception as e:
                logging.debug(f"Normalization failed for a datasource: {e}")
                normalized_list.append(ds)

        # Convert to structure expected by prepare_metadata
        combined_metadata = {
            'datasources': normalized_list,
            'type': 'published_datasource',
            'name': 'Published Datasources',
            'created': datetime.now().isoformat(),
            'version': '1.0'
        }
        # Debug: log basic counts of normalized content
        try:
            logger.info(f"Normalized for preparer: {len(normalized_list)} datasources")
            # Sample one datasource structure (keys only) to avoid large logs
            if normalized_list:
                sample_keys = list(normalized_list[0].keys())
                logger.debug(f"Sample normalized datasource keys: {sample_keys}")
                tcnt = len(normalized_list[0].get('tables', [])) if isinstance(normalized_list[0].get('tables'), list) else 'N/A'
                logger.debug(f"Sample normalized table count: {tcnt}")
        except Exception:
            pass
        
        # Use the modular prepare_metadata function (relative import)
        try:
            from .metadata_preparer import prepare_metadata
            logger.info("Preparing metadata using metadata_preparer.prepare_metadata")
            prepared_data = prepare_metadata(combined_metadata, 'published_datasources', 'datasource')
            logger.debug(f"prepare_metadata returned data with keys: {list(prepared_data.keys()) if prepared_data else 'None'}")
        except Exception as e:
            logger.error(f"Error in prepare_metadata: {str(e)}", exc_info=True)
            # Create a minimal valid structure to prevent crashes
            prepared_data = {
                'Summary': [],
                'Data Source': [],
                'Tables': [],
                'Columns': [],
                'Relationships': [],
                'Worksheets': [],
                'Sheet Level Filters': [],
                'Source Level Filters': []
            }
        # Removed debug JSON writes before fallbacks by request

        # Fallback population: compute or rebuild key sheets when empty or missing critical fields
        try:
            def _ensure_list(x):
                if x is None:
                    return []
                return x if isinstance(x, list) else [x]

            def _robust_ds_name(ds: dict) -> str:
                di = (ds or {}).get('datasource_info') or {}
                return (
                    di.get('name') or ds.get('name') or di.get('caption') or di.get('content_url') or di.get('id') or ds.get('id')
                    or os.path.splitext(os.path.basename(output_path))[0]
                    or 'N/A'
                )

            def _missing_critical(sheet: str, rows: list) -> bool:
                try:
                    if not rows:
                        return True
                    if sheet == 'Tables':
                        for r in rows:
                            if not isinstance(r, dict):
                                continue
                            if not (str(r.get('Data Source Name') or r.get('Datasource') or r.get('Data Source') or r.get('Data Source Caption') or '').strip()):
                                return True
                            if not (str(r.get('Table Name') or r.get('From Table') or r.get('Table') or '').strip()):
                                return True
                        return False
                    if sheet == 'Columns':
                        for r in rows:
                            if not isinstance(r, dict):
                                continue
                            if not (str(r.get('Data Source Name') or r.get('Datasource') or r.get('Data Source') or r.get('Data Source Caption') or '').strip()):
                                return True
                            if not (str(r.get('From Table') or r.get('Table') or r.get('Table Name') or '').strip()):
                                return True
                            if not (str(r.get('Field Name') or r.get('Field') or r.get('Column Name') or '').strip()):
                                return True
                        return False
                    return False
                except Exception:
                    return True

            # Summary (legacy single-row schema)
            if not prepared_data.get('Summary'):
                try:
                    prepared_data['Summary'] = prepare_summary_rows(metadata)
                    logging.info(f"Populated 'Summary' with {len(prepared_data['Summary'])} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Summary: {e}")

            # Data Source (map to legacy minimal headers). If empty, build from XML/REST.
            if not prepared_data.get('Data Source'):
                try:
                    ds_rows = prepare_datasource_rows(metadata)
                    # Map to legacy minimal headers expected in Excel
                    mapped = []
                    for row in _ensure_list(ds_rows):
                        # Accept multiple key variants
                        dbname_v = row.get('dbname') or row.get('Database') or row.get('DB Name')
                        schema_v = row.get('schema') or row.get('Schema')
                        service_v = row.get('service') or row.get('Service')
                        username_v = row.get('username') or row.get('Username') or row.get('User')
                        warehouse_v = row.get('warehouse') or row.get('Warehouse')
                        server_v = row.get('server') or row.get('Server') or row.get('host')
                        port_v = row.get('port') or row.get('Port') or row.get('tcp port')
                        conn_type_v = row.get('Connection Type') or row.get('connection_type') or row.get('class') or row.get('Type')
                        ds_cap = row.get('Datasource Name') or row.get('Data Source Name') or row.get('Data Source Caption')
                        wb_name = ds_cap or row.get('Source File') or _robust_ds_name(metadata[0] if metadata else {})
                        mapped.append({
                            'Workbook Name': wb_name,
                            'File Type': 'Published Datasource',
                            'Data Source Caption': ds_cap or 'N/A',
                            'Connection Type': conn_type_v or 'N/A',
                            'dbname': dbname_v or 'N/A',
                            'schema': schema_v or 'N/A',
                            'service': service_v or 'N/A',
                            'username': username_v or 'N/A',
                            'warehouse': warehouse_v or 'N/A',
                            'server': server_v or 'N/A',
                            'port': port_v or 'N/A',
                        })
                    if not mapped:
                        mapped = [{
                            'Workbook Name': _robust_ds_name(metadata[0] if metadata else {}),
                            'File Type': 'Published Datasource',
                            'Data Source Caption': 'N/A',
                            'Connection Type': 'N/A',
                            'dbname': 'N/A',
                            'schema': 'N/A',
                            'service': 'N/A',
                            'username': 'N/A',
                            'warehouse': 'N/A',
                            'server': 'N/A',
                            'port': 'N/A',
                        }]
                    prepared_data['Data Source'] = mapped
                    logging.info(f"Populated 'Data Source' with {len(mapped)} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Data Source: {e}")

            # Tables: rebuild if empty or missing critical fields
            if not prepared_data.get('Tables') or _missing_critical('Tables', prepared_data.get('Tables')):
                try:
                    prepared_data['Tables'] = prepare_tables_rows(metadata)
                    if not prepared_data['Tables']:
                        prepared_data['Tables'] = [{
                            'Workbook Name': 'N/A', 'File Type': 'Published Datasource', 'Data Source Name': 'N/A', 'Table Name': 'N/A', 'Table Type': 'N/A'
                        }]
                    logging.info(f"Populated 'Tables' with {len(prepared_data['Tables'])} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Tables: {e}")

            # Columns: rebuild if empty or missing critical fields
            if not prepared_data.get('Columns') or _missing_critical('Columns', prepared_data.get('Columns')):
                try:
                    prepared_data['Columns'] = prepare_columns_rows(metadata)
                    logging.info(f"Populated 'Columns' with {len(prepared_data['Columns'])} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Columns: {e}")

            # Relationships
            if not prepared_data.get('Relationships'):
                try:
                    prepared_data['Relationships'] = prepare_relationship_rows(metadata)
                    logging.info(f"Populated 'Relationships' with {len(prepared_data['Relationships'])} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Relationships: {e}")

            # Worksheets (inject downstream sheets later too)
            if not prepared_data.get('Worksheets'):
                try:
                    prepared_data['Worksheets'] = prepare_worksheets_rows(metadata)
                    logging.info(f"Populated 'Worksheets' with {len(prepared_data['Worksheets'])} rows (fallback)")
                except Exception as e:
                    logging.warning(f"Failed fallback for Worksheets: {e}")

            # Filters placeholders
            if not prepared_data.get('Sheet Level Filters'):
                try:
                    prepared_data['Sheet Level Filters'] = prepare_sheet_filters_rows(metadata)
                except Exception:
                    prepared_data['Sheet Level Filters'] = []
            if not prepared_data.get('Source Level Filters'):
                try:
                    prepared_data['Source Level Filters'] = prepare_source_filters_rows(metadata)
                except Exception:
                    prepared_data['Source Level Filters'] = []
        except Exception as e:
            logging.warning(f"Fallback population step failed: {e}")

        # Removed debug JSON writes after fallbacks by request
        # Augment Worksheets sheet with downstream sheets fetched via Metadata API
        try:
            worksheets_rows = []
            for ds in metadata or []:
                for row in ds.get('downstream_sheets', []) or []:
                    if isinstance(row, dict):
                        # Ensure required legacy headers exist
                        worksheets_rows.append({
                            'Workbook Name': row.get('Workbook Name', 'N/A'),
                            'File Type': row.get('File Type', 'Published Datasource'),
                            'Worksheet Name': row.get('Worksheet Name', 'N/A'),
                            'Used Column': row.get('Used Column', 'N/A'),
                            'Visual type': row.get('Visual type', row.get('sheetType', 'N/A')),
                            'Dashboard': row.get('Dashboard', 'N/A'),
                        })
            if worksheets_rows:
                prepared_data['Worksheets'] = worksheets_rows
                logging.info(f"Injected {len(worksheets_rows)} downstream worksheet rows into 'Worksheets' sheet")
            else:
                logging.info("No downstream worksheet rows found to inject")
        except Exception as e:
            logging.warning(f"Failed to augment Worksheets from downstream sheets: {str(e)}")

        # Enforce legacy 8-sheet structure and names
        legacy_sheets = [
            'Summary',
            'Data Source',
            'Tables',
            'Columns',
            'Relationships',
            'Worksheets',
            'Sheet Level Filters',
            'Source Level Filters',
        ]
        # Legacy column schemas (match previous layout)
        legacy_columns = {
            'Summary': [
                'Source File', 'File Type', 'Data sources', 'Tables', 'Custom SQL',
                'Initial SQL', 'Dashboards', 'Sheets', 'Total Columns', 'Parameters',
                'Filters', 'Calculations', 'LOD Calculations', 'Groups', 'Sets'
            ],
            'Data Source': [
                'Workbook Name', 'File Type', 'Data Source Caption', 'Connection Type',
                'dbname', 'schema', 'service', 'username', 'warehouse', 'server', 'port'
            ],
            'Tables': [
                'Workbook Name', 'File Type', 'Data Source Name', 'Table Name', 'Table Type'
            ],
            'Relationships': [
                'Relationships ID', 'Relationship Name', 'Source Table', 'Target Table',
                'Join Type', 'Cardinality', 'Relationship Type'
            ],
            'Worksheets': [
                'Workbook Name', 'File Type', 'Worksheet Name', 'Used Column', 'Visual type', 'Dashboard'
            ],
            'Columns': [
                'Workbook Name', 'File Type', 'Data Source Name', 'From Table',
                'Field Name', 'Field Type', 'Measure/Attribute', 'formula'
            ],
            'Sheet Level Filters': [
                'Workbook Name', 'File Type', 'Worksheet Name', 'Field Name', 'Selection', 'Filter Value'
            ],
            'Source Level Filters': [
                'Workbook Name', 'File Type', 'Data Source', 'Filter Name',
                'Field', 'Filter Type', 'Filter Value'
            ],
        }

        # Map plural to singular where needed
        def _resolve_sheet(name: str) -> str:
            if name == 'Data Sources':
                return 'Data Source'
            return name

        # Build final dict limited to legacy sheets in correct order with robust key resolution
        final_data = {}
        prepared_ci = {}
        for k, v in prepared_data.items():
            if isinstance(k, str):
                prepared_ci[k.strip().lower()] = v
            else:
                prepared_ci[k] = v
        
        logger.debug(f"Prepared data keys (case-insensitive): {list(prepared_ci.keys())}")
        for sheet in legacy_sheets:
            # Determine candidate keys
            candidates = [sheet]
            if sheet == 'Data Source':
                candidates = ['Data Source', 'Data Sources']
            # Resolve source key: exact match first, then case-insensitive
            found_key = None
            for cand in candidates:
                if cand in prepared_data:
                    found_key = cand
                    break
            if not found_key:
                for cand in candidates:
                    lc = cand.strip().lower()
                    if lc in prepared_ci:
                        # find original key preserving case
                        found_key = next(k for k in prepared_data.keys() if isinstance(k, str) and k.strip().lower() == lc)
                        break
            rows = prepared_data.get(found_key, []) if found_key else []
            if isinstance(rows, dict):
                rows = [rows]
            if not isinstance(rows, list):
                rows = []
            logging.info(f"Prepared data for sheet '{sheet}' resolved from key '{found_key}': {len(rows)} rows")
            final_data[sheet] = rows

        # Debug: counts per final sheet before writing
        try:
            for s, rows in final_data.items():
                logger.info(f"Final data sheet '{s}': {len(rows) if isinstance(rows, list) else 0} rows before renaming/mapping")
        except Exception:
            pass

        # Define per-sheet column renames to legacy headers
        legacy_renames_by_sheet = {
            'Data Source': {
                'Data Source Name': 'Data Source Caption',
                'Datasource Name': 'Data Source Caption',
                'Server': 'server',
                'Database': 'dbname',
                'Schema': 'schema',
                'Username': 'username',
                'Service': 'service',
                'service': 'service',
                'SID': 'service',
                'sid': 'service',
                'Service Name': 'service',
                'service_name': 'service',
                'Warehouse': 'warehouse',
                'warehouse': 'warehouse',
                'WH': 'warehouse',
                'Port': 'port',
                'port': 'port',
            },
            'Columns': {
                'Table Name': 'From Table',
                'Calculation': 'formula',
                'Formula': 'formula',
                'Calculated Field': 'formula',
            },
            'Tables': {
                'From Table': 'Table Name',
            },
        }

        # Final safeguard: ensure critical sheets have rows; if empty, build via fallback here
        try:
            # Data Source
            if not final_data.get('Data Source'):
                try:
                    ds_rows = prepare_datasource_rows(metadata)
                    if ds_rows:
                        # Map to expected minimal columns
                        mapped = []
                        for row in ds_rows:
                            mapped.append({
                                'Workbook Name': row.get('Datasource Name', row.get('Data Source Name', 'N/A')),
                                'File Type': 'Published Datasource',
                                'Data Source Caption': row.get('Datasource Name', row.get('Data Source Name', 'N/A')),
                                'Connection Type': row.get('Connection Type', row.get('connection_type', 'N/A')),
                                'dbname': row.get('Database', row.get('dbname', 'N/A')),
                                'schema': row.get('Schema', 'N/A'),
                                'service': row.get('Service', row.get('service', 'N/A')),
                                'username': row.get('Username', 'N/A'),
                                'warehouse': row.get('Warehouse', 'N/A'),
                                'server': row.get('Server', row.get('server', 'N/A')),
                                'port': row.get('Port', row.get('server_port', 'N/A')),
                            })
                        final_data['Data Source'] = mapped
                except Exception as _e:
                    logger.debug(f"Final safeguard failed for 'Data Source': {_e}")
            # Tables
            if not final_data.get('Tables'):
                try:
                    t_rows = prepare_tables_rows(metadata)
                    if not t_rows:
                        t_rows = [{
                            'Workbook Name': 'N/A', 'File Type': 'Published Datasource',
                            'Data Source Name': 'N/A', 'Table Name': 'N/A', 'Table Type': 'N/A'
                        }]
                    final_data['Tables'] = t_rows
                except Exception as _e:
                    logger.debug(f"Final safeguard failed for 'Tables': {_e}")
            # Columns
            if not final_data.get('Columns'):
                try:
                    c_rows = prepare_columns_rows(metadata)
                    if not c_rows:
                        c_rows = [{
                            'Workbook Name': 'N/A', 'File Type': 'Published Datasource',
                            'Data Source Name': 'N/A', 'From Table': 'N/A', 'Field Name': 'N/A',
                            'Field Type': 'N/A', 'Measure/Attribute': 'N/A', 'formula': 'N/A'
                        }]
                    final_data['Columns'] = c_rows
                except Exception as _e:
                    logger.debug(f"Final safeguard failed for 'Columns': {_e}")
        except Exception:
            pass

        # Save to Excel using the unified generator for consistent legacy schema/aliases
        try:
            from .metadata_excel_generator import save_metadata_to_excel as _save_unified
        except Exception as e:
            logger.error(f"Failed to import unified Excel generator: {e}")
            raise

        logger.info(f"Saving published datasource metadata via unified Excel generator to: {output_path}")
        # The unified writer handles sheet creation, legacy headers, alias mapping and sizing
        result_path = _save_unified(final_data, output_path=output_path, object_type='Published Datasource')

        if not result_path or not os.path.exists(result_path):
            raise Exception(f"Failed to create Excel file at {output_path}")

        file_size = os.path.getsize(result_path) / (1024 * 1024)  # Convert to MB
        logging.info(f"Successfully saved published datasource metadata to {result_path} ({file_size:.2f} MB)")
        return result_path
        
    except Exception as e:
        error_msg = f"Error in save_to_excel: {str(e)}"
        logging.error(error_msg)
        import traceback
        logging.error(traceback.format_exc())
        raise

def extract_and_save_published_datasources(
    server_url: str,
    username: str,
    password: str,
    output_path: str,
    site_id: str = ""
) -> str:
    """
    Main function to extract and save published data sources metadata to an Excel file.
    
    The Excel file will contain the following sheets:
    - Summary: High-level statistics about the published datasources
    - Data Source: Detailed information about each datasource
    - Tables: Information about tables used in the datasources
    - Relationships: Relationships between tables (if available)
    - Worksheets: Not applicable for published datasources (empty)
    - Columns: Detailed information about columns in the datasources
    - Sheet level filters: Not applicable for published datasources (empty)
    - Source level filters: Not applicable for published datasources (empty)
    
    Args:
        server_url: Tableau Server URL (e.g., 'https://your-tableau-server')
        username: Username for Tableau Server authentication
        password: Password for Tableau Server authentication
        output_path: Full path where the Excel file should be saved
        site_id: Optional site ID for Tableau Server (empty string for default site)
        
    Returns:
        str: Path to the created Excel file, or empty string if an error occurred
    """
    extractor = None
    try:
        # If username/password not provided, fall back to PAT from config
        use_pat = not (username and password)
        cfg = {}
        if use_pat:
            try:
                cfg = load_config()
                if not server_url:
                    server_url = cfg.get("server_url", server_url)
                if not site_id:
                    site_id = cfg.get("site_id", site_id)
            except Exception:
                pass

        # Initialize and connect to Tableau Server
        logging.info(f"Connecting to Tableau Server at {server_url}")
        if use_pat:
            extractor = PublishedDataSourceExtractor(
                server_url=server_url,
                site_id=site_id,
                pat_name=cfg.get("pat_name"),
                pat_secret=cfg.get("pat_secret"),
                auth_mode="pat",
            )
        else:
            extractor = PublishedDataSourceExtractor(
                server_url=server_url,
                username=username,
                password=password,
                site_id=site_id,
                auth_mode="user",
            )
        if not extractor.connect():
            raise Exception("Failed to connect to Tableau Server")
        
        # Extract metadata
        logging.info("Starting extraction of published datasources...")
        metadata = extractor.extract_all_datasources()
        
        if not metadata:
            logging.warning("No published datasources found or extracted.")
            return ""
        
        logging.info(f"Extracted metadata for {len(metadata)} published datasources")
        
        # Ensure output directory exists
        output_dir = os.path.dirname(os.path.abspath(output_path))
        os.makedirs(output_dir, exist_ok=True)
        base_name = os.path.splitext(os.path.basename(output_path))[0]
        
        # Use the save_to_excel function to handle Excel generation
        result_path = save_to_excel(metadata, output_path)
        return result_path
        
    except Exception as e:
        error_msg = f"Error in extract_and_save_published_datasources: {str(e)}"
        logging.error(error_msg)
        import traceback
        logging.error(traceback.format_exc())
        return ""
    finally:
        if extractor:
            try:
                extractor.disconnect()
                logging.info("Disconnected from Tableau Server")
            except Exception as e:
                logging.warning(f"Error during disconnect: {str(e)}")


def _prepare_summary_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare summary data for the Summary sheet with statistics about the published datasources.
    
    This function provides a comprehensive overview of the published datasources, including:
    - Basic counts (datasources, tables, columns, etc.)
    - Data quality metrics
    - Connection and project information
    - Performance statistics
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List of dictionaries containing summary metrics with 'Metric' and 'Value' keys
    """
    if not metadata:
        return []
    
    # Initialize counters and trackers
    total_datasources = len(metadata)
    total_tables = 0
    total_columns = 0
    total_calculated_fields = 0
    total_hidden_columns = 0
    total_parameters = 0
    total_relationships = 0
    
    # Track unique values
    connection_types = {}
    projects = set()
    owners = set()
    datasource_types = {}
    
    # For date tracking
    last_updated = None
    oldest_created = None
    
    # Field type tracking
    field_types = {}
    data_types = {}
    
    # Process each datasource
    for ds in metadata:
        ds_info = ds.get('datasource_info', {})
        
        # Count tables
        tables = ds.get('tables', {})
        total_tables += len(tables)
        
        # Count columns and track field information
        fields = ds.get('fields', [])
        total_columns += len(fields)
        
        # Track field types and data types
        for field in fields:
            # Field types (dimension, measure, parameter, etc.)
            field_type = field.get('role', 'unknown').lower()
            field_types[field_type] = field_types.get(field_type, 0) + 1
            
            # Data types (string, integer, date, etc.)
            data_type = field.get('data_type', 'unknown').lower()
            data_types[data_type] = data_types.get(data_type, 0) + 1
            
            # Track calculated fields and hidden columns
            if field.get('calculation'):
                total_calculated_fields += 1
            if field.get('is_hidden', False):
                total_hidden_columns += 1
        
        # Track parameters
        total_parameters += len(ds.get('parameters', []))
        
        # Track relationships
        total_relationships += len(ds.get('relationships', []))
        
        # Track connection types
        for conn in ds.get('connections', []):
            conn_type = conn.get('connection_type', 'Unknown')
            connection_types[conn_type] = connection_types.get(conn_type, 0) + 1
        
        # Track projects and owners
        projects.add(ds_info.get('project_name', 'N/A'))
        if 'owner' in ds_info and ds_info['owner']:
            owners.add(ds_info['owner'].get('name', 'Unknown'))
        
        # Track datasource types
        ds_type = 'Extract' if ds_info.get('is_extract') else 'Live'
        datasource_types[ds_type] = datasource_types.get(ds_type, 0) + 1
        
        # Track dates
        created_at = ds_info.get('created_at')
        updated_at = ds_info.get('updated_at')
        
        if created_at and created_at != 'N/A':
            if oldest_created is None or created_at < oldest_created:
                oldest_created = created_at
                
        if updated_at and updated_at != 'N/A':
            if last_updated is None or updated_at > last_updated:
                last_updated = updated_at
    
    # Calculate percentages and averages
    pct_calculated = (total_calculated_fields / total_columns * 100) if total_columns > 0 else 0
    pct_hidden = (total_hidden_columns / total_columns * 100) if total_columns > 0 else 0
    avg_tables_per_ds = total_tables / total_datasources if total_datasources > 0 else 0
    avg_columns_per_ds = total_columns / total_datasources if total_datasources > 0 else 0
    
    # Format field type distribution
    field_type_dist = ', '.join(f"{k.title()}: {v} ({(v/total_columns*100):.1f}%)" 
                              for k, v in sorted(field_types.items(), key=lambda x: x[1], reverse=True))
    
    # Format data type distribution
    data_type_dist = ', '.join(f"{k.title()}: {v} ({(v/total_columns*100):.1f}%)"
                              for k, v in sorted(data_types.items(), key=lambda x: x[1], reverse=True))
    
    # Format datasource type distribution
    ds_type_dist = ', '.join(f"{k}: {v} ({(v/total_datasources*100):.1f}%)" 
                            for k, v in sorted(datasource_types.items()))
    
    # Create summary data
    summary_data = [
        # Basic Information
        {'Metric': 'Basic Information', 'Value': ''},
        {'Metric': 'Total Published Data Sources', 'Value': total_datasources},
        {'Metric': 'Total Tables', 'Value': total_tables},
        {'Metric': 'Total Columns', 'Value': total_columns},
        {'Metric': 'Total Parameters', 'Value': total_parameters},
        {'Metric': 'Total Relationships', 'Value': total_relationships},
        
        # Field Information
        {'Metric': '', 'Value': ''},
        {'Metric': 'Field Information', 'Value': ''},
        {'Metric': 'Calculated Fields', 'Value': f"{total_calculated_fields} ({pct_calculated:.1f}%)"},
        {'Metric': 'Hidden Columns', 'Value': f"{total_hidden_columns} ({pct_hidden:.1f}%)"},
        {'Metric': 'Field Type Distribution', 'Value': field_type_dist},
        {'Metric': 'Data Type Distribution', 'Value': data_type_dist},
        
        # Connection Information
        {'Metric': '', 'Value': ''},
        {'Metric': 'Connection Information', 'Value': ''},
        {'Metric': 'Connection Types', 'Value': ', '.join(f"{k} ({v})" for k, v in connection_types.items())},
        {'Metric': 'Projects', 'Value': len(projects)},
        
        # Performance Information
        {'Metric': '', 'Value': ''},
        {'Metric': 'Performance Information', 'Value': ''},
        {'Metric': 'Average Tables per Datasource', 'Value': f"{avg_tables_per_ds:.1f}"},
        {'Metric': 'Average Columns per Datasource', 'Value': f"{avg_columns_per_ds:.1f}"},
        
        # Datasource Information
        {'Metric': '', 'Value': ''},
        {'Metric': 'Datasource Information', 'Value': ''},
        {'Metric': 'Datasource Types', 'Value': ds_type_dist},
        
        # Date Information
        {'Metric': '', 'Value': ''},
        {'Metric': 'Date Information', 'Value': ''},
        {'Metric': 'Oldest Created', 'Value': oldest_created or 'N/A'},
        {'Metric': 'Last Updated', 'Value': last_updated or 'N/A'},
    ]
    
    return summary_data


def _prepare_relationships_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare relationships data for the Relationships sheet in the Excel export.
    
    This function extracts relationship information from published datasources, including:
    - Basic relationship details (ID, name, type)
    - Source and target tables/columns
    - Join types and cardinality
    - Active/required status
    - Creation and modification timestamps
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List of dictionaries containing relationship information with the following structure:
        - Workbook Name: Name of the datasource
        - File Type: 'tds' or 'tdsx' for published datasources
        - Relationship ID: Unique identifier for the relationship
        - Name: Name of the relationship
        - Type: Type of relationship (e.g., 'Join', 'Relationship')
        - From Table: Name of the source table
        - From Column: Name of the source column
        - To Table: Name of the target table
        - To Column: Name of the target column
        - Join Type: Type of join (e.g., 'Inner', 'Left', 'Right', 'Full Outer')
        - Cardinality: Cardinality of the relationship (e.g., 'One to One', 'One to Many')
        - Is Active: Whether the relationship is active
        - Is Required: Whether the relationship is required
        - Created: When the relationship was created
        - Last Modified: When the relationship was last modified
    """
    if not metadata:
        return []
    
    relationships_data = []
    
    for ds in metadata:
        ds_info = ds.get('datasource_info', {})
        ds_name = ds_info.get('name', 'Unknown Datasource')
        ds_project = ds_info.get('project_name', 'Unknown Project')
        
        # Get relationships from the datasource
        relationships = ds.get('relationships', [])
        
        # If no relationships found, try to extract from XML if available
        if not relationships and '_relationships_xml' in ds:
            try:
                relationships = ds.get('_relationships', [])
            except Exception as e:
                logging.warning(f"Failed to parse relationships XML for {ds_name}: {str(e)}")
        
        # Process each relationship
        for rel in relationships:
            # Extract basic relationship info
            rel_id = rel.get('id', 'N/A')
            rel_name = rel.get('name', 'Unnamed Relationship')
            rel_type = rel.get('type', 'Relationship')
            
            # Extract join type and cardinality
            join_type = rel.get('join_type', 'Unknown')
            cardinality = rel.get('cardinality', 'Many to Many')
            
            # Extract active/required status
            is_active = rel.get('is_active', True)
            is_required = rel.get('is_required', False)
            
            # Extract timestamps
            created = rel.get('created', 'N/A')
            last_modified = rel.get('updated', created)
            
            # Process table mappings
            table_mappings = rel.get('table_mappings', [])
            
            if table_mappings:
                # Handle each table mapping in the relationship
                for mapping in table_mappings:
                    from_table = mapping.get('from_table', 'N/A')
                    from_column = mapping.get('from_column', 'N/A')
                    to_table = mapping.get('to_table', 'N/A')
                    to_column = mapping.get('to_column', 'N/A')
                    
                    # Create a row for each table mapping with the new column structure
                    relationship_row = {
                        'Source File': ds_info.get('file_path', ds_name),
                        'Workbook Name': ds_name,
                        'File Type': 'Published Datasource',
                        'Relationship ID': f"R{len(relationships_data) + 1}",
                        'Relationship Name': rel_name,
                        'Source Table': from_table,
                        'Target Table': to_table,
                        'Join Type': join_type.title() if join_type != 'Unknown' else 'N/A',
                        'Cardinality': cardinality.title() if cardinality != 'Unknown' else 'N/A',
                        'Relationship Type': rel_type,
                        # Hidden columns
                        '_From Column': from_column,
                        '_To Column': to_column,
                        '_Worksheet Context': '',
                        '_Is Active': 'Yes' if is_active else 'No',
                        '_Is Required': 'Yes' if is_required else 'No',
                        '_Created': created,
                        '_Last Modified': last_modified,
                        'Project': ds_project  # Keep for reference, will be filtered out
                    }
                    relationships_data.append(relationship_row)
            else:
                # If no table mappings, create a single row with basic relationship info
                relationship_row = {
                    'Workbook Name': ds_name,
                    'File Type': 'Published Datasource',
                    'Relationship ID': rel_id,
                    'Name': rel_name,
                    'Type': rel_type,
                    'From Table': 'N/A',
                    'From Column': 'N/A',
                    'To Table': 'N/A',
                    'To Column': 'N/A',
                    'Join Type': join_type,
                    'Cardinality': cardinality,
                    'Is Active': 'Yes' if is_active else 'No',
                    'Is Required': 'Yes' if is_required else 'No',
                    'Created': created,
                    'Last Modified': last_modified,
                    'Project': ds_project
                }
                relationships_data.append(relationship_row)
    
    # If no relationships were found, return a single row with N/A values
    if not relationships_data:
        return [{
            'Workbook Name': 'N/A',
            'File Type': 'Published Datasource',
            'Relationship ID': 'N/A',
            'Name': 'No relationships found',
            'Type': 'N/A',
            'From Table': 'N/A',
            'From Column': 'N/A',
            'To Table': 'N/A',
            'To Column': 'N/A',
            'Join Type': 'N/A',
            'Cardinality': 'N/A',
            'Is Active': 'N/A',
            'Is Required': 'N/A',
            'Created': 'N/A',
            'Last Modified': 'N/A',
            'Project': 'N/A'
        }]
    
    return relationships_data


def _prepare_worksheets_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare worksheets data for the Worksheets sheet.
    
    Note: Worksheets are not directly part of published datasources in the Tableau Server API.
    Returns a single row with empty values to maintain column headers.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List with a single empty row to maintain column headers
    """
    # Return a single row with empty values for all columns to ensure headers are created
    # Using column names that match the Excel generator's expected structure
    return [{
        'Workbook Name': 'N/A',
        'File Type': 'Published Datasource',
        'Worksheet Name': 'N/A',
        'Used Column': 'N/A',
        'Visual type': 'N/A',
        'Dashboard': 'N/A'
    }]


def _prepare_sheet_filters_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare sheet filters data for the Sheet level filters sheet.
    
    Note: This is a placeholder as sheet filters are not available in the Tableau Server API
    for published datasources. Returns a single row with empty values to maintain column headers.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List with a single empty row to maintain column headers
    """
    # Return a single row with empty values for all columns to ensure headers are created
    # Using column names that match the Excel generator's expected structure
    return [{
        'Workbook Name': 'N/A',
        'File Type': 'Published Datasource',
        'Worksheet Name': 'N/A',
        'Field Name': 'N/A',
        'Selection': 'N/A',
        'Filter Value': 'N/A'
    }]


def _prepare_source_filters_data(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare source filters data for the Source level filters sheet.
    
    Note: This is a placeholder as source filters are not available in the Tableau Server API
    for published datasources. Returns a single row with empty values to maintain column headers.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List with a single empty row to maintain column headers
    """
    # Return a single row with empty values for all columns to ensure headers are created
    # Using column names that match the Excel generator's expected structure
    return [{
        'Workbook Name': 'N/A',
        'File Type': 'Published Datasource',
        'Data Source': 'N/A',
        'Filter Name': 'N/A',
        'Field': 'N/A',
        'Filter Type': 'N/A',
        'Filter Value': 'N/A'
    }]


def _prepare_datasource_data_for_excel(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Prepare data source information for the Data Source sheet with comprehensive details.
    
    This function extracts and formats detailed information about each published datasource,
    including connection details, metadata, and usage statistics.
    
    Args:
        metadata: List of datasource metadata dictionaries
        
    Returns:
        List of dictionaries with data source information, each containing:
        - Basic info (name, ID, project, owner, description)
        - Connection details (type, server, database, schema, etc.)
        - Status and type (extract/live, certified, published)
        - Statistics (tables, columns, relationships, etc.)
        - Timestamps (created, updated, last accessed)
        - Performance metrics and usage statistics
    """
    import logging
    logger = logging.getLogger(__name__)
    
    logger.info("Starting to prepare datasource data for Excel")
    logger.debug(f"Input metadata type: {type(metadata)}, length: {len(metadata) if hasattr(metadata, '__len__') else 'N/A'}")
    
    if not metadata:
        logger.warning("No metadata provided to _prepare_datasource_data_for_excel")
        return []
    
    logger.info(f"Preparing datasource data. Received {len(metadata)} datasource(s)")
    result = []
    
    # Helper function to get first non-None value from multiple sources
    def get_first_available(key, default=None, sources=[]):
        for source in sources:
            if not source or not isinstance(source, dict):
                continue
            if key in source and source[key] is not None:
                return source[key]
        return default
    
    # Ensure we have a list of metadata items
    if not isinstance(metadata, list):
        logger.warning(f"Expected list for metadata, got {type(metadata)}. Converting to list.")
        metadata = [metadata] if metadata is not None else []
    
    for i, ds in enumerate(metadata, 1):
        try:
            if not isinstance(ds, dict):
                logger.warning(f"Skipping non-dictionary datasource at index {i-1}: {type(ds)}")
                continue
                
            logger.debug(f"Processing datasource {i}/{len(metadata)}")
            
            # The main datasource info is at the top level of the metadata
            ds_info = ds.get('datasource_info', {}) or {}
            logger.debug(f"Datasource info keys: {list(ds_info.keys())}")
            
            # Get basic info with fallbacks
            ds_id = ds_info.get('id', 'N/A')
            ds_name = ds_info.get('name', 'Unnamed Datasource')
            logger.info(f"Processing datasource: {ds_name} (ID: {ds_id})")
            
            # Get owner info with fallback
            owner_info = ds_info.get('owner', {}) or {}
            owner_name = owner_info.get('name', 'N/A') if owner_info else 'N/A'
            
            # Get project info
            project_name = ds_info.get('project_name', 'N/A')
            project_id = ds_info.get('project_id', 'N/A')
            
            # Get connection info (first connection only for now)
            connections = ds.get('connections', [])
            if not isinstance(connections, list):
                logger.warning(f"Expected list for connections, got {type(connections)}. Converting to empty list.")
                connections = []
                
            primary_conn = connections[0] if connections else {}
            
            # Get connection type and server with fallbacks
            conn_type = primary_conn.get('connection_type', 'N/A')
            server = primary_conn.get('server_address', 'N/A')
            
            # Determine if this is an extract or live connection
            is_extract = str(ds_info.get('is_extract', 'false')).lower() == 'true'
            
            # Safely get counts for statistics
            try:
                tables = ds.get('tables', {})
                tables_count = len(tables) if isinstance(tables, (dict, list)) else 0
                
                fields = ds.get('fields', [])
                fields_count = len(fields) if isinstance(fields, (list, tuple)) else 0
                
                relationships = ds.get('relationships', [])
                relationships_count = len(relationships) if isinstance(relationships, (list, tuple)) else 0
                
                parameters = ds.get('parameters', [])
                parameters_count = len(parameters) if isinstance(parameters, (list, tuple)) else 0
                
                downstream_sheets = ds.get('downstream_sheets', [])
                downstream_sheets_count = len(downstream_sheets) if isinstance(downstream_sheets, (list, tuple)) else 0
                
            except Exception as e:
                logger.warning(f"Error getting statistics for datasource {ds_name}: {str(e)}")
                tables_count = 0
                fields_count = 0
                relationships_count = 0
                parameters_count = 0
                downstream_sheets_count = 0
            
            logger.debug(f"Counts - Tables: {tables_count}, Fields: {fields_count}, Relationships: {relationships_count}, Parameters: {parameters_count}, Downstream Sheets: {downstream_sheets_count}")
                
            # Create the datasource row with all the collected information
            try:
                ds_row = {
                    # Basic Information
                    'Datasource ID': str(ds_id) if ds_id is not None else 'N/A',
                    'Datasource Name': str(ds_name) if ds_name is not None else 'Unnamed Datasource',
                    'Description': str(ds_info.get('description', 'N/A')),
                    'Project Name': str(project_name),
                    'Project ID': str(project_id),
                    'Owner': str(owner_name),
                    'Certified': bool(ds_info.get('is_certified', False)),
                    'Certification Note': str(ds_info.get('certification_note', 'N/A')),
                    'Tags': ', '.join(map(str, ds_info.get('tags', []))) or 'N/A',
                    'Site Name': str(ds_info.get('site_name', 'N/A')),
                    'Content URL': str(ds_info.get('content_url', 'N/A')),
                    
                    # Connection Information
                    'Connection Type': str(conn_type),
                    'Server': str(server),
                    'Database': str(primary_conn.get('dbname', 'N/A')),
                    'Schema': str(primary_conn.get('schema', 'N/A')),
                    'Username': str(primary_conn.get('username', 'N/A')),
                    'Port': str(primary_conn.get('server_port', 'N/A')),
                    'SSL Mode': str(primary_conn.get('ssl_mode', 'N/A')),
                    'Service': str(primary_conn.get('service', 'N/A')),
                    'Query Band': str(primary_conn.get('query_band', 'N/A')),
                    
                    # Datasource Type and Configuration
                    'Datasource Type': 'Extract' if is_extract else 'Live',
                    'Has Extracts': bool(has_extracts),
                    'File Extension': str(ds_info.get('file_extension', '.tdsx')),
                    
                    # Timestamps
                    'Created At': str(ds_info.get('created_at', 'N/A')),
                    'Updated At': str(ds_info.get('updated_at', 'N/A')),
                    'Extract Last Refresh Time': str(ds_info.get('extract_last_refresh_time', 'N/A')),
                    'Extract Next Refresh Time': str(ds_info.get('extract_next_refresh_time', 'N/A')),
                    
                    # Statistics
                    'Table Count': int(tables_count),
                    'Field Count': int(fields_count),
                    'Relationship Count': int(relationships_count),
                    'Parameter Count': int(parameters_count),
                    'Downstream Sheets Count': int(downstream_sheets_count),
                    
                    # Additional metadata
                    'Extracted At': str(ds.get('extracted_at', 'N/A'))
                }
                
            except Exception as e:
                logger.error(f"Error creating datasource row for {ds_name}: {str(e)}", exc_info=True)
                continue
            
            logger.debug(f"Created datasource row with {len(ds_row)} fields")
            result.append(ds_row)
            logger.info(f"Successfully processed datasource: {ds_name}")
        except Exception as e:
            logger.error(f"Error saving to Excel: {str(e)}", exc_info=True)
            logger.error(f"Error details: {str(e)}")
            logger.error(f"Error type: {type(e).__name__}")
            if hasattr(e, 'args') and e.args:
                logger.error(f"Error args: {e.args}")
            logger.error(f"Datasource data that caused error: {json.dumps(ds, indent=2, default=str)}")
            raise
        continue
        
    # If no datasources found, return a single row with N/A values
    if not result:
        logger.warning("No valid datasource data was processed. Input metadata details:")
        logger.warning(f"Type: {type(metadata)}")
        logger.warning(f"Length: {len(metadata) if hasattr(metadata, '__len__') else 'N/A'}")
        if hasattr(metadata, '__len__') and len(metadata) > 0:
            logger.warning(f"First item type: {type(metadata[0])}")
            logger.warning(f"First item keys: {list(metadata[0].keys()) if hasattr(metadata[0], 'keys') else 'N/A'}")
        
        return [{
            'Datasource ID': 'N/A',
            'Datasource Name': 'No datasources found',
            'Description': 'N/A',
            'Project Name': 'N/A',
            'Project ID': 'N/A',
            'Owner': 'N/A',
            'Certified': False,
            'Certification Note': 'N/A',
            'Tags': 'N/A',
            'Site Name': 'N/A',
            'Content URL': 'N/A',
            'Connection Type': 'N/A',
            'Server': 'N/A',
            'Database': 'N/A',
            'Schema': 'N/A',
            'Username': 'N/A',
            'Port': 'N/A',
            'SSL Mode': 'N/A',
            'Service': 'N/A',
            'Query Band': 'N/A',
            'Datasource Type': 'N/A',
            'Has Extracts': False,
            'File Extension': 'N/A',
            'Created At': 'N/A',
            'Updated At': 'N/A',
            'Extract Last Refresh Time': 'N/A',
            'Extract Next Refresh Time': 'N/A',
            'Table Count': 0,
            'Field Count': 0,
            'Relationship Count': 0,
            'Parameter Count': 0,
            'Downstream Sheets Count': 0,
            'Extracted At': 'N/A'
        }]
    if isinstance(metadata, dict):
        metadata_list = [metadata]
    else:
        metadata_list = metadata or []
    
    for ds in metadata_list:
        # Handle case where ds is already the metadata dict or has a 'datasource_info' key
        if 'datasource_info' in ds:
            ds_info = ds.get('datasource_info', {})
            tables = ds.get('tables', {})
            relationships = ds.get('relationships', [])
            fields = ds.get('fields', [])
        else:
            ds_info = ds
            tables = ds.get('tables', {})
            relationships = ds.get('relationships', [])
            fields = ds.get('fields', [])
        
        # Get connection information
        connections = ds.get('connections', [])
        primary_conn = connections[0] if connections else {}
        connection_type = primary_conn.get('connection_type', 'N/A')
        
        # Count fields per table
        table_field_counts = {}
        for field in fields:
            table_name = field.get('table_name', 'N/A')
            table_field_counts[table_name] = table_field_counts.get(table_name, 0) + 1
        
        # Count relationships per table
        table_relationship_counts = {}
        for rel in relationships:
            # Check both table_mappings and direct table references
            if 'table_mappings' in rel:
                for mapping in rel.get('table_mappings', []):
                    from_table = mapping.get('from_table', 'N/A')
                    to_table = mapping.get('to_table', 'N/A')
                    table_relationship_counts[from_table] = table_relationship_counts.get(from_table, 0) + 1
                    table_relationship_counts[to_table] = table_relationship_counts.get(to_table, 0) + 1
            else:
                # Handle direct table references if they exist
                for table_ref in [rel.get('from_table'), rel.get('to_table')]:
                    if table_ref:
                        table_relationship_counts[table_ref] = table_relationship_counts.get(table_ref, 0) + 1
        
        # Handle both list of tables and dict of tables
        if isinstance(tables, dict):
            tables_iter = tables.items()
        else:
            tables_iter = enumerate(tables or [])
        
        for table_key, table in tables_iter:
            table_name = table.get('name', f'Table-{table_key}')
            schema = table.get('schema', 'N/A')
            database = table.get('database', 'N/A') or table.get('dbname', 'N/A')
            
            # Get field count for this table
            field_count = table_field_counts.get(table_name, 0)
            
            # Get relationship count for this table
            relationship_count = table_relationship_counts.get(table_name, 0)
            
            # Determine if this is an extract or live connection
            is_extract = table.get('is_extracted', False) or 'extract' in table.get('type', '').lower()
            
            # Get table properties
            table_type = table.get('type', 'N/A')
            table_subtype = table.get('subtype', 'N/A')
            is_sql = table.get('is_sql', False)
            is_custom_sql = table.get('is_custom_sql', False)
            is_union = table.get('is_union', False)
            is_federated = table.get('is_federated', False)
            
            # Get table statistics if available
            row_count = table.get('row_count', 'N/A')
            size_in_mb = table.get('size_mb', 'N/A')
            
            # Create table row with comprehensive information
            table_row = {
                # Basic Information
                'Table Name': table_name,
                'Schema': schema,
                'Database': database,
                'Connection Type': connection_type,
                'Table Type': table_type,
                'Table Subtype': table_subtype,
                
                # Table Properties
                'Is Extract': is_extract,
                'Is SQL': is_sql,
                'Is Custom SQL': is_custom_sql,
                'Is Union': is_union,
                'Is Federated': is_federated,
                
                # Statistics
                'Column Count': field_count,
                'Relationship Count': relationship_count,
                'Row Count': row_count,
                'Size (MB)': size_in_mb,
                
                # Parent Datasource Information
                'Datasource ID': ds_info.get('id', 'N/A'),
                'Datasource Name': ds_info.get('name', 'N/A'),
                'Project Name': ds_info.get('project_name', 'N/A'),
                'Project ID': ds_info.get('project_id', 'N/A'),
                'Site Name': ds_info.get('site_name', 'N/A'),
                'Site ID': ds_info.get('site_id', 'N/A'),
                
                # Additional Metadata
                'Description': table.get('description', 'N/A'),
                'SQL Query': table.get('sql_query', 'N/A') if is_custom_sql else 'N/A',
                'Created At': table.get('created_at', 'N/A'),
                'Updated At': table.get('updated_at', 'N/A'),
                'Last Refreshed': table.get('last_refresh_time', 'N/A'),
                'Next Refresh': table.get('next_refresh_time', 'N/A')
            }
            
            # Add connection-specific details if available
            if connection_type.lower() in ['sqlserver', 'mssql', 'postgres', 'mysql', 'oracle', 'snowflake']:
                table_row.update({
                    'Server': primary_conn.get('server_address', 'N/A'),
                    'Port': primary_conn.get('server_port', 'N/A'),
                    'Username': primary_conn.get('username', 'N/A'),
                    'SSL': primary_conn.get('ssl', 'N/A')
                })
            
            result.append(table_row)
    
    # If no tables found, return a single row with N/A values
    if not result:
        return [{
            'Table Name': 'No tables found',
            'Schema': 'N/A',
            'Database': 'N/A',
            'Connection Type': 'N/A',
            'Table Type': 'N/A',
            'Column Count': 0,
            'Relationship Count': 0,
            'Datasource Name': 'N/A',
            'Project Name': 'N/A'
        }]
    
    return result


def _prepare_columns_data_for_excel(metadata: Union[Dict[str, Any], List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    """Prepare comprehensive column information for the Columns sheet.
    
    This function extracts and formats detailed information about each column in the datasources,
    including data types, roles, calculations, and data quality metrics.
    
    Args:
        metadata: Either a single metadata dictionary or a list of metadata dictionaries
        
    Returns:
        List of dictionaries with column information, each containing:
        - Basic column info (name, caption, data type, role)
        - Column properties (calculated, hidden, indexed, etc.)
        - Data quality metrics (if available)
        - Parent table and datasource information
    """
    result = []
    
    # Convert single dict to list for consistent processing
    if isinstance(metadata, dict):
        metadata_list = [metadata]
    else:
        metadata_list = metadata or []
    
    for ds in metadata_list:
        # Handle case where ds is already the metadata dict or has a 'datasource_info' key
        if 'datasource_info' in ds:
            ds_info = ds.get('datasource_info', {})
            # Try to get columns from different possible locations
            columns = ds.get('columns', ds.get('fields', []))
            tables = ds.get('tables', {})
        else:
            ds_info = ds
            columns = ds.get('columns', ds.get('fields', []))
            tables = ds.get('tables', {})
        
        # Create a mapping of table IDs to names for reference
        table_id_to_name = {}
        if isinstance(tables, dict):
            for table_id, table in tables.items():
                if isinstance(table, dict):
                    table_id_to_name[table_id] = table.get('name', str(table_id))
        
        # Process each column/field
        for field in columns:
            if not isinstance(field, dict):
                continue
                
            # Extract table information
            table_ref = field.get('table', {})
            if isinstance(table_ref, dict):
                table_id = table_ref.get('id')
                table_name = table_ref.get('name', table_id_to_name.get(table_id, 'N/A'))
            else:
                table_name = str(table_ref) if table_ref is not None else 'N/A'
            
            # Get basic field information
            field_name = field.get('name', field.get('id', 'N/A'))
            caption = field.get('caption', field_name)
            data_type = field.get('data_type', field.get('type', field.get('datatype', 'N/A')))
            
            # Determine field role and type
            role = field.get('role', 'N/A').lower()
            is_dimension = role in ['dimension', 'dim']
            is_measure = role in ['measure', 'msr']
            is_parameter = role == 'parameter'
            
            # Get calculation and aggregation information
            calculation = field.get('calculation') or field.get('formula', '')
            is_calculated = bool(calculation)
            aggregation = field.get('aggregation', 'N/A')
            
            # Get formatting information
            default_format = field.get('default_format', 'N/A')
            number_format = field.get('number_format', 'N/A')
            date_format = field.get('date_format', 'N/A')
            
            # Get data quality information if available
            null_count = field.get('null_count', 'N/A')
            distinct_count = field.get('distinct_count', 'N/A')
            has_domain = field.get('has_domain', False)
            domain_type = field.get('domain_type', 'N/A')
            
            # Create column row with comprehensive information
            column_row = {
                # Basic Information
                'Column ID': field.get('id', 'N/A'),
                'Column Name': field_name,
                'Caption': caption,
                'Fully Qualified Name': f"{table_name}.{field_name}" if table_name != 'N/A' else field_name,
                'Data Type': data_type,
                'Role': role.capitalize() if role != 'N/A' else 'N/A',
                'Description': field.get('description', field.get('comment', 'N/A')),
                
                # Table Information
                'Table Name': table_name,
                'Table ID': table_ref.get('id', 'N/A') if isinstance(table_ref, dict) else 'N/A',
                'Is Primary Key': field.get('is_primary_key', False),
                'Is Foreign Key': field.get('is_foreign_key', False),
                
                # Calculation and Aggregation
                'Is Calculated': 'Yes' if is_calculated else 'No',
                'Calculation': calculation if is_calculated else 'N/A',
                'Aggregation': aggregation if aggregation != 'N/A' else 'None',
                'Default Aggregation': field.get('default_aggregation', 'N/A'),
                
                # Formatting
                'Default Format': default_format,
                'Number Format': number_format if data_type.lower() in ['int', 'integer', 'double', 'float', 'number'] else 'N/A',
                'Date Format': date_format if 'date' in str(data_type).lower() else 'N/A',
                
                # Properties
                'Is Hidden': 'Yes' if field.get('is_hidden', field.get('hidden', False)) else 'No',
                'Is Indexed': field.get('is_indexed', 'N/A'),
                'Is Required': field.get('is_required', 'N/A'),
                'Is Unique': field.get('is_unique', 'N/A'),
                'Is Sortable': field.get('is_sortable', 'N/A'),
                'Is Filterable': field.get('is_filterable', 'N/A'),
                
                # Data Quality
                'Null Count': null_count,
                'Distinct Count': distinct_count,
                'Has Domain': 'Yes' if has_domain else 'No',
                'Domain Type': domain_type,
                'Default Value': field.get('default_value', 'N/A'),
                
                # Parent Datasource Information
                'Datasource ID': ds_info.get('id', 'N/A'),
                'Datasource Name': ds_info.get('name', 'N/A'),
                'Project Name': ds_info.get('project_name', 'N/A'),
                'Project ID': ds_info.get('project_id', 'N/A'),
                'Site Name': ds_info.get('site_name', 'N/A'),
                'Site ID': ds_info.get('site_id', 'N/A'),
                
                # Additional Metadata
                'Created At': field.get('created_at', 'N/A'),
                'Updated At': field.get('updated_at', 'N/A'),
                'Last Refreshed': field.get('last_refresh_time', 'N/A')
            }
            
            # Add data type specific information
            if 'date' in str(data_type).lower():
                column_row.update({
                    'Earliest Date': field.get('min_date', 'N/A'),
                    'Latest Date': field.get('max_date', 'N/A')
                })
            elif data_type.lower() in ['int', 'integer', 'double', 'float', 'number']:
                column_row.update({
                    'Minimum Value': field.get('min_value', 'N/A'),
                    'Maximum Value': field.get('max_value', 'N/A'),
                    'Average Value': field.get('avg_value', 'N/A'),
                    'Standard Deviation': field.get('std_dev', 'N/A')
                })
            
            result.append(column_row)
    
    # If no columns found, return a single row with N/A values
    if not result:
        return [{
            'Column Name': 'No columns found',
            'Data Type': 'N/A',
            'Role': 'N/A',
            'Table Name': 'N/A',
            'Datasource Name': 'N/A',
            'Project Name': 'N/A',
            'Is Calculated': 'No',
            'Is Hidden': 'No'
        }]
    
    return result


def process_datasource_file(file_path: str) -> Dict[str, Any]:
    """
    Process a Tableau datasource file (.tds, .tdsx, or .hyper) and extract its metadata.
    
    Args:
        file_path: Path to the Tableau datasource file
        
    Returns:
        Dictionary containing extracted metadata
        
    Raises:
        FileNotFoundError: If the specified file does not exist
        ValueError: If the file format is not supported
    """
    import os
    import xml.etree.ElementTree as ET
    from typing import Dict, Any
    import zipfile
    import tempfile
    import logging
    
    # Configure logging
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
    logger = logging.getLogger(__name__)
    
    logger.info(f"Starting to process datasource file: {file_path}")
    
    if not os.path.exists(file_path):
        error_msg = f"Datasource file not found: {file_path}"
        logger.error(error_msg)
        raise FileNotFoundError(error_msg)
    
    file_ext = os.path.splitext(file_path)[1].lower()
    logger.info(f"Processing file with extension: {file_ext}")
    
    # Handle different file types
    if file_ext == '.tdsx':
        logger.info("Processing .tdsx file (zipped datasource)")
        # For .tdsx files (zipped datasources)
        with tempfile.TemporaryDirectory() as temp_dir:
            try:
                with zipfile.ZipFile(file_path, 'r') as zip_ref:
                    # Find the .tds file in the archive
                    tds_files = [f for f in zip_ref.namelist() if f.lower().endswith('.tds')]
                    logger.debug(f"Found .tds files in archive: {tds_files}")
                    
                    if not tds_files:
                        error_msg = "No .tds file found in the .tdsx archive"
                        logger.error(error_msg)
                        raise ValueError(error_msg)
                    
                    # Extract the first .tds file found
                    logger.info(f"Extracting {tds_files[0]} from archive")
                    zip_ref.extract(tds_files[0], temp_dir)
                    tds_path = os.path.join(temp_dir, tds_files[0])
                    
                    # Parse the extracted .tds file
                    logger.info(f"Parsing extracted .tds file: {tds_path}")
                    tree = ET.parse(tds_path)
                    root = tree.getroot()
                    logger.info("Successfully parsed .tds file")
            except zipfile.BadZipFile as e:
                error_msg = f"Invalid .tdsx file: {str(e)}"
                logger.error(error_msg, exc_info=True)
                raise ValueError(error_msg) from e
            except Exception as e:
                error_msg = f"Error processing .tdsx file: {str(e)}"
                logger.error(error_msg, exc_info=True)
                raise
    elif file_ext == '.tds':
        logger.info("Processing .tds file (XML datasource)")
        # For .tds files (XML datasource definitions)
        try:
            tree = ET.parse(file_path)
            root = tree.getroot()
            logger.info("Successfully parsed .tds file")
        except ET.ParseError as e:
            error_msg = f"Error parsing XML in .tds file: {str(e)}"
            logger.error(error_msg, exc_info=True)
            raise ValueError(error_msg) from e
    elif file_ext == '.hyper':
        logger.info("Processing .hyper file (direct data file)")
        # For .hyper files (direct data files)
        # Note: This is a placeholder - .hyper file parsing would require additional libraries
        logger.warning("Direct .hyper file parsing not fully implemented - returning basic metadata")
        return {
            'datasource_info': {
                'name': os.path.basename(file_path),
                'file_path': os.path.abspath(file_path),
                'file_size': os.path.getsize(file_path),
                'last_modified': os.path.getmtime(file_path),
                'type': 'hyper',
                'connection_type': 'hyper',
                'is_extract': True
            },
            'connection_info': [{
                'class': 'hyper',
                'type': 'hyper'
            }],
            'tables': [],
            'columns': []
        }
    else:
        error_msg = f"Unsupported file format: {file_ext}"
        logger.error(error_msg)
        raise ValueError(error_msg)
    
    # Extract metadata from the XML using robust helpers
    metadata = {
        'datasource_info': {
            'name': (root.get('name') or os.path.basename(file_path)),
            'version': root.get('version', ''),
            'file_path': os.path.abspath(file_path),
            'file_size': os.path.getsize(file_path),
            'last_modified': os.path.getmtime(file_path),
            'type': 'tds' if file_ext == '.tds' else 'tdsx',
        },
        'connection_info': [],
        'tables': [],
        'columns': []
    }
    # Use published_ds_xml helpers for connection, tables, and fields
    try:
        conn_attrs = pdx_extract_connection_attrs(root)
        if conn_attrs:
            metadata['connection_info'] = [conn_attrs]
    except Exception as _e:
        logger.debug(f"Helper extract_connection_attrs failed: {_e}")
    try:
        tbls_dict, fields_list = pdx_extract_tables_and_fields(root)
        if isinstance(tbls_dict, dict):
            metadata['tables'] = list(tbls_dict.values())
        if isinstance(fields_list, list):
            metadata['columns'] = fields_list
    except Exception as _e:
        logger.debug(f"Helper extract_tables_and_fields failed: {_e}")
    def extract_column_metadata(col, table_name, metadata, logger):
        """Helper function to extract column metadata from a column element."""
        try:
            col_name = col.get('name', col.get('caption', 'Unnamed Column'))
            col_type = col.get('datatype', col.get('type', 'string'))
            
            # Skip system columns
            if col_name.startswith('__') or col_name == '[Measure Names]' or col_name == '[Measure Values]':
                return
                
            column_info = {
                'name': col_name,
                'type': col_type,
                'table': table_name,
                'caption': col.get('caption', col_name),
                'role': col.get('role', 'dimension'),
                'datatype': col_type,
                'aggregation': col.get('aggregation', ''),
                'calculation': col.get('calculation', ''),
                'hidden': col.get('hidden', 'false').lower() == 'true',
                'description': col.get('description', '')
            }
            
            # For calculated fields, try to get the formula
            if not column_info['calculation']:
                calc_elem = col.find('.//calculation')
                if calc_elem is not None and 'formula' in calc_elem.attrib:
                    column_info['calculation'] = calc_elem.get('formula', '')
            
            # Check if this column already exists (by name and table)
            existing_col = next((c for c in metadata['columns'] 
                               if c['name'] == column_info['name'] and c['table'] == column_info['table']), None)
            
            if not existing_col:
                logger.debug(f"Found column in {table_name}: {col_name} ({col_type})")
                metadata['columns'].append(column_info)
                
        except Exception as e:
            logger.warning(f"Error processing column: {str(e)}", exc_info=True)
    
    # Extract tables and columns
    logger.info("Starting to extract tables and columns")
    
    # First pass: Extract all tables and their basic information
    for relation in root.findall('.//relation'):
        table_name = relation.get('name', 'Unnamed Table')
        table_type = relation.get('table', '')
        
        table_info = {
            'name': table_name,
            'type': table_type,
            'connection': relation.get('connection', ''),
            'schema': relation.get('schema', ''),
            'dbname': relation.get('dbname', ''),
            'is_federated': relation.get('is_federated', 'false').lower() == 'true'
        }
        
        # For Snowflake, try to extract additional metadata
        if 'snowflake' in metadata.get('connection_info', [{}])[0].get('class', '').lower():
            # Look for named-connection elements that might contain Snowflake-specific info
            named_conn = relation.find('.//named-connections/named-connection')
            if named_conn is not None:
                conn = named_conn.find('connection')
                if conn is not None:
                    table_info['schema'] = conn.get('schema', table_info['schema'])
                    table_info['dbname'] = conn.get('dbname', table_info['dbname'])
                    table_info['warehouse'] = conn.get('warehouse', '')
        
        logger.debug(f"Found table: {table_info}")
        metadata['tables'].append(table_info)
    
    # Second pass: Extract columns with more detailed information
    for relation in root.findall('.//relation'):
        table_name = relation.get('name', 'Unnamed Table')
        
        # First, look for columns in the standard location
        for col in relation.findall('.//column'):
            extract_column_metadata(col, table_name, metadata, logger)
        
        # Also check for columns in other possible locations
        for cols_container in ['.//columns', './/column-instance', './/column-instances']:
            for col in relation.findall(cols_container + '//column'):
                extract_column_metadata(col, table_name, metadata, logger)
    
    # Third pass: Look for columns at the root level that might have been missed
    for col in root.findall('.//column'):
        # Only process if we haven't seen this column before
        col_name = col.get('name', '')
        if not any(c['name'] == col_name for c in metadata['columns']):
            extract_column_metadata(col, 'No Table', metadata, logger)
    
    logger.info(f"Extracted {len(metadata['tables'])} tables and {len(metadata['columns'])} columns")
    
    # Log summary of extracted metadata
    if metadata.get('connection_info'):
        conn_info = metadata['connection_info'][0]
        logger.info(f"Connection type: {conn_info.get('class', 'Unknown')}")
        logger.info(f"Server: {conn_info.get('server', 'N/A')}")
        logger.info(f"Database: {conn_info.get('dbname', 'N/A')}")
        if 'snowflake' in conn_info.get('class', '').lower():
            logger.info(f"Snowflake Warehouse: {conn_info.get('warehouse', 'N/A')}")
    
    # Ensure we have at least one column in the output
    if not metadata['columns'] and metadata['tables']:
        logger.warning("No columns found in datasource, creating placeholder columns")
        for table in metadata['tables']:
            # First, try to find any columns that might be associated with this table
            table_columns = [c for c in metadata['columns'] if c.get('table') == table['name']]
            
            if not table_columns:
                # If no columns found for this table, create a placeholder
                metadata['columns'].append({
                    'name': 'No columns extracted',
                    'type': 'string',
                    'table': table['name'],
                    'caption': 'No columns could be extracted',
                    'role': 'dimension',
                    'datatype': 'string',
                    'calculation': '',
                    'hidden': False,
                    'description': 'Placeholder column - no columns were extracted from this table'
                })
            
            # Also check if we have any columns without a table and associate them with this table
            for col in [c for c in metadata['columns'] if not c.get('table')]:
                col['table'] = table['name']
    
    # If we still have no columns at all, create a generic placeholder
    if not metadata['columns']:
        logger.warning("No columns found in any tables, creating generic placeholder")
        metadata['columns'].append({
            'name': 'No_Data',
            'type': 'string',
            'table': 'No_Tables',
            'caption': 'No data columns were extracted',
            'role': 'dimension',
            'datatype': 'string',
            'calculation': '',
            'hidden': False,
            'description': 'Placeholder column - no columns were extracted from the datasource'
        })
    
    # Log final metadata structure for debugging
    logger.debug("Final metadata structure:")
    for key, value in metadata.items():
        if isinstance(value, (list, dict)):
            logger.debug(f"  {key}: {len(value) if hasattr(value, '__len__') else 'N/A'} items")
        else:
            logger.debug(f"  {key}: {value}")
    
    return metadata


if __name__ == "__main":
    # Example usage
    SERVER_URL = "https://your-tableau-server.com"
    USERNAME = "your_username"
    PASSWORD = "your_password"
    SITE_ID = ""  # Leave empty for default site
    OUTPUT_PATH = "tableau_metadata.xlsx"
    
    try:
        result = extract_and_save_published_datasources(
            SERVER_URL, USERNAME, PASSWORD, OUTPUT_PATH, SITE_ID
        )
        print(f"Metadata extraction complete. Results saved to: {result}")
    except Exception as e:
        print(f"An error occurred: {str(e)}")
        import traceback
        traceback.print_exc()