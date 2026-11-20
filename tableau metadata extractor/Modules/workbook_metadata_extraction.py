"""
Workbook Metadata Extraction Module

Contains all logic for extracting, processing, and saving Tableau workbook (.twb, .twbx) metadata to Excel.
"""

import os
import xml.etree.ElementTree as ET
import pandas as pd
import openpyxl
import openpyxl.styles
import logging
from datetime import datetime
from typing import Optional, Dict, Any, List, Tuple, Union
from .utils import is_sql_like
from Modules.xml_utils import parse_xml, xpath, get_attr, detect_structure_version

# Define a module-level logger
logger = logging.getLogger(__name__)

class TableauWorkbookExtractor:
    def __init__(self, xml_root):
        self.root = xml_root
        # Strip XML namespaces so .findall('.//tag') works across Tableau versions
        try:
            self._strip_namespaces()
        except Exception:
            # Proceed without failing if stripping fails; fallback queries may still work
            pass

    def _strip_namespaces(self) -> None:
        """Remove XML namespaces in-place to simplify XPath queries.
        This makes tags like '{http://tableau.com/api}datasource' become 'datasource'.
        """
        for elem in self.root.iter():
            if isinstance(elem.tag, str):
                if '}' in elem.tag:
                    elem.tag = elem.tag.split('}', 1)[1]
        # Also clean attributes that may carry namespaces
        for elem in self.root.iter():
            new_attrib = {}
            for k, v in list(elem.attrib.items()):
                if isinstance(k, str) and '}' in k:
                    k = k.split('}', 1)[1]
                new_attrib[k] = v
            elem.attrib.clear()
            elem.attrib.update(new_attrib)

    def extract_all(self) -> dict:
        # Extract worksheets first
        worksheets = self._extract_worksheets()
        
        # Extract all metadata
        metadata = {
            'workbook_info': self._extract_workbook_info(),
            'datasources': self._extract_datasources(),
            'parameters': self._extract_parameters(),
            'calculations': self._extract_calculations(),
            'relationships': self._extract_relationships(),
            'filters': self._extract_filters(),
            'sql_queries': self._extract_sql_queries(),
            'dashboards': self._extract_dashboards(),
            'worksheets': worksheets,
            'sets': self._extract_sets(),
            'groups': self._extract_groups(),
            # Store the worksheet count directly in the metadata for easy access
            '_worksheet_count': len(worksheets)
        }

        # Local helper: sanitize any "Unnamed Table" variants to blank
        def _sanitize_unnamed_table(val: Any) -> Any:
            try:
                s = str(val).strip().lower()
                norm = ''.join(ch for ch in s if ch.isalnum())
                if norm.startswith('unnamedtable'):
                    return ''
                return val
            except Exception:
                return val
        
        # Helper: sanitize any "Unnamed Table" variants to blank
        def _sanitize_unnamed_table(val: Any) -> Any:
            try:
                s = str(val).strip().lower()
                norm = ''.join(ch for ch in s if ch.isalnum())
                if norm.startswith('unnamedtable'):
                    return ''
                return val
            except Exception:
                return val
        return metadata

    def _extract_workbook_info(self) -> Dict[str, str]:
        """Extract basic workbook information."""
        return {
            'name': self.root.get('name', ''),
            'version': self.root.get('version', ''),
            'author': self.root.get('author', ''),
            'authoring_version': self.root.get('authoring-version', ''),
            'creation_date': self.root.get('creation-version', ''),
            'modified_date': self.root.get('modified-date', '')
        }
    
    def _extract_datasources(self) -> List[Dict[str, Any]]:
        """
        Extract datasource information with all required fields for the preparer.
        Handles both embedded and published data sources with proper metadata extraction.
        """
        datasources = []
        processed_ds = set()  # Track processed datasources to avoid duplicates
        
        # First pass: process all datasource elements in the workbook
        found_ds_elems = self.root.findall('.//datasource')
        if not found_ds_elems:
            # Aggressive fallback: iterate all tags and pick ones named 'datasource'
            for elem in self.root.iter():
                try:
                    if isinstance(elem.tag, str) and elem.tag.lower().endswith('datasource'):
                        found_ds_elems.append(elem)
                except Exception:
                    continue
        for ds_idx, ds in enumerate(found_ds_elems):
            try:
                # Skip hidden, system, or default datasources
                if (ds.get('hidden', 'no').lower() == 'yes' or 
                    ds.get('name', '').startswith('Parameters')):
                    continue
                    
                # Get datasource name and ID with fallbacks
                ds_name = ds.get('name', f'Unnamed_Datasource_{ds_idx}').strip()
                ds_id = ds.get('id', f'ds_{ds_idx}').strip()
                
                # Skip if we've already processed this datasource
                ds_key = f"{ds_name}|{ds_id}"
                if ds_key in processed_ds:
                    continue
                    
                processed_ds.add(ds_key)
                
                # Get connection information with direct XML attribute access
                conn = ds.find('.//connection')
                conn_info = {}
                if conn is not None:
                    # Extract all connection attributes directly from the connection element
                    conn_info = {
                        'class': conn.attrib.get('class', 'embedded'),
                        'dbname': conn.attrib.get('dbname', ''),
                        'schema': conn.attrib.get('schema', ''),
                        'server': conn.attrib.get('server', ''),
                        'port': conn.attrib.get('port', ''),
                        'username': conn.attrib.get('username', ''),
                        'warehouse': conn.attrib.get('warehouse', ''),
                        'service': conn.attrib.get('service', ''),
                        'dbclass': conn.attrib.get('dbclass', ''),
                        'authentication': conn.attrib.get('authentication', ''),
                        'sslmode': conn.attrib.get('sslmode', ''),
                        'role': conn.attrib.get('role', ''),
                        'instance': conn.attrib.get('instance', ''),
                        'dbname-oracle_sid': conn.attrib.get('dbname-oracle_sid', ''),
                        'service_name': conn.attrib.get('service_name', ''),
                        'tns': conn.attrib.get('tns', ''),
                        'catalog': conn.attrib.get('catalog', ''),
                        # set below after checking element/attributes
                        'initial_sql': '',
                        'query_band': conn.attrib.get('query_band', '')
                    }
                    # Derive initial_sql from element or attributes
                    try:
                        init_elem = conn.find('initial-sql')
                        init_txt = ''
                        if init_elem is not None and init_elem.text and init_elem.text.strip():
                            init_txt = init_elem.text.strip()
                        if not init_txt:
                            init_txt = (
                                conn.attrib.get('one-time-sql') or
                                conn.attrib.get('initial-sql') or
                                conn.attrib.get('initial_sql') or
                                ''
                            )
                            if isinstance(init_txt, str):
                                init_txt = init_txt.strip()
                        conn_info['initial_sql'] = init_txt or ''
                    except Exception:
                        pass
                    
                    # Also check for named connections which might have additional details
                    named_connections = {}
                    for nc in conn.findall('.//named-connections/named-connection'):
                        nc_name = nc.attrib.get('name', '')
                        if nc_name:
                            nc_conn = nc.find('.//connection')
                            if nc_conn is not None:
                                named_connections[nc_name] = {
                                    'server': nc_conn.attrib.get('server', ''),
                                    'dbname': nc_conn.attrib.get('dbname', ''),
                                    'username': nc_conn.attrib.get('username', ''),
                                    'schema': nc_conn.attrib.get('schema', ''),
                                    'class': nc_conn.attrib.get('class', ''),
                                    'port': nc_conn.attrib.get('port', ''),
                                    'service': nc_conn.attrib.get('service', ''),
                                    'warehouse': nc_conn.attrib.get('warehouse', ''),
                                    'dbclass': nc_conn.attrib.get('dbclass', ''),
                                    'initial_sql': (
                                        (nc_conn.attrib.get('one-time-sql') or '') or
                                        (nc_conn.attrib.get('initial-sql') or '') or
                                        (nc_conn.attrib.get('initial_sql') or '')
                                    ).strip()
                                }
                    
                    if named_connections:
                        conn_info['named_connections'] = named_connections
                
                # Get extract information with more details
                extract = ds.find('.//extract')
                extract_info = {}
                if extract is not None:
                    extract_info = {
                        'has_extract': True,
                        'type': extract.get('type', 'N/A'),
                        'refresh_time': extract.get('refresh-time', ''),
                        'incremental_updates': extract.get('incremental-updates', 'false').lower() == 'true',
                        'aggregations_hidden': extract.get('aggregations-hidden', 'false').lower() == 'true',
                        'connection_updated': extract.get('connection-updated', 'false').lower() == 'true'
                    }
                else:
                    extract_info = {
                        'has_extract': False,
                        'type': 'N/A'
                    }
                
                # Extract tables and columns with enhanced metadata
                tables = []
                processed_tables = set()  # Track processed tables to avoid duplicates
                
                # First pass: extract all tables from <table> elements
                for table in ds.findall('.//table'):
                    # Get and clean table attributes
                    table_name = table.get('name', 'Unnamed_Table').strip()
                    table_type = table.get('table', 'N/A').strip()
                    table_id = table.get('id', '').strip()
                    table_schema = table.get('schema', '').strip()
                    table_sql = table.get('sql', '').strip()
                    
                    # Get connection details for more precise deduplication
                    connection = table.get('connection', {})
                    dbname = str(connection.get('dbname', '')).lower().strip()
                    server = str(connection.get('server', '')).lower().strip()
                    dbclass = str(connection.get('class', '')).lower().strip()
                    
                    # Create a comprehensive unique key for this table
                    # Include all identifying information to ensure accurate deduplication
                    table_key_components = [
                        ds_name.lower().strip(),
                        table_name.lower().strip(),
                        table_schema.lower().strip(),
                        table_type.lower().strip(),
                        dbname,
                        server,
                        dbclass,
                        str(hash(table_sql.lower().strip()) if table_sql else '')  # Hash SQL to handle large queries
                    ]
                    
                    # Create a normalized key that's consistent for the same table
                    table_key = '|'.join(table_key_components)
                    
                    # Skip if we've already processed this table
                    if table_key in processed_tables:
                        logger.debug(
                            f"Skipping duplicate table in datasource '{ds_name}': "
                            f"{table_schema}.{table_name} (type: {table_type}, "
                            f"db: {dbname}, server: {server})"
                        )
                        continue
                        
                    # Add to processed tables
                    processed_tables.add(table_key)
                    
                    # Get table metadata
                    table_metadata = {
                        'id': table_id,
                        'name': table_name,
                        'type': table_type,
                        'connection': table.get('connection', ''),
                        'schema': table_schema,
                        'sql': table_sql,
                        'is_sql_derived': bool(table_sql),
                        'columns': []
                    }
                    
                    # Extract columns from this table
                    for col in table.findall('.//column'):
                        col_name = col.get('name', 'Unnamed_Column')
                        col_id = col.get('id', '')
                        data_type = col.get('datatype', 'string')
                        
                        # Handle calculated fields
                        calc_elem = col.find('.//calculation')
                        is_calc = calc_elem is not None or ('formula' in col.attrib)
                        calc_text = ''
                        
                        # Extract calculation formula
                        if calc_elem is not None:
                            # Prefer formula attribute, fall back to text content
                            calc_attr = calc_elem.get('formula', '')
                            if calc_attr:
                                calc_text = calc_attr
                            elif calc_elem.text:
                                calc_text = calc_elem.text.strip()
                        elif 'formula' in col.attrib:
                            calc_text = col.get('formula', '')
                        
                        # Extract format information
                        fmt = col.find('.//format')
                        default_format = {}
                        if fmt is not None:
                            default_format = {
                                'format': fmt.get('format', ''),
                                'decimal_places': fmt.get('decimal-places', ''),
                                'thousands_separator': fmt.get('thousands-separator', ''),
                                'currency_symbol': fmt.get('currency-symbol', '')
                            }
                        
                        # Extract column metadata
                        column_metadata = {
                            'id': col_id,
                            'name': col_name,
                            'data_type': data_type,
                            'role': col.get('role', 'dimension'),
                            'type': col.get('type', 'nominal'),
                            'aggregation': col.get('aggregation', ''),
                            'is_calculated': is_calc,
                            'calculation': calc_text,
                            'default_format': default_format,
                            'description': col.get('description', col.get('caption', '')),
                            'hidden': col.get('hidden', 'no').lower() == 'yes',
                            'ordinal': col.get('ordinal', ''),
                            'semantic_role': col.get('semantic-role', ''),
                            'alias': col.get('alias', '')
                        }
                        
                        # Add to table columns
                        table_metadata['columns'].append(column_metadata)
                    
                    tables.append(table_metadata)
                
                # Second pass: check for tables defined in relations (custom SQL, etc.)
                if not tables:
                    for relation in ds.findall('.//relation'):
                        table_name = relation.get('name', relation.get('table', 'Unnamed_Table'))
                        table_type = relation.get('type', 'N/A')
                        
                        # Check for custom SQL
                        sql = ''
                        sql_elem = relation.find('.//sql')
                        if sql_elem is not None and sql_elem.text and sql_elem.text.strip():
                            sql = sql_elem.text.strip()
                        elif relation.text and relation.text.strip():
                            # Some Tableau versions embed the SQL directly as text inside <relation>
                            sql = relation.text.strip()
                        else:
                            # Some Tableau files store SQL under a <formula> tag or as an attribute
                            formula_elem = relation.find('.//formula')
                            if formula_elem is not None:
                                # Prefer attribute first, then inner text
                                sql = (formula_elem.get('formula', '') or (formula_elem.text.strip() if formula_elem.text else '')).strip()
                            if not sql:
                                # Try a generic child carrying a 'formula' attribute
                                for child in list(relation):
                                    f_attr = child.get('formula') if hasattr(child, 'get') else None
                                    if isinstance(f_attr, str) and f_attr.strip():
                                        sql = f_attr.strip()
                                        break
                            if not sql:
                                # Fallback to relation-level attributes sometimes used
                                sql = relation.get('sql', '') or relation.get('query', '') or relation.get('text', '')
                                sql = sql.strip() if isinstance(sql, str) else ''
                        
                        table_metadata = {
                            'name': table_name,
                            'type': table_type,
                            'is_sql_derived': bool(sql),
                            'sql': sql,
                            'columns': []
                        }
                        
                        # Extract columns from relation
                        for col in relation.findall('.//column'):
                            column_metadata = {
                                'name': col.get('name', 'Unnamed_Column'),
                                'data_type': col.get('datatype', 'string'),
                                'role': col.get('role', 'dimension'),
                                'type': col.get('type', 'nominal'),
                                'aggregation': col.get('aggregation', '')
                            }
                            table_metadata['columns'].append(column_metadata)
                        
                        tables.append(table_metadata)
                # If no explicit <table> entries found, fall back to <relation> nodes as in the reference script
                if not tables:
                    for relation in ds.findall('.//relation'):
                        r_name = relation.get('name') or relation.get('table') or 'Unknown'
                        r_type = relation.get('type', 'N/A')
                        tables.append({
                            'name': r_name,
                            'type': r_type,
                            'columns': []
                        })

                # Also capture columns defined at the datasource level and associate to tables
                # Commonly, Tableau defines columns under <datasource> rather than within <table>
                # Try to infer the table using attributes like 'tablename' or by parsing the column name
                if True:
                    # Build quick index for tables by name (case-insensitive)
                    table_index = {str(t.get('name', '')).lower(): t for t in ds.findall('.//table')}
                    # Ensure a corresponding entry exists in our tables list map
                    tables_by_name = {str(t['name']).lower(): t for t in tables}

                    def resolve_table_for_column(col_name: str, tablename_attr: str = '') -> str:
                        name_l = (tablename_attr or '').strip()
                        if name_l:
                            return name_l
                        # Parse patterns like [schema].[table].[column] or [table].[column]
                        raw = (col_name or '').strip()
                        if raw.startswith('[') and '].[' in raw:
                            parts = [p.strip('[]') for p in raw.split('.')]
                            if len(parts) >= 2:
                                return parts[-2]
                        return 'Unknown'

                    for col in ds.findall('./column'):
                        col_name = col.get('name', '')
                        tablename_attr = col.get('tablename', '') or col.get('table', '')
                        table_name_for_col = resolve_table_for_column(col_name, tablename_attr)

                        # Normalize key
                        key = str(table_name_for_col).lower()
                        if key not in tables_by_name:
                            # Create a new table placeholder if missing
                            tables.append({'name': table_name_for_col or 'Unknown', 'type': 'N/A', 'columns': []})
                            tables_by_name[key] = tables[-1]

                        # Detect calculation
                        calc_elem = col.find('.//calculation')
                        is_calc = calc_elem is not None or ('formula' in col.attrib)
                        calc_text = ''
                        if calc_elem is not None:
                            # Prefer formula attribute on <calculation>
                            calc_attr = calc_elem.get('formula', '')
                            if calc_attr:
                                calc_text = calc_attr
                            elif calc_elem.text:
                                calc_text = calc_elem.text.strip()
                        elif 'formula' in col.attrib:
                            calc_text = col.get('formula', '')

                        # Default format
                        fmt = col.find('.//format')
                        default_format = {'format': fmt.get('format', '')} if fmt is not None else {}

                        tables_by_name[key]['columns'].append({
                            'id': col.get('id', ''),
                            'name': col_name or 'Unnamed_Column',
                            'data_type': col.get('datatype', 'string'),
                            'role': col.get('role', 'dimension'),
                            'aggregation': col.get('aggregation', ''),
                            'type': col.get('type', 'nominal'),
                            'is_calculated': is_calc,
                            'calculation': calc_text,
                            'default_format': default_format,
                            'description': col.get('description', col.get('caption', ''))
                        })
                
                # Third pass: parse <metadata-records><metadata-record class="column"> for robust field mapping
                try:
                    md_records = ds.findall('.//metadata-record')
                except Exception:
                    md_records = []
                for mrec in md_records:
                    try:
                        mclass = (mrec.get('class') or '').strip().lower()
                    except Exception:
                        mclass = ''
                    if mclass not in ('column', 'column-instance'):
                        continue
                    # Prefer explicit child tags as per user's mapping
                    rname = ''
                    lname = ''
                    pname = ''
                    ltype = ''
                    agg = ''
                    try:
                        rn = mrec.find('remote-name')
                        if rn is not None and rn.text:
                            rname = rn.text.strip()
                    except Exception:
                        pass
                    try:
                        ln = mrec.find('local-name')
                        if ln is not None and ln.text:
                            lname = ln.text.strip()
                    except Exception:
                        pass
                    try:
                        pn = mrec.find('parent-name')
                        if pn is not None and pn.text:
                            pname = pn.text.strip()
                    except Exception:
                        pass
                    try:
                        lt = mrec.find('local-type')
                        if lt is not None and lt.text:
                            ltype = lt.text.strip()
                    except Exception:
                        pass
                    try:
                        agge = mrec.find('aggregation')
                        if agge is not None and agge.text:
                            agg = agge.text.strip()
                    except Exception:
                        pass
                    # Stringify attributes for diagnostics and potential role inference
                    attrs_text = ''
                    try:
                        atts = mrec.find('attributes')
                        if atts is not None:
                            parts = []
                            for a in list(atts):
                                try:
                                    nm = a.get('name') or ''
                                    dv = (a.text or '').strip()
                                    if nm or dv:
                                        parts.append(f"{nm}:{dv}")
                                except Exception:
                                    continue
                            attrs_text = '; '.join(parts)
                    except Exception:
                        pass
                    # Determine role (measure/attribute): use existing attribute first, else infer
                    role_val = (mrec.get('role') or '').strip()
                    if not role_val:
                        # Heuristic: numeric types or presence of aggregation => measure, else dimension/attribute
                        try:
                            ltl = (ltype or '').lower()
                            if agg or any(t in ltl for t in ['int', 'real', 'float', 'double', 'number', 'numeric', 'decimal']):
                                role_val = 'measure'
                            else:
                                role_val = 'dimension'
                        except Exception:
                            role_val = 'dimension'
                    # Resolve field and table names
                    field_name = rname or lname or 'Unnamed_Column'
                    table_name_for_col = pname or 'Unknown'
                    key = str(table_name_for_col).lower() or 'unknown'
                    if key not in tables_by_name:
                        tables.append({'name': table_name_for_col or 'Unknown', 'type': 'N/A', 'columns': []})
                        tables_by_name[key] = tables[-1]
                    # Append column derived from metadata-record
                    try:
                        tables_by_name[key]['columns'].append({
                            'id': mrec.findtext('object-id', default='') or '',
                            'name': field_name,
                            'caption': field_name,
                            'data_type': ltype or 'string',
                            'role': role_val,
                            'aggregation': agg,
                            'calculation': '',
                            'default_format': {},
                            'description': '',
                            'attributes_text': attrs_text,
                        })
                    except Exception:
                        # Best-effort append
                        try:
                            tables_by_name[key]['columns'].append({
                                'name': field_name,
                                'data_type': ltype or 'string',
                                'role': role_val,
                                'aggregation': agg,
                            })
                        except Exception:
                            pass
                
                # Create the datasource dictionary with all required fields
                ds_dict = {
                    'name': ds_name,
                    'id': ds_id,
                    'caption': ds.get('caption', ''),
                    'inline': ds.get('inline', 'false').lower() == 'true',
                    'connection': conn_info,
                    'extract': extract_info,
                    'tables': tables,
                    'created': ds.get('created', ''),
                    'modified': ds.get('modified', ''),
                    'description': ds.get('description', '')
                }
                
                datasources.append(ds_dict)
                
            except Exception as e:
                import logging
                logger = logging.getLogger(__name__)
                logger.error(f"Error processing datasource {ds_idx}: {str(e)}", exc_info=True)
                continue
        
        return datasources
    
    def _extract_parameters(self) -> List[Dict[str, str]]:
        """Extract parameter information (robust across Tableau versions)."""
        parameters: List[Dict[str, str]] = []
        seen: set = set()

        def add_param(col_elem: ET.Element) -> None:
            name = col_elem.get('name', '')
            key = name.strip().lower()
            if key and key not in seen:
                seen.add(key)
                parameters.append({
                    'name': name,
                    'caption': col_elem.get('caption', ''),
                    'datatype': col_elem.get('datatype', ''),
                    'param_type': col_elem.get('param-type', ''),
                    'value': col_elem.get('value', '')
                })

        # Heuristic 1: worksheet <param> references
        for ws in self.root.findall('.//worksheet'):
            for p in ws.findall('.//param'):
                name = p.get('name') or ''
                if name:
                    seen.add(name.strip().lower())
                    parameters.append({
                        'name': name,
                        'caption': p.get('caption', ''),
                        'datatype': p.get('datatype', ''),
                        'param_type': p.get('param-type', ''),
                        'value': p.get('value', '')
                    })

        # Heuristic 2: columns with role indicating parameters (case-insensitive, with/without brackets)
        for col in self.root.findall('.//column'):
            role = (col.get('role') or '').strip().lower()
            if role in ('[parameters]', 'parameters', 'parameter'):
                add_param(col)

        # Heuristic 3: columns under a Parameters datasource
        for ds in self.root.findall('.//datasource'):
            ds_name = (ds.get('name') or '').strip().lower()
            if 'parameter' in ds_name:
                for col in ds.findall('.//column'):
                    add_param(col)

        print(f"Found {len(parameters)} parameters in the workbook")
        return parameters
    
    def _extract_calculations(self) -> List[Dict[str, str]]:
        """
        Extract calculation information from the Tableau workbook.
        Handles different formats of calculations in Tableau XML.
        """
        calculations = []
        
        try:
            # Try the standard XPath for calculations
            for column in self.root.findall('.//column'):
                try:
                    # Check for calculation element in column
                    calc_elem = column.find('.//calculation')
                    if calc_elem is not None:
                        calc_dict = {
                            'name': column.get('name', ''),
                            'caption': column.get('caption', ''),
                            'datatype': column.get('datatype', ''),
                            'role': column.get('role', ''),
                            'formula': (calc_elem.get('formula', '') or (calc_elem.text.strip() if calc_elem.text else ''))
                        }
                        calculations.append(calc_dict)
                except Exception as e:
                    print(f"Error processing calculation in column {column.get('name', 'unknown')}: {str(e)}")
            
            # If no calculations found, try alternative XPath patterns
            if not calculations:
                # Look for columns with formula attribute
                for column in self.root.findall('.//column[@formula]'):
                    try:
                        calc_dict = {
                            'name': column.get('name', ''),
                            'caption': column.get('caption', ''),
                            'datatype': column.get('datatype', ''),
                            'role': column.get('role', ''),
                            'formula': column.get('formula', '')
                        }
                        calculations.append(calc_dict)
                    except Exception as e:
                        print(f"Error processing formula attribute in column {column.get('name', 'unknown')}: {str(e)}")
            
            # Look for calculated fields in other locations
            if not calculations:
                for calc in self.root.findall('.//calculation'):
                    try:
                        parent = calc.getparent()
                        if parent is not None:
                            calc_dict = {
                                'name': parent.get('name', ''),
                                'caption': parent.get('caption', ''),
                                'datatype': parent.get('datatype', ''),
                                'role': parent.get('role', ''),
                                'formula': (calc.get('formula', '') or (calc.text.strip() if calc.text else ''))
                            }
                            calculations.append(calc_dict)
                    except Exception as e:
                        print(f"Error processing calculation element: {str(e)}")
            
            print(f"Found {len(calculations)} calculations in the workbook")
            return calculations
            
        except Exception as e:
            print(f"Error in _extract_calculations: {str(e)}")
            import traceback
            traceback.print_exc()
            return []

    def _get_dashboard_map(self) -> Dict[str, str]:
        """Map worksheet name -> dashboard name using dashboard zones, like the reference script."""
        dashboard_map: Dict[str, str] = {}
        try:
            for dashboard in self.root.findall('.//dashboard'):
                d_name = dashboard.get('name', '')
                for zone in dashboard.findall('.//zone'):
                    s_name = zone.get('name')
                    if s_name:
                        dashboard_map[s_name] = d_name
        except Exception:
            pass
        return dashboard_map
    
    def _extract_relationships(self) -> List[Dict[str, Any]]:
        """
        Extract relationship information from the workbook.
        Handles both explicit relationships (Tableau 2020.2+) and legacy joins.
        """
        relationships: List[Dict[str, Any]] = []
        rel_count = 0

        # Build an object-id -> table/caption map from object-graph to help resolve endpoints
        obj_id_map: Dict[str, Dict[str, str]] = {}
        try:
            for obj in self.root.findall('.//object-graph//objects//object'):
                oid = obj.get('id', '')
                if not oid:
                    continue
                caption = obj.get('caption', '') or obj.get('name', '')
                # Try to pick up a representative relation table/name under properties (prefer non-extract)
                table_name = ''
                rel_name = ''
                try:
                    # Prefer properties without context or where type='table'
                    for props in obj.findall('.//properties'):
                        rel = props.find('relation')
                        if rel is not None:
                            # Choose the first non-empty values encountered
                            rel_name = rel.get('name', rel_name) or rel_name
                            t = rel.get('table', '')
                            if t and not table_name:
                                table_name = t
                except Exception:
                    pass
                obj_id_map[oid] = {
                    'caption': caption or '',
                    'relation_name': rel_name or '',
                    'relation_table': table_name or ''
                }
        except Exception:
            obj_id_map = {}

        # Parse object-graph relationships with expression-based join conditions
        try:
            og_rels = self.root.findall('.//object-graph//relationships//relationship')
            try:
                print(f"Found {len(og_rels)} object-graph relationships in the XML")
            except Exception:
                pass
            for og_rel in og_rels:
                try:
                    rel_id = f'rel_{rel_count}'
                    rel_name = get_attr(og_rel, 'name', f'Relationship {rel_count}')

                    # Endpoints map to object ids
                    ep1 = og_rel.find('first-end-point')
                    ep2 = og_rel.find('second-end-point')
                    ep1_id = ep1.get('object-id') if ep1 is not None else ''
                    ep2_id = ep2.get('object-id') if ep2 is not None else ''
                    # Resolve tables via object map; prefer relation_table then caption
                    def resolve_table(oid: str) -> Tuple[str, str]:
                        info = obj_id_map.get(oid, {})
                        raw_tbl = (info.get('relation_table') or '').strip()
                        cap = (info.get('caption') or '').strip()
                        # Strip surrounding brackets like [Extract].[Foo] or [Orders$]
                        tbl_clean = raw_tbl.strip('[]"\'') if raw_tbl else ''
                        if tbl_clean:
                            # If it's schema-qualified like Extract].[Foo, keep last segment
                            if '].[' in raw_tbl:
                                try:
                                    last_seg = raw_tbl.split('].[')[-1].strip('[]')
                                    tbl_clean = last_seg
                                except Exception:
                                    pass
                            return tbl_clean, cap
                        return cap, cap

                    primary_table, primary_caption = resolve_table(ep1_id)
                    foreign_table, foreign_caption = resolve_table(ep2_id)

                    # Default join type/cardinality if absent in this structure
                    join_type = 'inner'
                    cardinality = 'Many To Many'

                    # Extract expression-based join condition
                    op_symbol = ''
                    left_expr = ''
                    right_expr = ''
                    expr_parent = og_rel.find('expression')
                    if expr_parent is not None:
                        op_symbol = (expr_parent.get('op') or '').strip()
                        expr_children = expr_parent.findall('expression')
                        if len(expr_children) >= 1:
                            left_expr = (expr_children[0].get('op') or '').strip()
                        if len(expr_children) >= 2:
                            right_expr = (expr_children[1].get('op') or '').strip()

                    # Clean column names (remove surrounding brackets)
                    def clean_col(s: str) -> str:
                        try:
                            s = s.strip()
                            if s.startswith('[') and s.endswith(']'):
                                s = s[1:-1]
                            return s
                        except Exception:
                            return s

                    left_col = clean_col(left_expr)
                    right_col = clean_col(right_expr)

                    # Construct relationship entry
                    rel_entry = {
                        'id': rel_id,
                        'name': rel_name,
                        'type': 'relationship',
                        'join_type': join_type,
                        'cardinality': cardinality,
                        'primary_table': primary_table or primary_caption or 'N/A',
                        'primary_columns': [left_col] if left_col else [],
                        'foreign_table': foreign_table or foreign_caption or 'N/A',
                        'foreign_columns': [right_col] if right_col else [],
                        'join_conditions': []
                    }
                    # Add top-level operator for fallback logic in preparer
                    if op_symbol:
                        rel_entry['operator'] = op_symbol
                    if left_col or right_col or op_symbol:
                        rel_entry['join_conditions'].append({
                            'left': left_col or '',
                            'right': right_col or '',
                            'left_table': (primary_table or primary_caption or ''),
                            'right_table': (foreign_table or foreign_caption or ''),
                            'left_column': left_col or '',
                            'right_column': right_col or '',
                            'operator': op_symbol or '='
                        })

                    try:
                        print(f"Adding object-graph relationship: id={rel_id}, left={left_col}, right={right_col}, op={op_symbol}, tables=({primary_table},{foreign_table})")
                    except Exception:
                        pass
                    relationships.append(rel_entry)
                    rel_count += 1
                except Exception as e:
                    print(f"Error processing object-graph relationship: {str(e)}")
        except Exception:
            pass

        # Prefer explicit relationships (Tableau 2020.2+)
        for rel in xpath(self.root, './/relationship'):
            try:
                rel_id = f'rel_{rel_count}'
                rel_name = get_attr(rel, 'name', f'Relationship {rel_count}')

                # Direct table-references case
                table_refs = xpath(rel, './/table-reference')
                from_table = None
                to_table = None
                from_cols: List[str] = []
                to_cols: List[str] = []
                for tref in table_refs:
                    t_type = (get_attr(tref, 'type', 'from') or 'from').lower()
                    t_name = get_attr(tref, 'table', 'N/A')
                    cols = [get_attr(c, 'column', 'N/A') for c in xpath(tref, './/column-reference') if get_attr(c, 'column')]
                    if t_type == 'from':
                        from_table = t_name
                        from_cols = cols or from_cols
                    else:
                        to_table = t_name
                        to_cols = cols or to_cols

                join_type = get_attr(rel, 'join-type', get_attr(rel, 'join_type', 'inner')).lower()
                cardinality = (get_attr(rel, 'cardinality', 'many-to-many') or 'many-to-many').replace('-', ' ').title()

                # Helper to normalize table names (strip brackets, schema and trailing $)
                def _norm_tbl(val: str) -> str:
                    try:
                        s = (val or '').strip().strip('[]"\'')
                        # If schema-qualified like [Extract].[Foo], keep last segment
                        if '].[' in val:
                            s = val.split('].[')[-1].strip('[]')
                        if s.endswith('$'):
                            s = s[:-1]
                        return s
                    except Exception:
                        return val

                # Build the relationship entry with placeholders
                rel_entry = {
                    'id': rel_id,
                    'name': rel_name,
                    'type': 'relationship',
                    'join_type': join_type,
                    'cardinality': cardinality,
                    'primary_table': _norm_tbl(from_table or 'N/A'),
                    'primary_columns': [c.strip('[]"\'') for c in (from_cols or [])],
                    'foreign_table': _norm_tbl(to_table or 'N/A'),
                    'foreign_columns': [c.strip('[]"\'') for c in (to_cols or [])],
                    'is_active': True,
                    'is_required': False,
                    'join_conditions': []
                }

                # Case A: we have explicit column references under table-reference
                if from_cols and to_cols:
                    for i in range(min(len(from_cols), len(to_cols))):
                        rel_entry['join_conditions'].append({
                            'left': from_cols[i].strip('[]"\''),
                            'right': to_cols[i].strip('[]"\''),
                            'left_table': rel_entry['primary_table'],
                            'right_table': rel_entry['foreign_table'],
                            'left_column': from_cols[i].strip('[]"\''),
                            'right_column': to_cols[i].strip('[]"\''),
                            'operator': '='
                        })
                    rel_entry['operator'] = '='

                # Case B: legacy-like left/right attributes on relationship
                elif get_attr(rel, 'left') and get_attr(rel, 'right'):
                    left = get_attr(rel, 'left', '')
                    right = get_attr(rel, 'right', '')
                    if left and right and '.' in left and '.' in right:
                        lt, lc = left.split('.', 1)
                        rt, rc = right.split('.', 1)
                        rel_entry['primary_table'] = _norm_tbl(lt)
                        rel_entry['foreign_table'] = _norm_tbl(rt)
                        rel_entry['primary_columns'] = [lc.strip('[]"\'')]
                        rel_entry['foreign_columns'] = [rc.strip('[]"\'')]
                        rel_entry['join_conditions'].append({
                            'left': lc.strip('[]"\''),
                            'right': rc.strip('[]"\''),
                            'left_table': rel_entry['primary_table'],
                            'right_table': rel_entry['foreign_table'],
                            'left_column': lc.strip('[]"\''),
                            'right_column': rc.strip('[]"\''),
                            'operator': '='
                        })
                        rel_entry['operator'] = '='

                # Case C: fallback – correlate with object-graph relationship endpoints and expression
                else:
                    try:
                        pt = rel_entry['primary_table']
                        ft = rel_entry['foreign_table']
                        def _same(a: str, b: str) -> bool:
                            return _norm_tbl(a).lower() == _norm_tbl(b).lower()

                        matched = False
                        for og_rel in self.root.findall('.//object-graph//relationships//relationship'):
                            ep1 = og_rel.find('first-end-point')
                            ep2 = og_rel.find('second-end-point')
                            ep1_id = ep1.get('object-id') if ep1 is not None else ''
                            ep2_id = ep2.get('object-id') if ep2 is not None else ''
                            t1, c1 = resolve_table(ep1_id)
                            t2, c2 = resolve_table(ep2_id)
                            # try both directions
                            if (_same(t1, pt) and _same(t2, ft)) or (_same(t1, ft) and _same(t2, pt)):
                                expr = og_rel.find('expression')
                                if expr is not None:
                                    op_symbol = expr.get('op', '=') or '='
                                    sub = expr.findall('expression')
                                    if len(sub) >= 2:
                                        left_expr = sub[0].get('op', '')
                                        right_expr = sub[1].get('op', '')
                                        def _clean_col(s: str) -> str:
                                            try:
                                                s = (s or '').strip()
                                                if s.startswith('[') and s.endswith(']'):
                                                    s = s[1:-1]
                                                return s
                                            except Exception:
                                                return s
                                        lcol = _clean_col(left_expr)
                                        rcol = _clean_col(right_expr)
                                        # align left/right tables to primary/foreign tables
                                        left_table = pt
                                        right_table = ft
                                        # if og order is reversed, swap
                                        if _same(t1, ft) and _same(t2, pt):
                                            left_table, right_table = right_table, left_table
                                        rel_entry['join_conditions'].append({
                                            'left': lcol,
                                            'right': rcol,
                                            'left_table': left_table,
                                            'right_table': right_table,
                                            'left_column': lcol,
                                            'right_column': rcol,
                                            'operator': op_symbol
                                        })
                                        rel_entry['operator'] = op_symbol
                                        matched = True
                                        break
                        # If still no join conditions, leave empty; preparer will handle gracefully
                    except Exception as _:
                        pass

                # Skip appending empty placeholder relationships with no tables and no conditions
                pt_val = (rel_entry.get('primary_table') or '').strip().upper()
                ft_val = (rel_entry.get('foreign_table') or '').strip().upper()
                has_conditions = bool(rel_entry.get('join_conditions'))
                if not ((pt_val in ('', 'N/A')) and (ft_val in ('', 'N/A')) and not has_conditions):
                    relationships.append(rel_entry)
                    rel_count += 1
            except Exception as e:
                print(f"Error processing relationship: {str(e)}")

        # If none found, parse legacy joins under datasources
        if not relationships:
            for ds in xpath(self.root, './/datasource'):
                ds_name = get_attr(ds, 'name', 'Unnamed Datasource')
                for rel in xpath(ds, './/relation'):
                    try:
                        # Legacy: relation often contains join elements and/or expressions
                        join_type = get_attr(rel, 'type', 'inner').lower()
                        left = get_attr(rel, 'left', '')
                        right = get_attr(rel, 'right', '')
                        
                        # Split into table/column if possible
                        if '.' in left and '.' in right:
                            left_table, left_col = left.split('.', 1)
                            right_table, right_col = right.split('.', 1)
                            
                            relationships.append({
                                'id': f'legacy_rel_{rel_count}',
                                'name': f'Join {rel_count} in {ds_name}',
                                'type': 'join',
                                'join_type': join_type,
                                'cardinality': get_attr(rel, 'cardinality', 'many-to-many'),
                                'primary_table': left_table.strip('[]"\''),
                                'primary_columns': [left_col.strip('[]"\'')],
                                'foreign_table': right_table.strip('[]"\''),
                                'foreign_columns': [right_col.strip('[]"\'')],
                                'is_active': True,
                                'is_required': False
                            })
                            rel_count += 1
                    except Exception as e:
                        print(f"Error processing legacy relation: {str(e)}")
                        continue
        
        # If still no relationships, look for table connections
        if not relationships:
            for conn in self.root.findall('.//connection'):
                try:
                    rel_dict = {
                        'id': f'conn_{rel_count}',
                        'name': 'Table Connection',
                        'type': 'connection',
                        'class': conn.get('class', ''),
                        'dbname': conn.get('dbname', ''),
                        'server': conn.get('server', ''),
                        'username': conn.get('username', '')
                    }
                    relationships.append(rel_dict)
                    rel_count += 1
                except Exception as e:
                    print(f"Error processing connection: {str(e)}")
                    continue
        
        return relationships
        
    def _extract_filters(self) -> List[Dict[str, Any]]:
        """
        Extract filter information from the workbook.
        Handles both worksheet-level and source-level filters.
        Returns detailed filter information including values, types, and configurations.
        """
        filters = []
        
        # Extract worksheet filters
        for ws in self.root.findall('.//worksheet'):
            ws_name = ws.get('name', 'Unnamed Worksheet')
            
            # Extract filters from worksheet
            for f in ws.findall('.//filter'):
                filter_dict = {
                    'class': 'worksheet',
                    'worksheet': ws_name,
                    'name': f.get('name', ''),
                    'field': f.get('column', ''),
                    'filter_type': f.get('filter-type', ''),
                    'role': f.get('role', ''),
                    'is_global': f.get('scope', '').lower() == 'global',
                    'is_exclude': f.get('exclude', 'no').lower() == 'yes',
                    'is_hidden': f.get('hidden', 'no').lower() == 'yes',
                    'values': [],
                    'config': {}
                }
                
                # Extract filter values with more detail
                values = []
                # Member values (direct)
                for member in f.findall('.//member'):
                    value = member.get('value', '')
                    if value:
                        values.append({
                            'value': value,
                            'type': 'member',
                            'formatted_value': member.get('caption', value)
                        })
                
                # Groupfilter members
                for gf in f.findall('.//groupfilter'):
                    if gf.get('function') == 'member':
                        mv = gf.get('member', '')
                        if mv:
                            values.append({
                                'value': mv,
                                'type': 'group_member',
                                'formatted_value': gf.get('caption', mv)
                            })
                
                # Domain members (when embedded under domain/enumeration)
                if not values:
                    for dmem in f.findall('.//domain//member'):
                        dv = dmem.get('value', '')
                        if dv:
                            values.append({
                                'value': dv,
                                'type': 'member',
                                'formatted_value': dmem.get('caption', dv)
                            })

                # Range filters
                range_start = f.find('.//range/start')
                range_end = f.find('.//range/end')
                if range_start is not None and range_end is not None:
                    values.append({
                        'type': 'range',
                        'start': range_start.get('value', ''),
                        'end': range_end.get('value', ''),
                        'inclusive': range_start.get('inclusive', 'yes').lower() == 'yes' and 
                                    range_end.get('inclusive', 'yes').lower() == 'yes'
                    })
                
                # Extract filter configuration
                config = {}
                for attr in ['aggregation', 'date-format', 'time-format', 'datatype']:
                    if attr in f.attrib:
                        config[attr] = f.get(attr)
                
                # Handle special filter types
                if f.get('filter-type') == 'categorical':
                    config['selection_type'] = f.get('selection-type', f.get('selection', 'all'))

                # Build state information
                state = {}
                # selection (some workbooks use selection or selection-type)
                sel_attr = f.get('selection') or f.get('selection-type')
                if sel_attr:
                    state['selection'] = sel_attr
                # wildcard/pattern (commonly for string wildcard filters)
                pat = f.get('wildcard') or f.get('pattern')
                if pat:
                    state['wildcard'] = pat
                # range shorthand for preparer
                if range_start is not None and range_end is not None:
                    state['range'] = [range_start.get('value', ''), range_end.get('value', '')]
                # is_all_selected heuristic
                if str(f.get('selection-type', '')).lower() == 'all' or str(f.get('selection', '')).lower() == 'all':
                    state['is_all_selected'] = True
                
                filter_dict['values'] = values
                filter_dict['config'] = config
                if state:
                    filter_dict['state'] = state
                
                # For source filters, add datasource information
                if 'datasource' in f.attrib:
                    filter_dict['source_datasource'] = f.get('datasource')
                
                filters.append(filter_dict)
        
        # Extract datasource filters (source level)
        for ds in self.root.findall('.//datasource'):
            ds_name = ds.get('name', 'Unnamed Datasource')
            
            # Extract filters from datasource
            for f in ds.findall('.//filter'):
                filter_dict = {
                    'class': 'source',
                    'datasource': ds_name,
                    'name': f.get('name', ''),
                    'field': f.get('column', ''),
                    'filter_type': f.get('filter-type', ''),
                    'role': f.get('role', ''),
                    'is_global': True,  # Source filters are always global
                    'is_exclude': f.get('exclude', 'no').lower() == 'yes',
                    'is_hidden': f.get('hidden', 'no').lower() == 'yes',
                    'values': [],
                    'config': {}
                }
                
                # Extract filter values with more detail
                values = []
                
                # Member values
                for member in f.findall('.//member'):
                    value = member.get('value', '')
                    if value:
                        values.append({
                            'value': value,
                            'type': 'member',
                            'formatted_value': member.get('caption', value)
                        })
                
                # Groupfilter members
                for gf in f.findall('.//groupfilter'):
                    if gf.get('function') == 'member':
                        mv = gf.get('member', '')
                        if mv:
                            values.append({
                                'value': mv,
                                'type': 'group_member',
                                'formatted_value': gf.get('caption', mv)
                            })

                # Domain members (when embedded under domain/enumeration)
                if not values:
                    for dmem in f.findall('.//domain//member'):
                        dv = dmem.get('value', '')
                        if dv:
                            values.append({
                                'value': dv,
                                'type': 'member',
                                'formatted_value': dmem.get('caption', dv)
                            })

                # Special handling for date ranges
                range_start = f.find('.//range/start')
                range_end = f.find('.//range/end')
                if range_start is not None and range_end is not None:
                    values.append({
                        'type': 'range',
                        'start': range_start.get('value', ''),
                        'end': range_end.get('value', ''),
                        'inclusive': range_start.get('inclusive', 'yes').lower() == 'yes' and 
                                    range_end.get('inclusive', 'yes').lower() == 'yes'
                    })

                # Extract filter configuration
                config = {}
                for attr in ['aggregation', 'date-format', 'time-format', 'datatype']:
                    if attr in f.attrib:
                        config[attr] = f.get(attr)

                # Handle special filter types
                if f.get('filter-type') == 'categorical':
                    config['selection_type'] = f.get('selection-type', f.get('selection', 'all'))

                # Build state information
                state = {}
                sel_attr = f.get('selection') or f.get('selection-type')
                if sel_attr:
                    state['selection'] = sel_attr
                pat = f.get('wildcard') or f.get('pattern')
                if pat:
                    state['wildcard'] = pat
                if range_start is not None and range_end is not None:
                    state['range'] = [range_start.get('value', ''), range_end.get('value', '')]
                if str(f.get('selection-type', '')).lower() == 'all' or str(f.get('selection', '')).lower() == 'all':
                    state['is_all_selected'] = True

                filter_dict['values'] = values
                filter_dict['config'] = config
                if state:
                    filter_dict['state'] = state
                
                # Add table information if available
                table = f.find('.//table')
                if table is not None:
                    filter_dict['table'] = table.get('name', '')
                
                filters.append(filter_dict)
        
        # Extract extract filters (for extracts)
        for extract in self.root.findall('.//extract'):
            for f in extract.findall('.//filter'):
                filter_dict = {
                    'class': 'extract',
                    'datasource': extract.getparent().get('name', 'Unnamed Extract'),
                    'name': f.get('name', ''),
                    'field': f.get('column', ''),
                    'filter_type': f.get('filter-type', ''),
                    'role': 'filter',
                    'is_global': True,
                    'is_exclude': f.get('exclude', 'no').lower() == 'yes',
                    'is_hidden': f.get('hidden', 'no').lower() == 'yes',
                    'values': [],
                    'config': {}
                }
                
                # Extract filter values
                values = []
                for member in f.findall('.//member'):
                    value = member.get('value', '')
                    if value:
                        values.append({
                            'value': value,
                            'type': 'member',
                            'formatted_value': member.get('caption', value)
                        })
                
                filter_dict['values'] = values
                filters.append(filter_dict)
        
        return filters
    
    def _extract_sql_queries(self) -> List[Dict[str, str]]:
        """Extract SQL queries from custom SQL data sources and initial SQL."""
        queries = []
        try:
            # Pattern 1: Custom SQL in relation/sql elements
            for query in self.root.findall('.//relation'):
                sql_text = ''
                sql_elem = query.find('.//sql')
                if sql_elem is not None and sql_elem.text and sql_elem.text.strip():
                    sql_text = sql_elem.text.strip()
                elif query.text and query.text.strip():
                    # SQL directly inside <relation> text content
                    sql_text = query.text.strip()
                else:
                    # Support <formula> tag or attribute
                    formula_elem = query.find('.//formula')
                    if formula_elem is not None:
                        sql_text = (formula_elem.get('formula', '') or (formula_elem.text.strip() if formula_elem.text else '')).strip()
                    if not sql_text:
                        # any child with 'formula' attribute
                        for child in list(query):
                            f_attr = child.get('formula') if hasattr(child, 'get') else None
                            if isinstance(f_attr, str) and f_attr.strip():
                                sql_text = f_attr.strip()
                                break
                    if not sql_text:
                        # relation-level attributes fallback
                        fallback = query.get('sql', '') or query.get('query', '') or query.get('text', '')
                        sql_text = fallback.strip() if isinstance(fallback, str) else ''
                if sql_text:
                    queries.append({
                        'type': 'custom_sql',
                        'name': query.get('name', 'Unnamed Query'),
                        'sql': sql_text
                    })
            
            # Pattern 2: Custom SQL in connection attributes (common in Tableau)
            for conn in self.root.findall('.//connection'):
                # Get a name for the connection
                conn_name = conn.get('dbname', conn.get('server', 'Connection'))
                
                # Check for custom-sql-query attribute
                custom_sql = conn.get('custom-sql-query', '').strip()
                if custom_sql:
                    queries.append({
                        'type': 'custom_sql',
                        'name': f"{conn_name} Custom SQL",
                        'sql': custom_sql
                    })
                
                # Check for initial-sql element
                init_sql = conn.find('initial-sql')
                if init_sql is not None and init_sql.text and init_sql.text.strip():
                    queries.append({
                        'type': 'initial_sql',
                        'name': f"{conn_name} Initial SQL",
                        'sql': init_sql.text.strip()
                    })
                # Check for initial SQL in attributes (e.g., one-time-sql or initial-sql)
                init_attr = (
                    (conn.get('one-time-sql') or '') or
                    (conn.get('initial-sql') or '') or
                    (conn.get('initial_sql') or '')
                ).strip()
                if init_attr:
                    queries.append({
                        'type': 'initial_sql',
                        'name': f"{conn_name} Initial SQL (attr)",
                        'sql': init_attr
                    })
            
            # Pattern 3: Named queries (less common)
            for named_query in self.root.findall('.//named-query'):
                sql = named_query.find('query')
                if sql is not None and sql.text and sql.text.strip():
                    queries.append({
                        'type': 'named_query',
                        'name': named_query.get('name', 'Unnamed Query'),
                        'sql': sql.text.strip()
                    })
            
            print(f"Found {len(queries)} SQL queries in the workbook")
            return queries
            
        except Exception as e:
            print(f"Error extracting SQL queries: {str(e)}")
            import traceback
            traceback.print_exc()
            return []
    
    def _extract_dashboards(self) -> List[Dict[str, str]]:
        """Extract dashboard information."""
        dashboards = []
        for dash in self.root.findall('.//dashboard'):
            dash_dict = {
                'name': dash.get('name', ''),
                'style': dash.get('style', '')
            }
            dashboards.append(dash_dict)
        return dashboards
    
    def _extract_worksheets(self) -> List[Dict[str, Any]]:
        """
        Extract comprehensive worksheet information including tables, filters, and other metadata.
        
        Returns:
            List of dictionaries containing detailed worksheet information
        """
        print("\n=== DEBUG: Starting _extract_worksheets ===")
        worksheets = []
        
        # Find all worksheet elements in the XML
        ws_elements = self.root.findall('.//worksheet')
        print(f"Found {len(ws_elements)} worksheet elements in the workbook")
        
        for ws_idx, ws in enumerate(ws_elements, 1):
            try:
                # Basic worksheet information
                ws_name = ws.get('name', f'Worksheet_{ws_idx}')
                print(f"\nProcessing worksheet {ws_idx}: {ws_name}")
                
                ws_dict = {
                    'name': ws_name,
                    'caption': ws.get('caption', ws_name),
                    'id': ws.get('id', ''),
                    'type': 'worksheet',
                    'tables': [],
                    'filters': [],
                    'parameters': [],
                    'used_columns': []
                }
                
                # Extract table information
                tables = ws.findall('.//table')
                if tables:
                    print(f"  - Found {len(tables)} tables in worksheet")
                    for t_idx, table in enumerate(tables, 1):
                        table_name = table.get('name', f'Table_{t_idx}')
                        ws_dict['tables'].append({
                            'name': table_name,
                            'connection': table.get('connection', ''),
                            'schema': table.get('schema', ''),
                            'type': table.get('table_type', 'base')
                        })
                
                # Extract filter information
                filters = ws.findall('.//filter')
                if filters:
                    print(f"  - Found {len(filters)} filters in worksheet")
                    for f in filters:
                        ws_dict['filters'].append({
                            'name': f.get('name', ''),
                            'field': f.get('column', ''),
                            'type': f.get('filter-type', ''),
                            'role': f.get('role', '')
                        })
                
                # Extract parameter information
                parameters = ws.findall('.//param')
                if parameters:
                    print(f"  - Found {len(parameters)} parameters in worksheet")
                    for p in parameters:
                        ws_dict['parameters'].append({
                            'name': p.get('name', ''),
                            'value': p.get('value', ''),
                            'datatype': p.get('datatype', '')
                        })
                
                # Extract column information
                columns = ws.findall('.//column')
                if columns:
                    print(f"  - Found {len(columns)} columns in worksheet")
                    for col in columns:
                        if col.get('name'):  # Only include columns with names
                            ws_dict['used_columns'].append({
                                'name': col.get('name', ''),
                                'caption': col.get('caption', ''),
                                'datatype': col.get('datatype', 'string'),
                                'role': col.get('role', 'dimension')
                            })
                
                worksheets.append(ws_dict)
                
            except Exception as e:
                print(f"Error processing worksheet {ws_idx}: {str(e)}")
                import traceback
                traceback.print_exc()
                continue
        
        print(f"Successfully processed {len(worksheets)} worksheets")
        return worksheets

    def _extract_sets(self) -> List[Dict[str, Any]]:
        """Extract sets defined in the workbook."""
        sets: List[Dict[str, Any]] = []
        try:
            # Pattern 1: dedicated <set> marker under column
            for col in self.root.findall('.//column'):
                ctype = (col.get('type') or '').lower()
                name = col.get('name', '')
                has_set_child = col.find('.//set') is not None
                if ctype == 'set' or has_set_child:
                    sets.append({
                        'name': name,
                        'caption': col.get('caption', ''),
                        'datatype': col.get('datatype', ''),
                        'source': col.get('tablename', '') or col.get('table', '')
                    })

            # Pattern 2: explicit <set> elements (rare)
            for s in self.root.findall('.//set'):
                parent = s
                name = s.get('name', '')
                sets.append({
                    'name': name,
                    'caption': s.get('caption', ''),
                    'datatype': s.get('datatype', ''),
                    'source': s.get('table', '')
                })

            # Pattern 3: references to sets inside filters/fields/calculations
            # Tableau often encodes set fields with tokens like [].[Customer Name Set:nk].[]
            # We'll scan common places and use a regex to capture any bracket token containing 'set:'
            import re
            set_token = re.compile(r"\[([^\]]*?set:[^\]]+)\]", flags=re.IGNORECASE)

            def _maybe_add_set(raw: str):
                if not raw:
                    return
                for m in set_token.finditer(raw):
                    token = m.group(1)  # e.g., 'Customer Name Set:nk'
                    # Extract the base set name before the 'set:' marker
                    parts = token.split('set:', 1)
                    base = parts[0].strip() if parts else token.strip()
                    name_norm = base if base else token.strip()
                    if name_norm:
                        sets.append({
                            'name': f"[{name_norm}]",
                            'caption': name_norm,
                            'datatype': 'set',
                            'source': ''
                        })

            # Scan filter nodes and their attributes/text
            for flt in self.root.findall('.//filter'):
                # Attributes like 'column', 'field', 'name'
                for v in (flt.get('column'), flt.get('field'), flt.get('name')):
                    _maybe_add_set(v if isinstance(v, str) else '')
                # Attribute-based identification of set filters
                cls = (flt.get('class') or '').lower()
                dom = (flt.get('domain-type') or flt.get('domaintype') or '').lower()
                if ('set' in cls) or (dom == 'set'):
                    cand = flt.get('column') or flt.get('field') or flt.get('name') or ''
                    if cand:
                        _maybe_add_set(cand)
                # Any text bodies
                if flt.text:
                    _maybe_add_set(flt.text)

            # Scan generic field/column references where present
            for fld in self.root.findall('.//field'):
                for v in (fld.get('name'), fld.get('column')):
                    _maybe_add_set(v if isinstance(v, str) else '')
                if fld.text:
                    _maybe_add_set(fld.text)

            # Columns that are sets by role/domain-type
            for col in self.root.findall('.//column'):
                role = (col.get('role') or '').lower()
                dom = (col.get('domain-type') or col.get('domaintype') or '').lower()
                if role == 'set' or dom == 'set':
                    nm = col.get('name', '')
                    if nm:
                        _maybe_add_set(nm)

            # Scan calculation formulas
            for calc in self.root.findall('.//calculation'):
                # formula may be attribute or inner text depending on version
                formula = calc.get('formula') or (calc.text if isinstance(calc.text, str) else '')
                _maybe_add_set(formula or '')

            # Deduplicate by name to avoid double counting
            if sets:
                dedup = {}
                for s in sets:
                    key = (s.get('name') or '').strip().lower()
                    if key and key not in dedup:
                        dedup[key] = s
                sets = list(dedup.values())

            # Pattern 4: generic sweep across all element texts and attributes
            try:
                for el in self.root.iter():
                    # text and tail
                    if isinstance(getattr(el, 'text', None), str):
                        _maybe_add_set(el.text)
                    if isinstance(getattr(el, 'tail', None), str):
                        _maybe_add_set(el.tail)
                    # attributes
                    for _, aval in (el.attrib or {}).items():
                        if isinstance(aval, str):
                            _maybe_add_set(aval)
                # Re-dedupe after generic sweep
                if sets:
                    dedup2 = {}
                    for s in sets:
                        key = (s.get('name') or '').strip().lower()
                        if key and key not in dedup2:
                            dedup2[key] = s
                    sets = list(dedup2.values())
            except Exception:
                pass
            # Debug: log summary of detected sets
            try:
                import logging
                lg = logging.getLogger(__name__)
                if sets:
                    sample = [str(s.get('name') or s.get('caption') or '') for s in sets[:5]]
                    lg.debug(f"Detected {len(sets)} sets (sample): {sample}")
                else:
                    lg.debug("Detected 0 sets")
            except Exception:
                pass
        except Exception:
            pass
        return sets

    def _extract_groups(self) -> List[Dict[str, Any]]:
        """Extract groups defined in the workbook."""
        groups: List[Dict[str, Any]] = []
        try:
            # Pattern 1: <group> elements
            for g in self.root.findall('.//group'):
                groups.append({
                    'name': g.get('name', ''),
                    'caption': g.get('caption', ''),
                    'datatype': g.get('datatype', ''),
                    'source': g.get('table', '')
                })

            # Pattern 2: columns typed as group
            for col in self.root.findall('.//column'):
                if (col.get('type') or '').lower() == 'group':
                    groups.append({
                        'name': col.get('name', ''),
                        'caption': col.get('caption', ''),
                        'datatype': col.get('datatype', ''),
                        'source': col.get('tablename', '') or col.get('table', '')
                    })
        except Exception:
            pass
        return groups
    
    def _extract_relationships_debug(self) -> List[Dict[str, Any]]:
        """
        Extract relationship information from the workbook.
        Handles both explicit relationships (Tableau 2020.2+) and legacy joins.
        """
        relationships = []
        print("\n=== DEBUG: Starting _extract_relationships ===")
        
        # Define common Tableau namespaces with fallbacks
        namespaces = {
            'user': 'http://www.tableausoftware.com/xml/user',
            'xsi': 'http://www.w3.org/2001/XMLSchema-instance',
            'tableau': 'http://tableau.com/api',
            '': 'http://tableau.com/api'  # Default namespace
        }
        
        # Function to find elements with namespace handling
        def find_with_ns(element, path):
            # Try the path as-is first (works for elements without namespaces)
            result = element.find(path)
            if result is not None:
                return result
                
            # If not found, try with each known namespace
            for ns_uri in namespaces.values():
                if ns_uri:  # Skip empty namespace if any
                    # Try with namespace in the path
                    namespaced_path = path.replace('/', f'/{{"{ns_uri}"}}')
                    result = element.find(namespaced_path)
                    if result is not None:
                        return result
            
            # If still not found, try with direct tag name (as a fallback)
            if '/' in path:
                tag = path.split('/')[-1]
                for elem in element.iter():
                    if elem.tag.endswith(tag) or elem.tag == tag:
                        return elem
            
            return None
        
        try:
            # Debug: Print the first 1000 characters of the XML to see the structure
            try:
                xml_str = ET.tostring(self.root, encoding='unicode', method='xml')
                print(f"\n=== XML SAMPLE (first 1000 chars) ===\n{xml_str[:1000]}...")
                
                # Debug: Save the full XML to a file for inspection
                with open('tableau_workbook_debug.xml', 'w', encoding='utf-8') as f:
                    f.write(xml_str)
                print("\n=== Full XML saved to tableau_workbook_debug.xml ===")
            except Exception as e:
                print(f"\n=== Error generating debug XML: {str(e)} ===")
            
            # First, let's check if there are any datasources with connections
            print("\n=== Checking for datasources with connections ===")
            
            # Try different XPath patterns to find datasources
            datasources = []
            
            # Try multiple namespace variations
            possible_paths = [
                ('.//datasource', 'Default namespace'),
                ('.//datasources/datasource', 'Nested datasources'),
                ('.//tableau:datasource', 'Tableau namespace'),
                ('.//user:datasource', 'User namespace')
            ]
            
            for path, desc in possible_paths:
                try:
                    found = self.root.findall(path, namespaces)
                    if found:
                        print(f"Found {len(found)} datasources using {desc} path")
                        datasources.extend(found)
                except Exception as e:
                    print(f"Error with path '{path}': {str(e)}")
            
            # Remove duplicates while preserving order
            seen = set()
            datasources = [x for x in datasources if not (x in seen or seen.add(x))]
            
            print(f"Total unique datasources found: {len(datasources)}")
            
            # If still no datasources, try a more aggressive search
            if not datasources:
                print("No datasources found with standard paths, trying aggressive search...")
                for elem in self.root.iter():
                    if 'datasource' in elem.tag.lower():
                        datasources.append(elem)
                print(f"Found {len(datasources)} potential datasources through aggressive search")
            
            for ds_idx, ds in enumerate(datasources):
                ds_name = ds.get('name', f'Datasource_{ds_idx}')
                print(f"\nDatasource {ds_idx + 1}: {ds_name}")
                
                # Check for named-connections
                named_connections = ds.findall('.//named-connections/named-connection')
                print(f"  - Found {len(named_connections)} named connections")
                
                # Check for connections
                connections = ds.findall('.//connection')
                print(f"  - Found {len(connections)} direct connections")
                
                # Check for tables with joins
                tables = ds.findall('.//table')
                print(f"  - Found {len(tables)} tables")
                
                for t_idx, table in enumerate(tables):
                    table_name = table.get('name', f'Table_{t_idx}')
                    print(f"    Table {t_idx + 1}: {table_name}")
                    
                    # Check for joins in this table
                    joins = table.findall('.//join')
                    print(f"    - Found {len(joins)} joins in this table")
                    
                    for join in joins:
                        join_type = join.get('join-type', 'inner')
                        print(f"      Join type: {join_type}")
            
            # Extract explicit relationships (Tableau 2020.2+)
            print("\n=== Looking for explicit relationships (Tableau 2020.2+) ===")
            relations = self.root.findall('.//relation')
            print(f"Found {len(relations)} <relation> elements in the XML")
            
            for rel_idx, rel in enumerate(relations):
                rel_type = rel.get('type', 'unknown')
                rel_name = rel.get('name', f'relation_{rel_idx}')
                print(f"\nProcessing relation {rel_idx + 1}: type='{rel_type}', name='{rel_name}'")
                
                # Print all attributes of this relation for debugging
                print(f"  Attributes: {rel.attrib}")
                
                if rel_type == 'table':
                    print("  - Skipping table reference")
                    continue
                    
                rel_dict = {
                    'id': rel.get('id', ''),
                    'name': rel.get('name', ''),
                    'type': 'relationship',
                    'tables': [],
                    'join_type': 'inner',  # Default join type
                    'cardinality': 'many-to-many'  # Default cardinality
                }
                # Attempt to capture actual Custom SQL text present within this <relation>
                try:
                    sql_text = ''
                    sql_elem = rel.find('.//sql')
                    if sql_elem is not None and getattr(sql_elem, 'text', None) and sql_elem.text.strip():
                        sql_text = sql_elem.text.strip()
                    elif getattr(rel, 'text', None) and rel.text and rel.text.strip():
                        # SQL directly inside <relation> text content
                        sql_text = rel.text.strip()
                    else:
                        # Support <formula> tag or attribute on children
                        formula_elem = rel.find('.//formula')
                        if formula_elem is not None:
                            candidate = (formula_elem.get('formula', '') or (formula_elem.text.strip() if formula_elem.text else '')).strip()
                            if candidate:
                                sql_text = candidate
                        if not sql_text:
                            # any child with 'formula' attribute
                            for child in list(rel):
                                f_attr = child.get('formula') if hasattr(child, 'get') else None
                                if isinstance(f_attr, str) and f_attr.strip():
                                    sql_text = f_attr.strip()
                                    break
                        if not sql_text:
                            # relation-level attributes fallback
                            fallback = rel.get('sql', '') or rel.get('query', '') or rel.get('text', '')
                            if isinstance(fallback, str) and fallback.strip():
                                sql_text = fallback.strip()
                    if sql_text:
                        # Store under multiple common keys so downstream preparers can find it
                        rel_dict['custom_sql'] = sql_text
                        rel_dict['sql'] = sql_text
                        rel_dict['query'] = sql_text
                except Exception:
                    # Best-effort; continue without blocking relationships extraction
                    pass
                
                # Extract table information (include multiple possible attrs)
                # 1) Standard <table> elements
                for table in rel.findall('.//table'):
                    table_dict = {
                        'name': table.get('name', ''),
                        'schema': table.get('schema', ''),
                        'connection': table.get('connection', ''),
                        'caption': table.get('caption', ''),
                        'table': table.get('table', ''),
                        'tablename': table.get('tablename', ''),
                    }
                    rel_dict['tables'].append(table_dict)

                # 2) Tableau often encodes tables as <relation type="table" table="[schema].[db].[TABLE]"/>
                #    Include those as tables when present
                for rtab in rel.findall('.//relation'):
                    if (rtab.get('type') or '').lower() == 'table':
                        tbl_attr = rtab.get('table', '') or rtab.get('name', '')
                        cap = rtab.get('name', '')
                        schema = ''
                        name_only = ''
                        try:
                            s = (tbl_attr or '').strip()
                            if '[' in s and ']' in s:
                                parts = [p.strip('[] ') for p in s.split('.') if p]
                                # Expect schema.db.table or db.table; take last as table, prev as schema
                                if len(parts) >= 1:
                                    name_only = parts[-1]
                                if len(parts) >= 2:
                                    schema = parts[-2]
                            elif '.' in s:
                                parts = [p for p in s.split('.') if p]
                                if len(parts) >= 1:
                                    name_only = parts[-1]
                                if len(parts) >= 2:
                                    schema = parts[-2]
                        except Exception:
                            pass
                        table_dict = {
                            'name': name_only or cap or tbl_attr,
                            'schema': schema,
                            'connection': rtab.get('connection', ''),
                            'caption': cap,
                            'table': tbl_attr,
                            'tablename': name_only or cap or tbl_attr,
                        }
                        rel_dict['tables'].append(table_dict)
                
                # Extract join information if available
                join = rel.find('.//join')
                if join is not None:
                    rel_dict.update({
                        'join_type': join.get('type', 'inner'),
                        'cardinality': join.get('cardinality', 'many-to-many')
                    })
                    
                    # Extract join conditions
                    conditions = []
                    for cond in join.findall('.//condition'):
                        conditions.append({
                            'left': cond.get('left', ''),
                            'right': cond.get('right', ''),
                            'operator': cond.get('operator', '=')
                        })
                    if conditions:
                        rel_dict['conditions'] = conditions

                # Derive primary/foreign tables from conditions or tables list
                def _extract_table_from_ref(ref: str) -> str:
                    try:
                        if not isinstance(ref, str) or not ref:
                            return ''
                        s = ref.strip()
                        if '[' in s and ']' in s:
                            parts = [p.strip('[] ') for p in s.split('.') if p]
                            if len(parts) >= 3:
                                return parts[-2]
                            if len(parts) >= 2:
                                return parts[0]
                        if '.' in s:
                            parts = [p for p in s.split('.') if p]
                            return parts[-2] if len(parts) >= 2 else parts[0]
                        return ''
                    except Exception:
                        return ''
                if 'conditions' in rel_dict and rel_dict['conditions']:
                    left_name = _extract_table_from_ref(rel_dict['conditions'][0].get('left', ''))
                    right_name = _extract_table_from_ref(rel_dict['conditions'][0].get('right', ''))
                    if left_name:
                        rel_dict['primary_table'] = left_name
                    if right_name:
                        rel_dict['foreign_table'] = right_name
                # Fallback to tables list order
                if 'primary_table' not in rel_dict or not rel_dict['primary_table']:
                    if rel_dict['tables']:
                        rel_dict['primary_table'] = (
                            rel_dict['tables'][0].get('name') or rel_dict['tables'][0].get('tablename') or rel_dict['tables'][0].get('table') or ''
                        )
                if 'foreign_table' not in rel_dict or not rel_dict['foreign_table']:
                    if len(rel_dict['tables']) >= 2:
                        rel_dict['foreign_table'] = (
                            rel_dict['tables'][1].get('name') or rel_dict['tables'][1].get('tablename') or rel_dict['tables'][1].get('table') or ''
                        )
                # Ensure we append a relationship entry for this <relation>
                try:
                    # Backfill minimal fields if still missing
                    if not rel_dict.get('name'):
                        rel_dict['name'] = f"relation_{rel_idx}"
                    if not rel_dict.get('type'):
                        rel_dict['type'] = 'relationship'
                    # Default Relationship ID based on running count
                    rel_id_val = f"rel_{rel_idx}"
                    rel_dict['id'] = rel_dict.get('id') or rel_id_val
                    relationships.append(rel_dict)
                    rel_count += 1
                except Exception:
                    pass

        except Exception:
            # Wrap entire relationships discovery to avoid breaking extraction on malformed XML
            pass

        # Extract legacy joins (pre-2020.2)
        for ds in self.root.findall('.//datasource'):
            for table in ds.findall('.//table'):
                for join in table.findall('.//join'):
                    join_dict = {
                        'id': f"join_{len(relationships)}",
                        'name': 'Legacy Join',
                        'type': 'legacy_join',
                        'join_type': join.get('join-type', 'inner'),
                        'tables': [],
                        'conditions': []
                    }
                    
                    # Add the left table
                    join_dict['tables'].append({
                        'name': table.get('name', ''),
                        'schema': table.get('schema', ''),
                        'connection': table.get('connection', '')
                    })
                    
                    # Add the right table
                    right_table = join.find('.//table')
                    if right_table is not None:
                        join_dict['tables'].append({
                            'name': right_table.get('name', ''),
                            'schema': right_table.get('schema', ''),
                            'connection': right_table.get('connection', ''),
                            'caption': right_table.get('caption', ''),
                            'table': right_table.get('table', ''),
                            'tablename': right_table.get('tablename', ''),
                        })
                    
                    # Extract join conditions
                    for cond in join.findall('.//condition'):
                        join_dict['conditions'].append({
                            'left': cond.get('left', ''),
                            'right': cond.get('right', ''),
                            'operator': cond.get('operator', '=')
                        })
                    
                    # Append legacy join relationship entry
                    relationships.append(join_dict)
        
        # Always return the collected relationships
        return relationships
    
    

class TableauDatasourceExtractor:
    """Extracts metadata from Tableau datasource files."""
    
    def __init__(self, xml_root):
        self.root = xml_root
    
    def extract_all(self) -> dict:
        """Extract all metadata from the datasource."""
        return {
            'datasource_info': self._extract_datasource_info(),
            'connections': self._extract_connections(),
            'columns': self._extract_columns(),
            'parameters': self._extract_parameters(),
            'calculations': self._extract_calculations(),
            'extracts': self._extract_extracts()
        }
    
    def _extract_datasource_info(self) -> Dict[str, str]:
        """Extract basic datasource information."""
        return {
            'name': self.root.get('name', ''),
            'caption': self.root.get('caption', ''),
            'version': self.root.get('version', ''),
            'formatted_name': self.root.get('formatted-name', '')
        }
    
    def _extract_connections(self) -> List[Dict[str, str]]:
        """Extract connection information."""
        connections = []
        for conn in self.root.findall('.//connection'):
            conn_dict = {
                'class': conn.get('class', ''),
                'dbname': conn.get('dbname', ''),
                'server': conn.get('server', ''),
                'username': conn.get('username', ''),
                'authentication': conn.get('authentication', '')
            }
            connections.append(conn_dict)
        return connections
    
    def _extract_columns(self) -> List[Dict[str, str]]:
        """Extract column information."""
        columns = []
        for col in self.root.findall('.//column'):
            col_dict = {
                'name': col.get('name', ''),
                'caption': col.get('caption', ''),
                'datatype': col.get('datatype', ''),
                'type': col.get('type', ''),
                'role': col.get('role', '')
            }
            columns.append(col_dict)
        return columns
    
    def _extract_parameters(self) -> List[Dict[str, str]]:
        """Extract parameter information."""
        parameters = []
        for param in self.root.findall('.//column'):
            if param.get('role') == '[Parameters]':
                param_dict = {
                    'name': param.get('name', ''),
                    'caption': param.get('caption', ''),
                    'datatype': param.get('datatype', ''),
                    'role': param.get('role', '')
                }
                parameters.append(param_dict)
        return parameters
    
    def _extract_calculations(self) -> List[Dict[str, str]]:
        """Extract calculation information."""
        calculations = []
        for calc in self.root.findall('.//calculation'):
            calc_dict = {
                'formula': calc.text.strip() if calc.text else '',
                'class': calc.get('class', '')
            }
            calculations.append(calc_dict)
        return calculations
    
    def _extract_extracts(self) -> List[Dict[str, str]]:
        """Extract extract information."""
        extracts = []
        for extract in self.root.findall('.//extract'):
            extract_dict = {
                'class': extract.get('class', ''),
                'connection': extract.get('connection', '')
            }
            extracts.append(extract_dict)
        return extracts


def process_workbook_file(file_path: str) -> Dict[str, Any]:
    """
    Process a Tableau workbook file (.twb or .twbx) and extract its metadata.
    
    Args:
        file_path: Path to the Tableau workbook file (.twb or .twbx)
        
    Returns:
        Dictionary containing extracted metadata or None if there was an error
        
    Note:
        This function now handles errors gracefully and logs detailed information
        to help with debugging. It returns None if there's an error instead of raising exceptions.
    """
    import os
    import xml.etree.ElementTree as ET
    import logging
    import traceback
    from typing import Dict, Any, Optional
    
    # Set up logger
    logger = logging.getLogger(__name__)
    
    try:
        logger.info(f"Starting to process workbook file: {file_path}")
        logger.info(f"File exists: {os.path.exists(file_path)}")
        logger.info(f"File size: {os.path.getsize(file_path) if os.path.exists(file_path) else 0} bytes")
        
        # Check if file exists
        if not os.path.exists(file_path):
            error_msg = f"Workbook file not found: {file_path}"
            logger.error(error_msg)
            return None
        
        # Handle .twbx files (zipped workbooks)
        if file_path.lower().endswith('.twbx'):
            logger.info("Processing .twbx file")
            import tempfile
            import zipfile
            
            # Create a temporary directory to extract the .twbx file
            with tempfile.TemporaryDirectory() as temp_dir:
                try:
                    with zipfile.ZipFile(file_path, 'r') as zip_ref:
                        # Find the .twb file in the archive
                        twb_files = [f for f in zip_ref.namelist() if f.lower().endswith('.twb')]
                        logger.info(f"Found {len(twb_files)} .twb files in archive")
                        
                        if not twb_files:
                            error_msg = "No .twb file found in the .twbx archive"
                            logger.error(error_msg)
                            return None
                        
                        # Extract the first .twb file found
                        logger.info(f"Extracting {twb_files[0]} from archive")
                        zip_ref.extract(twb_files[0], temp_dir)
                        twb_path = os.path.join(temp_dir, twb_files[0])
                        
                        # Parse the extracted .twb file
                        logger.info(f"Parsing extracted .twb file: {twb_path}")
                        logger.info(f"Extracted file exists: {os.path.exists(twb_path)}")
                        logger.info(f"Extracted file size: {os.path.getsize(twb_path) if os.path.exists(twb_path) else 0} bytes")
                        
                        # Try to read the file content first
                        try:
                            with open(twb_path, 'r', encoding='utf-8') as f:
                                file_content = f.read(1000)  # Read first 1000 bytes for inspection
                                logger.debug(f"First 1000 chars of file: {file_content}")
                        except Exception as e:
                            logger.warning(f"Could not read file content: {str(e)}")
                        
                        # Parse using xml_utils for robust namespace handling
                        root = parse_xml(twb_path, from_file=True)
                        logger.info("Successfully parsed XML root (twbx)")
                        
                except zipfile.BadZipFile as e:
                    error_msg = f"Invalid .twbx file: {str(e)}"
                    logger.exception(error_msg)
                    return None
                except ET.ParseError as e:
                    error_msg = f"XML parsing error in .twb file: {str(e)}"
                    logger.exception(error_msg)
                    return None
                except Exception as e:
                    error_msg = f"Error processing .twbx file: {str(e)}"
                    logger.exception(f"{error_msg}\n{traceback.format_exc()}")
                    return None
        else:
            # Directly parse .twb files
            logger.info("Processing .twb file")
            try:
                # Try to read the file content first
                try:
                    with open(file_path, 'r', encoding='utf-8') as f:
                        file_content = f.read(1000)  # Read first 1000 bytes for inspection
                        logger.debug(f"First 1000 chars of file: {file_content}")
                except Exception as e:
                    logger.warning(f"Could not read file content: {str(e)}")
                    
                root = parse_xml(file_path, from_file=True)
                logger.info("Successfully parsed XML root (twb)")
                
            except ET.ParseError as e:
                error_msg = f"Error parsing .twb file: {str(e)}"
                logger.exception(error_msg)
                return None
            except Exception as e:
                error_msg = f"Unexpected error processing .twb file: {str(e)}"
                logger.exception(f"{error_msg}\n{traceback.format_exc()}")
                return None
        
        # Create extractor and extract metadata
        try:
            logger.info("Extracting metadata using TableauWorkbookExtractor")
            extractor = TableauWorkbookExtractor(root)
            metadata = extractor.extract_all()
            
            if not metadata:
                error_msg = "No metadata was extracted from the workbook"
                logger.error(error_msg)
                return None
                
            # Add file info to metadata
            metadata['file_info'] = {
                'file_name': os.path.basename(file_path),
                'file_path': os.path.abspath(file_path),
                'file_size': os.path.getsize(file_path),
                'last_modified': os.path.getmtime(file_path)
            }
            
            logger.info("Successfully extracted workbook metadata")
            return metadata
            
        except Exception as e:
            error_msg = f"Error extracting metadata: {str(e)}"
            logger.exception(error_msg)
            return None
            
    except Exception as e:
        error_msg = f"Unexpected error processing workbook: {str(e)}"
        logger.exception(error_msg)
        return None
    
    return metadata
