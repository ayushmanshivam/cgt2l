"""
Data Source Preparer Module

Contains the preparer for the Data Source related sheets in the Excel export.
Handles both the 'Data Sources' and 'Data Source Details' sheets.
"""

from typing import Dict, List, Any, Optional, Set, Tuple
from datetime import datetime
import re
from .base_preparer import BasePreparer
import logging

logger = logging.getLogger(__name__)

class DatasourcePreparer(BasePreparer):
    """
    Preparer for the Data Source related sheets.
    Handles the preparation of data source information for the Excel export.
    Manages both 'Data Sources' and 'Data Source Details' sheets with appropriate data.
    """
    
    def __init__(self, metadata: Dict[str, Any], base_name: str, object_type: str, sheet_name: str = None):
        """
        Initialize the datasource preparer with the sheet name.
        
        Args:
            metadata: The metadata dictionary containing data source information
            base_name: The base name of the workbook or file
            object_type: The type of object being processed (workbook, datasource, etc.)
            sheet_name: The name of the sheet this preparer is handling
        """
        super().__init__(metadata, base_name, object_type)
        self.sheet_name = sheet_name  # Store the sheet name to handle different sheets differently
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare data source information for the Excel export.
        
        Returns:
            List of dictionaries containing data source information
        """
        self._log_debug_info(f"Starting {self.sheet_name} data preparation")
        
        try:
            # Handle different sheet types
            if self.sheet_name and 'detail' in self.sheet_name.lower():
                return self._prepare_datasource_details()
            else:  # Default to 'Data Sources' sheet
                return self._prepare_datasources_list()
                
        except Exception as e:
            error_msg = f"Error preparing {self.sheet_name} data: {str(e)}"
            logger.error(error_msg, exc_info=True)
            
            # Return a minimal row with error information
            error_data = {
                'Workbook Name': self.base_name_only,
                'File Type': self.file_type.upper(),
                'Error': error_msg
            }
            
            # Add sheet-specific fields for better error reporting
            if self.sheet_name and 'detail' in self.sheet_name.lower():
                error_data.update({
                    'Data Source Name': 'Error',
                    'Data Source ID': 'Error',
                    'Connection Type': 'Error',
                    'Status': 'Error'
                })
            else:
                error_data.update({
                    'Data Source Name': 'Error',
                    'Type': 'Error',
                    'Connection Type': 'Error'
                })
                
            return [error_data]
    
    def _prepare_datasources_list(self) -> List[Dict[str, Any]]:
        """
        Prepare the main Data Sources list.
        
        Returns:
            List of dictionaries containing summarized data source information
        """
        result = []
        datasources = self.metadata.get('datasources', [])
        
        if not isinstance(datasources, list):
            self._log_debug_info("No valid datasources found in metadata")
            return []
            
        self._log_debug_info(f"Found {len(datasources)} datasources to process")
        
        # Track unique datasources to avoid duplicates
        processed_datasources = set()
        
        for ds_idx, ds in enumerate(datasources):
            if not isinstance(ds, dict):
                continue
                
            try:
                # Get basic datasource info
                ds_name = self._get_safe_value(ds, 'name', f'Unnamed_Datasource_{ds_idx}')
                ds_id = self._get_safe_value(ds, 'id', f'ds_{ds_idx}')
                # Derive a human-friendly caption for display
                ds_caption = self._derive_datasource_caption(ds, ds_name)
                ds_caption = self._strip_tds_extension(ds_caption)
                
                # Create a unique key for this datasource
                conn = ds.get('connection', {})
                conn_key = self._get_connection_key(ds_name, conn)
                
                # Skip if we've already processed this datasource
                if conn_key in processed_datasources:
                    continue
                    
                processed_datasources.add(conn_key)
                
                # Get connection details with enhanced field extraction
                conn_type = conn.get('class', 'Unknown')
                server = conn.get('server', 'N/A')
                dbname = conn.get('dbname', conn.get('dbname-oracle_sid', 'N/A'))  # Fallback to Oracle SID if available
                schema = conn.get('schema', 'N/A')
                username = conn.get('username', 'N/A')
                port = conn.get('port', 'N/A')
                service = conn.get('service', conn.get('service_name', 'N/A'))  # Try both service and service_name
                warehouse = conn.get('warehouse', 'N/A')
                instance = conn.get('instance', 'N/A')
                dbclass = conn.get('dbclass', 'N/A')
                
                # Check for additional connection details in named connections
                named_connections = conn.get('named_connections', {})
                if named_connections:
                    # Use the first named connection if available
                    first_nc = next(iter(named_connections.values()), {})
                    # Treat empty strings or None as missing too
                    def choose(base_val, nc_val):
                        return base_val if (base_val not in (None, '', 'N/A')) else (nc_val if nc_val not in (None, '') else 'N/A')
                    server = choose(server, first_nc.get('server'))
                    dbname = choose(dbname, first_nc.get('dbname'))
                    schema = choose(schema, first_nc.get('schema'))
                    username = choose(username, first_nc.get('username'))
                    port = choose(port, first_nc.get('port'))
                    service = choose(service, first_nc.get('service'))
                    warehouse = choose(warehouse, first_nc.get('warehouse'))
                
                # Get extract information
                extract = ds.get('extract', {})
                has_extract = extract and isinstance(extract, dict) and extract.get('has_extract', False)
                extract_type = extract.get('type', 'N/A') if has_extract else 'N/A'
                
                # Get table and column counts
                tables = ds.get('tables', [])
                table_count, column_count, custom_sql_count = self._count_tables_columns(tables)
                
                # Get custom SQL if present
                custom_sql = ds.get('custom_sql', {})
                has_custom_sql = bool(custom_sql and isinstance(custom_sql, dict) and custom_sql.get('sql'))
                
                # Get calculated field and LOD counts
                calc_count, lod_count = self._count_calculations(tables)
                
                # Get connection status and last refresh time
                status = self._get_datasource_status(ds)
                last_refreshed = self._get_last_refreshed(ds, extract)
                
                # Create the datasource data dictionary with all required fields
                ds_data = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type.upper(),
                    'Data Source Name': ds_name,
                    'Data Source Caption': ds_caption,
                    'Data Source ID': ds_id,
                    'Type': 'Published' if has_extract else 'Embedded',
                    'Connection Type': conn_type,
                    'Server': server,
                    'Database': dbname,
                    'Schema': schema,  # Schema field
                    'Username': username,  # Username field
                    'Service': service,  # Service field (with fallback to service_name)
                    'Warehouse': warehouse,  # Warehouse field
                    'Port': str(port),  # Port field
                    'Instance': instance,  # Database instance
                    'DB Class': dbclass,  # Database class/type
                    'Connection Type': conn_type,  # Connection type/class
                    'Is Extract': 'Yes' if has_extract else 'No',
                    'Extract Type': extract_type,
                    'Status': status,
                    'Table Count': table_count,
                    'Column Count': column_count,
                    'Custom SQL Count': custom_sql_count,
                    'Calculated Field Count': calc_count,
                    'LOD Calculation Count': lod_count,
                    'Has Custom SQL': 'Yes' if has_custom_sql else 'No',
                    'Created': self._format_date(ds.get('created')),
                    'Last Refreshed': last_refreshed,
                    'Description': self._get_safe_value(ds, 'description', '')
                }
                # Also include explicit lowercase connection fields as requested, with regex derivation for db/schema
                derived_db = dbname
                derived_schema = schema
                if (derived_db in (None, '', 'N/A')) or (derived_schema in (None, '', 'N/A')):
                    try:
                        import re
                        pattern = re.compile(r"\[(?P<db>[^\]]+)\]\.\[(?P<schema>[^\]]+)\]")
                        candidates = []
                        ts = tables if isinstance(tables, list) else (tables or [])
                        for t in ts:
                            if isinstance(t, dict):
                                for k in ('name', 'type'):
                                    v = t.get(k)
                                    if isinstance(v, str):
                                        candidates.append(v)
                        for c in candidates:
                            m = pattern.search(c)
                            if m:
                                if derived_db in (None, '', 'N/A'):
                                    derived_db = m.group('db')
                                if derived_schema in (None, '', 'N/A'):
                                    derived_schema = m.group('schema')
                                break
                    except Exception:
                        pass
                # As another derivation layer, pick first non-N/A database/schema from tables
                if isinstance(tables, list):
                    for t in tables:
                        if not isinstance(t, dict):
                            continue
                        tdb = t.get('database')
                        tsch = t.get('schema')
                        if (derived_db in (None, '', 'N/A')) and isinstance(tdb, str) and tdb and tdb.upper() != 'N/A':
                            derived_db = tdb
                        if (derived_schema in (None, '', 'N/A')) and isinstance(tsch, str) and tsch and tsch.upper() != 'N/A':
                            derived_schema = tsch
                        if (derived_db not in (None, '', 'N/A')) and (derived_schema not in (None, '', 'N/A')):
                            break
                ds_data.update({
                    'dbname': conn.get('dbname') or conn.get('database') or derived_db,
                    'schema': derived_schema,
                    'service': service,
                    'username': username,
                    'warehouse': warehouse,
                    'server': server,
                    'port': port,
                })
                
                # Build enriched Columns primarily from normalized datasource-level columns
                enriched_columns = []
                seen = set()
                ds_cols = ds.get('columns') or []
                # Build a name->table mapping from tables where possible (only when name is unique across tables)
                name_to_table = {}
                name_collisions = set()
                if isinstance(tables, list):
                    for t in tables:
                        if not isinstance(t, dict):
                            continue
                        tname0 = t.get('name') or t.get('table') or t.get('caption') or 'N/A'
                        cols0 = t.get('columns') or t.get('fields') or []
                        if not isinstance(cols0, list):
                            continue
                        for c0 in cols0:
                            if not isinstance(c0, dict):
                                continue
                            nm = c0.get('caption') or c0.get('name')
                            if not nm:
                                continue
                            prev = name_to_table.get(nm)
                            if prev and prev != tname0:
                                name_collisions.add(nm)
                            else:
                                name_to_table[nm] = tname0
                # Remove non-unique mappings
                for nm in name_collisions:
                    if nm in name_to_table:
                        del name_to_table[nm]
                # Prepare unique table name fallback if exactly one
                unique_table_names = []
                if isinstance(tables, list):
                    for t in tables:
                        if isinstance(t, dict):
                            tn = t.get('name') or t.get('table') or t.get('caption')
                            if isinstance(tn, str) and tn and tn.upper() != 'N/A':
                                unique_table_names.append(tn)
                unique_table_names = list(dict.fromkeys(unique_table_names))
                single_table_fallback = unique_table_names[0] if len(unique_table_names) == 1 else None
                if isinstance(ds_cols, list):
                    for c in ds_cols:
                        if not isinstance(c, dict):
                            continue
                        if str(c.get('data_type', '')).lower() == 'table':
                            continue
                        tname = (c.get('table') or None)
                        if not tname:
                            # backfill tname from unique name->table mapping
                            nm = c.get('caption') or c.get('name')
                            if nm and nm in name_to_table:
                                tname = name_to_table[nm]
                        if not tname and single_table_fallback:
                            tname = single_table_fallback
                        tname = tname or 'N/A'
                        name = c.get('caption') or c.get('name')
                        key = (str(name), str(tname))
                        if not name or key in seen:
                            continue
                        ec = {
                            'id': c.get('id'),
                            'name': name,
                            'description': c.get('description', ''),
                            'data_type': c.get('data_type'),
                            'role': c.get('role', 'N/A'),
                            'aggregation': c.get('aggregation', 'N/A'),
                            'default_format': c.get('default_format', ''),
                            'calculation': c.get('calculation'),
                            'is_hidden': bool(c.get('is_hidden', False)),
                            'table': tname or 'N/A'
                        }
                        enriched_columns.append(ec)
                        seen.add(key)
                # Fallback: include any table columns not already captured
                if isinstance(tables, list):
                    for t in tables:
                        if not isinstance(t, dict):
                            continue
                        tname = t.get('name') or t.get('table') or t.get('caption') or 'N/A'
                        cols = t.get('columns') or t.get('fields') or []
                        if not isinstance(cols, list):
                            continue
                        for c in cols:
                            if not isinstance(c, dict):
                                continue
                            if str(c.get('data_type', '')).lower() == 'table':
                                continue
                            name = c.get('caption') or c.get('name')
                            key = (str(name), str(tname))
                            if not name or key in seen:
                                continue
                            ec = {
                                'id': c.get('id'),
                                'name': name,
                                'description': c.get('description', ''),
                                'data_type': c.get('data_type'),
                                'role': c.get('role', 'N/A'),
                                'aggregation': c.get('aggregation', 'N/A'),
                                'default_format': c.get('default_format', ''),
                                'calculation': c.get('calculation'),
                                'is_hidden': bool(c.get('is_hidden', False)),
                                'table': tname
                            }
                            enriched_columns.append(ec)
                            seen.add(key)
                ds_data['Columns'] = enriched_columns
                
                # Add any additional fields
                # Exclude raw 'columns' so we rely on enriched version
                self._add_custom_fields(ds, ds_data, ['name', 'id', 'connection', 'extract', 'tables', 
                                                    'columns', 'custom_sql', 'created', 'modified', 'description'])
                
                result.append(ds_data)
                
                # Log progress for large numbers of datasources
                if (len(processed_datasources) % 10) == 0:
                    self._log_debug_info(f"Processed {len(processed_datasources)} unique datasources")
            
            except Exception as e:
                logger.error(f"Error processing datasource {ds.get('name', f'index_{ds_idx}')}: {str(e)}", exc_info=True)
                continue
        
        # Sort results by data source name for consistent ordering
        result.sort(key=lambda x: str(x.get('Data Source Name', '')).lower())
        
        self._log_debug_info(f"Completed processing {len(result)} unique datasources")
        return result
    
    def _prepare_datasource_details(self) -> List[Dict[str, Any]]:
        """
        Prepare the detailed Data Source information.
        
        Returns:
            List of dictionaries containing detailed data source information
        """
        result = []
        
        # Handle different metadata structures
        if 'datasources' in self.metadata:
            datasources = self.metadata['datasources']
        elif 'datasource_info' in self.metadata:
            datasources = [self.metadata['datasource_info']]
        elif 'datasource' in self.metadata:
            datasources = [self.metadata['datasource']]
        else:
            self._log_debug_info("No valid datasources found in metadata")
            return []
            
        if not isinstance(datasources, list):
            datasources = [datasources] if datasources else []
        
        for ds_idx, ds in enumerate(datasources):
            if not isinstance(ds, dict):
                continue
                
            try:
                # Get basic datasource info
                ds_info = ds.get('datasource_info', ds)  # Handle nested datasource_info
                ds_name = self._get_safe_value(ds_info, 'name', f'Unnamed_Datasource_{ds_idx}')
                ds_id = self._get_safe_value(ds_info, 'id', f'ds_{ds_idx}')
                ds_caption = self._derive_datasource_caption(ds_info, ds_name)
                ds_caption = self._strip_tds_extension(ds_caption)
                
                # Connection details - check both root level and under 'connection' key
                conn = ds.get('connection', {})
                if not conn and 'connection' in ds_info:
                    conn = ds_info.get('connection', {})
                
                # Handle different connection type formats and extract all connection details
                # Here, conn is expected to be a dict built by the extractor
                conn_type = conn.get('class', conn.get('type', 'Unknown'))
                
                # Extract all connection details with fallbacks using dict access
                server = conn.get('server', '')
                dbname = conn.get('dbname', conn.get('dbname-oracle_sid', ''))  # Fallback to Oracle SID if available
                schema = conn.get('schema', '')
                username = conn.get('username', '')
                port = conn.get('port', '')
                service = conn.get('service', conn.get('service_name', ''))  # Try both service and service_name
                warehouse = conn.get('warehouse', '')
                instance = conn.get('instance', '')
                dbclass = conn.get('dbclass', '')
                authentication = conn.get('authentication', '')
                sslmode = conn.get('sslmode', '')
                
                # Check for additional connection details in named connections
                if 'named_connections' in conn:
                    named_connections = conn['named_connections']
                    if named_connections and isinstance(named_connections, dict):
                        # Use the first named connection if available
                        first_nc = next(iter(named_connections.values()), {})
                        if isinstance(first_nc, dict):
                            # Prefer base if truthy; otherwise use named-connection value
                            server = server if server not in (None, '') else first_nc.get('server', server)
                            dbname = dbname if dbname not in (None, '') else first_nc.get('dbname', dbname)
                            schema = schema if schema not in (None, '') else first_nc.get('schema', schema)
                            username = username if username not in (None, '') else first_nc.get('username', username)
                            port = port if port not in (None, '') else first_nc.get('port', port)
                            service = service if service not in (None, '') else first_nc.get('service', service)
                            warehouse = warehouse if warehouse not in (None, '') else first_nc.get('warehouse', warehouse)
                            conn_type = conn_type if conn_type not in (None, '', 'Unknown') else first_nc.get('class', conn_type)
                
                # Extract information - check both root level and under 'extract' key
                extract = ds.get('extract', {})
                if not extract and 'extract' in ds_info:
                    extract = ds_info.get('extract', {})
                    
                has_extract = extract and isinstance(extract, dict) and extract.get('has_extract', False)
                
                # Custom SQL details
                custom_sql = ds.get('custom_sql', {})
                has_custom_sql = bool(custom_sql and isinstance(custom_sql, dict) and custom_sql.get('sql'))
                
                # Get tables - check both root level and under 'tables' key
                tables = ds.get('tables', [])
                if not tables and 'tables' in ds_info:
                    tables = ds_info.get('tables', [])
                    
                # Get table and column counts with better error handling
                table_count, column_count, _ = self._count_tables_columns(tables)
                
                # Get connection status and last refresh time
                status = self._get_datasource_status(ds)
                last_refreshed = self._get_last_refreshed(ds, extract)
                
                # Get owner and project info
                owner_info = ds_info.get('owner', {})
                project_info = ds_info.get('project', {})
                
                # Get all fields from tables for additional metrics
                all_fields = []
                for table in tables if isinstance(tables, list) else []:
                    if isinstance(table, dict):
                        table_fields = table.get('fields', [])
                        if isinstance(table_fields, list):
                            all_fields.extend(table_fields)
                
                # Create the detailed datasource data
                ds_data = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type.upper(),
                    'Data Source Name': ds_name,
                    'Data Source Caption': ds_caption,
                    'Data Source ID': ds_id,
                    'Data Source Type': 'Published' if has_extract else 'Embedded',
                    'Connection Type': conn_type,
                    'Server': server or 'N/A',
                    'Database': dbname or conn.get('database', 'N/A'),  # Handle different field names
                    'Schema': schema or 'N/A',
                    'Username': username or 'N/A',
                    'Port': str(port) if port else 'N/A',
                    'Service': service or 'N/A',
                    'Service Name': conn.get('service_name', 'N/A'),
                    'Warehouse': warehouse or 'N/A',
                    'Instance': instance or 'N/A',
                    'DB Class': dbclass or 'N/A',
                    'Authentication': authentication or 'N/A',
                    'SSL Mode': sslmode or 'N/A',
                    'TNS': conn.get('tns', 'N/A'),
                    'Catalog': conn.get('catalog', 'N/A'),
                    'Initial SQL': conn.get('initial_sql', 'N/A'),
                    'Query Band': conn.get('query_band', 'N/A'),
                    'Service': conn.get('service', 'N/A'),
                    'Is Extract': 'Yes' if has_extract else 'No',
                    'Extract Type': extract.get('type', 'N/A') if has_extract else 'N/A',
                    'Status': status,
                    'Table Count': table_count,
                    'Column Count': column_count,
                    'Fields Count': len(all_fields),
                    'Calculated Fields': sum(1 for f in all_fields if isinstance(f, dict) and f.get('is_calculated', False)),
                    'Measures': sum(1 for f in all_fields if isinstance(f, dict) and f.get('role', '').lower() == 'measure'),
                    'Dimensions': sum(1 for f in all_fields if isinstance(f, dict) and f.get('role', '').lower() == 'dimension'),
                    'Has Custom SQL': 'Yes' if has_custom_sql else 'No',
                    'Custom SQL': custom_sql.get('sql', 'N/A') if has_custom_sql else 'N/A',
                    'Created': self._format_date(ds_info.get('created')),
                    'Last Refreshed': last_refreshed,
                    'Last Modified': self._format_date(ds_info.get('updated', ds_info.get('modified'))),
                    'Description': self._get_safe_value(ds_info, 'description', ''),
                    'Tags': ', '.join(ds_info.get('tags', [])) if isinstance(ds_info.get('tags'), list) else '',
                    'Owner': owner_info.get('name', 'N/A') if isinstance(owner_info, dict) else 'N/A',
                    'Project': project_info.get('name', 'N/A') if isinstance(project_info, dict) else 'N/A',
                    'Is Certified': 'Yes' if ds_info.get('is_certified', False) else 'No'
                }
                
                # Add extract details if available
                if has_extract:
                    ds_data.update({
                        'Extract Filters': extract.get('filters', 'N/A'),
                        'Extract Location': extract.get('location', 'N/A'),
                        'Extract Size (MB)': self._format_extract_size(extract.get('size_bytes')),
                        'Extract Last Refresh': self._format_date(extract.get('last_refresh')),
                        'Extract Next Refresh': self._format_date(extract.get('next_refresh'))
                    })
                
                # Add connection properties
                ds_data.update(self._get_connection_properties(conn))
                
                # Add any additional fields
                self._add_custom_fields(ds, ds_data, ['name', 'id', 'connection', 'extract', 'tables', 
                                                    'custom_sql', 'created', 'modified', 'description', 'tags'])
                
                result.append(ds_data)
                
                # Log progress for large numbers of datasources
                if (ds_idx + 1) % 10 == 0:
                    self._log_debug_info(f"Processed {ds_idx + 1} datasources")
            
            except Exception as e:
                logger.error(f"Error processing datasource details {ds.get('name', f'index_{ds_idx}')}: {str(e)}", exc_info=True)
                continue
        
        # Sort results by data source name for consistent ordering
        result.sort(key=lambda x: str(x.get('Data Source Name', '')).lower())
        
        self._log_debug_info(f"Completed processing {len(result)} datasource details")
        return result

    # --- Caption helpers ---
    def _derive_datasource_caption(self, ds_like: Dict[str, Any], fallback_name: str) -> str:
        """Return a human-friendly caption for a datasource-like dict.
        Prefers explicit 'caption' field; otherwise attempts to extract caption from
        XML-like strings; finally falls back to the provided name.
        """
        try:
            # Prefer explicit caption field if present
            cap = None
            for key in ('caption', 'Caption', 'data_source_caption', 'Data Source Caption'):
                v = ds_like.get(key)
                if isinstance(v, str) and v.strip():
                    cap = v.strip()
                    break
            if not cap:
                # Some shapes may put potential XML-ish node string under 'name' or similar
                candidates = []
                for key in ('raw', 'xml', 'xml_tag', 'name', 'Name'):
                    v = ds_like.get(key)
                    if isinstance(v, str) and v.strip():
                        candidates.append(v)
                for s in candidates:
                    if '<' in s and 'caption' in s.lower():
                        import re
                        m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                        if not m:
                            m = re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                        if m:
                            cap = m.group(1).strip()
                            break
            if not cap:
                # If fallback_name looks readable (not federated.*), use it
                s = str(fallback_name or '').strip()
                if s and not s.lower().startswith('federated.'):
                    cap = s
            return cap or str(fallback_name or '').strip() or 'N/A'
        except Exception:
            return str(fallback_name or '').strip() or 'N/A'

    def _strip_tds_extension(self, caption: str) -> str:
        """Remove .tds or .tdsx from the end of a caption, case-insensitive, preserving other text."""
        try:
            if not isinstance(caption, str):
                return caption
            s = caption.strip()
            low = s.lower()
            for ext in ('.tds', '.tdsx'):
                if low.endswith(ext):
                    return s[:-(len(ext))]
            return s
        except Exception:
            return caption

    # --- Helper methods used by the preparer ---
    def _get_connection_key(self, ds_name: str, conn: Dict[str, Any]) -> str:
        """Create a unique key for a datasource based on name and connection info."""
        if not isinstance(conn, dict):
            conn = {}
        parts = [
            str(ds_name or ''),
            str(conn.get('class', conn.get('type', '')) or ''),
            str(conn.get('server', '') or ''),
            str(conn.get('dbname', conn.get('database', '')) or ''),
            str(conn.get('schema', '') or ''),
            str(conn.get('username', '') or ''),
        ]
        return '|'.join(parts).lower()

    def _count_tables_columns(self, tables: Any) -> tuple[int, int, int]:
        """Count tables, columns, and custom SQL occurrences in a tables structure."""
        table_count = 0
        column_count = 0
        custom_sql_count = 0
        if isinstance(tables, list):
            for t in tables:
                if not isinstance(t, dict):
                    continue
                table_count += 1
                cols = t.get('columns') or t.get('fields') or []
                if isinstance(cols, list):
                    column_count += sum(1 for c in cols if isinstance(c, dict))
                if t.get('custom_sql') or t.get('type', '').lower() == 'custom_sql':
                    custom_sql_count += 1
        return table_count, column_count, custom_sql_count

    def _count_calculations(self, tables: Any) -> tuple[int, int]:
        """Estimate calculated fields and LOD calculations from table columns/fields."""
        calc = 0
        lod = 0
        if isinstance(tables, list):
            for t in tables:
                if not isinstance(t, dict):
                    continue
                cols = t.get('columns') or t.get('fields') or []
                for col in cols if isinstance(cols, list) else []:
                    if not isinstance(col, dict):
                        continue
                    if col.get('is_calculated') or col.get('calculation'):
                        calc += 1
                        # naive LOD detection
                        formula = str(col.get('calculation', '')).upper()
                        if any(tok in formula for tok in ['FIXED', 'INCLUDE', 'EXCLUDE']):
                            lod += 1
        return calc, lod

    def _get_datasource_status(self, ds: Dict[str, Any]) -> str:
        """Basic status placeholder; extend if status present in ds."""
        return ds.get('status', 'Active')

    def _get_last_refreshed(self, ds: Dict[str, Any], extract: Dict[str, Any]) -> str:
        """Return last refresh timestamp if present."""
        if isinstance(extract, dict):
            return self._format_date(extract.get('last_refresh') or extract.get('last_refreshed'))
        return 'N/A'

    def _format_date(self, value: Any) -> str:
        """Lightweight date formatter passthrough; assumes ISO strings already."""
        return value if isinstance(value, str) and value else 'N/A'

    def _format_extract_size(self, size_bytes: Any) -> str:
        try:
            size = float(size_bytes)
        except (TypeError, ValueError):
            return 'N/A'
        return f"{size/1024/1024:.2f}"

    def _get_connection_properties(self, conn: Dict[str, Any]) -> Dict[str, Any]:
        """Return additional connection properties if available."""
        if not isinstance(conn, dict):
            return {}
        extras = {}
        for k in ['sslmode', 'authentication', 'warehouse', 'role', 'odbc-dsn', 'filename', 'worksheet', 'port', 'service']:
            if k in conn and conn[k] not in (None, ''):
                extras[k.replace('_', ' ').title() if isinstance(k, str) else k] = str(conn[k])
        return extras

    def _add_custom_fields(self, source: Dict[str, Any], dest: Dict[str, Any], exclude_keys: List[str]):
        """Copy any additional top-level keys from source to dest, excluding some."""
        if not isinstance(source, dict) or not isinstance(dest, dict):
            return
        excl = set(exclude_keys or [])
        for k, v in source.items():
            if k in excl:
                continue
            if k not in dest and isinstance(k, str):
                dest[k.replace('_', ' ').title()] = v
