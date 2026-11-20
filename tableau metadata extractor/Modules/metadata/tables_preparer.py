"""
Tables Preparer Module

Contains the preparer for the Tables sheet in the Excel export.
"""

from typing import Dict, List, Any, Optional, Set
from .base_preparer import BasePreparer
import logging
import re

logger = logging.getLogger(__name__)

class TablesPreparer(BasePreparer):
    """
    Preparer for the Tables sheet.
    Handles the preparation of table information for the Excel export.
    """
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare table information for the Excel export.
        
        Returns:
            List of dictionaries containing table information
        """
        self._log_debug_info("Starting tables data preparation")
        
        try:
            result = []
            
            # Get all tables from datasources
            datasources = self.metadata.get('datasources', [])
            if not isinstance(datasources, list):
                self._log_debug_info("No valid datasources found in metadata")
                return []
                
            # Track processed tables to avoid duplicates
            processed_tables = set()
            # Track canonical names per datasource to suppress suffixed duplicates
            seen_canonical: Set[str] = set()
            table_count = 0
            
            for ds_idx, ds in enumerate(datasources):
                if not isinstance(ds, dict):
                    continue
                    
                ds_name = self._get_safe_value(ds, 'name', f'Datasource_{ds_idx}')
                try:
                    ds_name = self._strip_tds_extension(ds_name)
                except Exception:
                    pass
                tables = ds.get('tables', [])
                
                if not isinstance(tables, list):
                    continue
                    
                for table_idx, table in enumerate(tables):
                    if not isinstance(table, dict):
                        continue
                        
                    # Get basic table info
                    table_name = self._get_safe_value(table, 'name', f'Table_{table_idx}')
                    table_id = self._get_safe_value(table, 'id', f'table_{ds_idx}_{table_idx}')
                    
                    # Get table properties first
                    table_type = self._get_safe_value(table, 'type', 'Unknown')
                    schema = self._get_safe_value(table, 'schema', 'N/A')
                    
                    # Create a comprehensive unique key for this table
                    # Include all relevant identifying information to ensure accurate deduplication
                    connection = table.get('connection', {})
                    # Normalize connection to dict fields
                    if not isinstance(connection, dict):
                        conn_dbname = ''
                        conn_server = ''
                        conn_class = ''
                        conn_dbtype = ''
                    else:
                        conn_dbname = str(connection.get('dbname', '')).lower().strip()
                        conn_server = str(connection.get('server', '')).lower().strip()
                        conn_class = str(connection.get('class', '')).lower().strip()
                        conn_dbtype = str(connection.get('dbname', '')).split('.')[-1].lower()
                    
                    # Get SQL content if available (for custom SQL tables) from multiple possible keys
                    def _find_sql_text(t: dict, ds_ctx: dict) -> str:
                        candidates = []
                        for key in ('sql', 'custom_sql', 'query', 'raw_sql'):
                            if key in t and t.get(key) not in (None, ''):
                                candidates.append(str(t.get(key)))
                        cfg = t.get('config') if isinstance(t.get('config'), dict) else {}
                        if cfg:
                            for key in ('sql', 'custom_sql', 'query'):
                                if key in cfg and cfg.get(key) not in (None, ''):
                                    candidates.append(str(cfg.get(key)))
                        # As a last resort, try datasource-level connection custom sql
                        conn = ds_ctx.get('connection') if isinstance(ds_ctx.get('connection'), dict) else {}
                        if conn and conn.get('custom_sql'):
                            candidates.append(str(conn.get('custom_sql')))
                        for c in candidates:
                            s = str(c).strip()
                            if s:
                                return s
                        return ''

                    sql_text = _find_sql_text(table, ds)
                    sql_content = sql_text.lower()
                    
                    # Create a unique fingerprint for this table
                    # Include all possible identifying information
                    table_fingerprint = {
                        'datasource': str(ds_name).lower().strip(),
                        'table_name': str(table_name).lower().strip(),
                        'schema': str(schema).lower().strip(),
                        'connection': {
                            'dbname': conn_dbname,
                            'server': conn_server,
                            'class': conn_class,
                            'dbtype': conn_dbtype,
                        },
                        'is_sql_derived': table.get('is_sql_derived', False),
                        'sql_hash': hash(sql_content) if sql_content else 0
                    }
                    
                    # Create a unique key from the fingerprint
                    table_key = (
                        f"{table_fingerprint['datasource']}|{table_fingerprint['table_name']}|"
                        f"{table_fingerprint['schema']}|{conn_dbname}|{conn_server}|{table_fingerprint['sql_hash']}"
                    )
                    
                    # Skip if we've already processed this table
                    if table_key in processed_tables:
                        logger.debug(
                            f"Skipping duplicate table: {table_fingerprint['table_name']} "
                            f"in datasource: {table_fingerprint['datasource']} "
                            f"(schema: {table_fingerprint['schema']}, "
                            f"db: {table_fingerprint['connection']['dbname']})"
                        )
                        continue
                    
                    # Add to processed tables and increment count
                    processed_tables.add(table_key)
                    table_count += 1
                    
                    # Get column information
                    columns = table.get('columns', [])
                    column_count = len(columns) if isinstance(columns, list) else 0
                    
                    # Get relationship information if available
                    relationships = []
                    rels = table.get('relationships', [])
                    if isinstance(rels, list):
                        for rel in rels:
                            if isinstance(rel, dict):
                                rel_type = rel.get('type', 'Unknown')
                                rel_table = rel.get('table', 'N/A')
                                rel_column = rel.get('column', 'N/A')
                                relationships.append(f"{rel_type}: {rel_table}.{rel_column}")
                    
                    # Get extract information if available
                    extract = table.get('extract', {})
                    has_extract = extract and isinstance(extract, dict) and extract.get('has_extract', False)
                    
                    # Get filter information if available
                    filters = table.get('filters', [])
                    filter_count = len(filters) if isinstance(filters, list) else 0
                    
                    # Try to derive an actual table name for Custom SQL derived tables
                    def _extract_table_from_sql(sql: str) -> str:
                        try:
                            import re
                            # Remove line breaks and collapse spaces for simpler regex
                            s = re.sub(r"\s+", " ", sql.strip())
                            # Common pattern: FROM <db>.<schema>.<table> or FROM [db].[schema].[table]
                            m = re.search(r"\bfrom\s+([^\s]+)", s, flags=re.IGNORECASE)
                            if not m:
                                return ''
                            token = m.group(1)
                            # Strip trailing commas/aliases
                            token = token.split(',')[0]
                            token = token.split(')')[0]
                            # Remove alias if present: table alias
                            token = token.split(' ')[0]
                            # Clean brackets/quotes
                            token = token.replace('[', '').replace(']', '').replace('`', '').replace('"', '')
                            return token
                        except Exception:
                            return ''

                    ttype_l = str(table_type).strip().lower()
                    is_sql_flag = bool(table.get('is_sql_derived') or table.get('isCustomSql') or table.get('custom_sql'))
                    name_l = str(table_name).strip().lower() if isinstance(table_name, str) else ''
                    looks_like_custom_sql = name_l in ('custom sql query', 'custom sql', 'customsql')
                    if (
                        looks_like_custom_sql or
                        is_sql_flag or
                        (ttype_l in ('text', 'custom sql', 'custom-sql', 'sql') and (sql_text or True))
                    ):
                        # Try SQL-based extraction first
                        derived = _extract_table_from_sql(sql_text) if sql_text else ''
                        if derived:
                            table_name = derived
                        else:
                            # Fallback: infer from this table's columns by majority vote
                            try:
                                cand_counts = {}
                                def _add_candidate(val: str):
                                    v = str(val).strip()
                                    if not v:
                                        return
                                    cand_counts[v] = cand_counts.get(v, 0) + 1
                                if isinstance(columns, list) and columns:
                                    for c in columns:
                                        if not isinstance(c, dict):
                                            continue
                                        # direct fields
                                        for key in ('table','Table','source_table','sourceTable','table_name'):
                                            if key in c and c.get(key):
                                                _add_candidate(c.get(key))
                                        # parse from column name like schema.table.column
                                        name_val = c.get('name') or c.get('caption') or ''
                                        if isinstance(name_val, str) and '.' in name_val:
                                            parts = [p for p in name_val.split('.') if p]
                                            if len(parts) >= 2:
                                                _add_candidate('.'.join(parts[:2]))
                                # If no table-level columns found, look at datasource-level columns
                                if not cand_counts:
                                    ds_cols = ds.get('columns', []) if isinstance(ds.get('columns'), list) else []
                                    for c in ds_cols:
                                        if not isinstance(c, dict):
                                            continue
                                        for key in ('table','Table','source_table','sourceTable','table_name'):
                                            if key in c and c.get(key):
                                                _add_candidate(c.get(key))
                                        name_val = c.get('name') or c.get('caption') or ''
                                        if isinstance(name_val, str) and '.' in name_val:
                                            parts = [p for p in name_val.split('.') if p]
                                            if len(parts) >= 2:
                                                _add_candidate('.'.join(parts[:2]))
                                if cand_counts:
                                    # choose the most frequent
                                    table_name = max(cand_counts.items(), key=lambda x: x[1])[0]
                            except Exception:
                                pass

                    # Create the table data dictionary
                    # Normalize placeholder table names just before writing
                    try:
                        tn_norm = str(table_name).strip().lower()
                        if tn_norm in ('unnamed table', 'unnamed_table'):
                            table_name = ''
                    except Exception:
                        pass

                    # Canonicalize the table name to a human-friendly base form
                    def _canonicalize_name(val: str) -> str:
                        try:
                            s0 = str(val).strip()
                            # remove trailing (1), (2), (copy), (copy 2)
                            s1 = re.sub(r"[\s_\-]*\((?:copy|copy\s*\d+|\d+)\)$", "", s0, flags=re.IGNORECASE)
                            # remove trailing separators + pure hex or numeric tokens of length >=4
                            s2 = re.sub(r"[\s_\-]+[0-9a-f]{4,}$", "", s1, flags=re.IGNORECASE)
                            s2 = re.sub(r"[\s_\-]+[0-9]{4,}$", "", s2)
                            return s2.strip()
                        except Exception:
                            return str(val)

                    try:
                        if isinstance(table_name, str):
                            canon = _canonicalize_name(table_name)
                            # Deduplicate by (datasource, canonical) to keep only original logical names
                            canon_key = f"{str(ds_name).lower().strip()}|{canon.lower()}"
                            if canon_key in seen_canonical:
                                # We've already emitted this logical table name for this datasource
                                continue
                            # Prefer outputting the canonical form
                            table_name = canon
                            seen_canonical.add(canon_key)
                    except Exception:
                        pass

                    # Derive datasource caption for display
                    try:
                        ds_caption = self._derive_datasource_caption(ds, ds_name)
                    except Exception:
                        ds_caption = ds_name
                    try:
                        ds_caption = self._strip_tds_extension(ds_caption)
                    except Exception:
                        pass

                    table_data = {
                        'Workbook Name': self.base_name_only,
                        'File Type': self.file_type,
                        'Datasource': ds_name,
                        'Data Source Caption': ds_caption,
                        'Table ID': table_id,
                        'Table Name': table_name,
                        'Schema': schema,
                        'Type': table_type,
                        'Column Count': column_count,
                        'Has Extract': 'Yes' if has_extract else 'No',
                        'Filter Count': filter_count,
                        'Relationships': ', '.join(relationships) if relationships else 'N/A',
                        'Created': self._get_safe_value(table, 'created', 'N/A'),
                        'Last Modified': self._get_safe_value(table, 'modified', 'N/A')
                    }
                    # If SQL was detected, include it so combiner can derive names too
                    if sql_text:
                        table_data['SQL'] = sql_text
                    
                    # Add extract details if available
                    if has_extract and isinstance(extract, dict):
                        table_data.update({
                            'Extract Type': extract.get('type', 'N/A'),
                            'Extract Size (KB)': round(extract.get('size', 0) / 1024, 2) if extract.get('size') else 'N/A',
                            'Extract Row Count': extract.get('row_count', 'N/A')
                        })
                    
                    result.append(table_data)
                    
                    # Log progress for large numbers of tables
                    if (table_count % 50) == 0:
                        self._log_debug_info(f"Processed {table_count} tables so far...")
            
            self._log_debug_info(f"Completed processing {table_count} unique tables")
            return result
            
        except Exception as e:
            logger.error(f"Error preparing tables data: {str(e)}", exc_info=True)
            # Return a minimal table row with error information
            return [{
                'Workbook Name': self.base_name_only,
                'File Type': self.file_type,
                'Error': f"Error preparing tables data: {str(e)}"
            }]
