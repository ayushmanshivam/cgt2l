"""
Excel Populator Module (thin wrapper)

This module now delegates Excel creation to the unified MetadataExcelGenerator
via save_metadata_to_excel to ensure one global schema across the project.
"""

import logging
from typing import Dict, List, Any

from Modules.metadata_excel_generator import save_metadata_to_excel

logger = logging.getLogger(__name__)

class ExcelPopulator:
    """
    Backward-compatible facade that now delegates to save_metadata_to_excel.
    """

    def populate_workbook(self, metadata: Dict[str, List[Dict]], output_path: str = None) -> str:
        return save_metadata_to_excel(metadata, output_path=output_path, object_type='Workbook')
    
    def populate_published_datasource(self, metadata: Dict[str, Any], output_path: str = None) -> str:
        """
        Populate an Excel file with published datasource metadata.
        
        Args:
            metadata: Dictionary containing the datasource metadata
            output_path: Full path to save the Excel file
            
        Returns:
            str: Path to the generated Excel file
        """
        # Convert the metadata to the standard format (aligned with global schema)
        formatted_metadata = self._format_published_datasource_metadata(metadata)
        return save_metadata_to_excel(formatted_metadata, output_path=output_path, object_type='Data Source')
    
    def _format_published_datasource_metadata(self, metadata: Dict[str, Any]) -> Dict[str, List[Dict]]:
        """
        Format published datasource metadata into the standard format.
        
        Args:
            metadata: Raw metadata from the published datasource
            
        Returns:
            Dict[str, List[Dict]]: Formatted metadata for Excel export with sheet names as keys
        """
        try:
            # Extract datasource info
            datasource_info = metadata.get('datasource_info', {})
            connections = metadata.get('connections', [])
            tables = metadata.get('tables', [])
            fields = metadata.get('fields', [])
            
            # If we don't have fields, try 'columns' instead (some versions might use different keys)
            if not fields and 'columns' in metadata:
                fields = metadata['columns']
            
            # Prepare the formatted metadata with all sheets
            formatted_metadata = {
                'Summary': [{
                    'Source File': datasource_info.get('name', 'N/A'),
                    'File Type': 'Published Datasource',
                    'Data sources': '1',
                    'Tables': str(len(tables)),
                    'Custom SQL': '0',
                    'Initial SQL': '0',
                    'Dashboards': '0',
                    'Sheets': '0',
                    'Total Columns': str(len(fields)),
                    'Parameters': '0',
                    'Filters': '0',
                    'Calculations': str(len([f for f in fields if f.get('calculation')])),
                    'LOD Calculations': '0',
                    'Groups': '0',
                    'Sets': '0'
                }],
                'Data Source': [],
                'Tables': [],
                'Columns': [],
                'Relationships': [],
                'Worksheets': [],
                'Sheet Level Filters': [],
                'Source Level Filters': []
            }
            
            # Add Data Source rows
            for conn in connections:
                formatted_metadata['Data Source'].append({
                    'Source File': datasource_info.get('name', 'N/A'),
                    'File Type': 'Published Datasource',
                    'Data Source Caption': datasource_info.get('name', 'N/A'),
                    'Connection Type': conn.get('connection_type', 'N/A'),
                    'dbname': conn.get('dbname', 'N/A'),
                    'schema': conn.get('schema', 'N/A'),
                    'service': conn.get('service', 'N/A'),
                    'username': conn.get('username', 'N/A'),
                    'warehouse': conn.get('warehouse', 'N/A'),
                    'server': conn.get('server', 'N/A'),
                    'port': conn.get('port', 'N/A')
                })
            
            # Add Tables rows
            for table in tables:
                formatted_metadata['Tables'].append({
                    'Source File': datasource_info.get('name', 'N/A'),
                    'File Type': 'Published Datasource',
                    'Data Source Name': datasource_info.get('name', 'N/A'),
                    'Table Name': table.get('name', 'N/A'),
                    'Table Type': table.get('table_type', 'N/A')
                })
            
            # Add Relationships rows if available
            relationships = metadata.get('relationships', [])
            if relationships and isinstance(relationships, list):
                for rel in relationships:
                    if not isinstance(rel, dict):
                        continue
                        
                    # Create relationship row with all required fields
                    rel_row = {
                        'Source File': datasource_info.get('name', 'N/A'),
                        'Workbook Name': datasource_info.get('name', 'N/A'),
                        'File Type': 'Published Datasource',
                        'Relationships ID': rel.get('id', ''),
                        'Relationship Name': rel.get('name', ''),
                        'Source Table': rel.get('from_table', ''),
                        'Target Table': rel.get('to_table', ''),
                        'Join Type': rel.get('join_type', '').title() if rel.get('join_type') else '',
                        'Cardinality': rel.get('cardinality', '').title() if rel.get('cardinality') else '',
                        'Relationship Type': 'Referential'
                    }
                    formatted_metadata['Relationships'].append(rel_row)
            
            # If no relationships were added, add a placeholder
            if not formatted_metadata['Relationships']:
                # Keep sheet present even if empty; generator will add headers
                pass
            
            # Pre-compute known tables for echo detection
            try:
                known_tables_norm = set()
                for t in tables if isinstance(tables, list) else []:
                    try:
                        tn = str(t.get('name', t.get('table', t.get('caption', '')))).strip().lower()
                        tn_norm = ''.join(ch for ch in tn if ch.isalnum())
                        if tn_norm:
                            known_tables_norm.add(tn_norm)
                    except Exception:
                        continue
            except Exception:
                known_tables_norm = set()

            # Add Columns rows
            # Allowed field types and special field names
            allowed_types = {
                'string','text','varchar','char','nchar','nvarchar','clob',
                'integer','int','bigint','smallint','tinyint','number','numeric','decimal','float','double','real',
                'date','datetime','timestamp','time',
                'boolean','bool',
                'geography','geospatial','geometry','spatial'
            }
            core_fields_allow = {'measure names','measure values','number of records'}

            for field in fields:
                # Skip columns coming from Unnamed_Table (and close variants)
                try:
                    tbl_raw = field.get('table', '')
                    tbl = str(tbl_raw).strip().lower()
                    tbl_norm = ''.join(ch for ch in tbl if ch.isalnum())
                    if tbl_norm.startswith('unnamedtable') or tbl_norm == '':
                        continue
                except Exception:
                    # If any issue determining table name, fall back to including the row
                    pass
                # Skip if Field Name duplicates From Table (likely a table echo row)
                try:
                    fn_raw = field.get('name', '')
                    fn = str(fn_raw).strip().lower()
                    fn_norm = ''.join(ch for ch in fn if ch.isalnum())
                    if fn_norm and fn_norm == tbl_norm:
                        continue
                    # If From Table is blank/unknown and Field Name matches any known table, skip
                    if (not tbl_norm) and fn_norm and (fn_norm in known_tables_norm):
                        continue
                except Exception:
                    pass

                # Filter to keep only columns/calculations/important core fields
                try:
                    calc = str(field.get('calculation', '') or '').strip()
                    ftype_raw = field.get('data_type', field.get('type', ''))
                    ftype = str(ftype_raw).strip().lower()
                    if not (calc or (ftype in allowed_types) or (fn in core_fields_allow)):
                        continue
                except Exception:
                    pass

                formatted_metadata['Columns'].append({
                    'Source File': datasource_info.get('name', 'N/A'),
                    'File Type': 'Published Datasource',
                    'Data Source Name': datasource_info.get('name', 'N/A'),
                    'From Table': field.get('table', 'N/A'),
                    'Field Name': field.get('name', 'N/A'),
                    'Field Type': field.get('data_type', field.get('type', 'N/A')),
                    'Measure/Attribute': 'Measure' if field.get('is_measure', False) else 'Attribute',
                    'formula': field.get('calculation', '')
                })

            # Deduplicate Columns: (Data Source Name, normalized From Table, Field Name)
            try:
                def _norm_table(v: Any) -> str:
                    try:
                        s = str(v).strip().lower()
                        norm = ''.join(ch for ch in s if ch.isalnum())
                        if not norm or norm.startswith('unnamedtable') or s in ('n/a','na','none','null'):
                            return ''
                        return s
                    except Exception:
                        return ''
                seen = set()
                deduped = []
                for row in formatted_metadata['Columns']:
                    if not isinstance(row, dict):
                        continue
                    ds = str(row.get('Data Source Name', '')).strip().lower()
                    ft = _norm_table(row.get('From Table', '')) or '__unknown__'
                    fn = str(row.get('Field Name', '')).strip().lower()
                    if not fn:
                        continue
                    key = (ds, ft, fn)
                    if key in seen:
                        continue
                    seen.add(key)
                    deduped.append(row)
                formatted_metadata['Columns'] = deduped
            except Exception:
                pass
            
            return formatted_metadata
            
        except Exception as e:
            logger.error(f"Error formatting published datasource metadata: {str(e)}", exc_info=True)
            # Return a minimal error response
            return {
                'Error': [{
                    'Error': f'Failed to format metadata: {str(e)}',
                    'Details': 'See logs for more information'
                }]
            }

def populate_excel(metadata: Dict[str, Any], output_path: str = None, object_type: str = None) -> str:
    """
    Unified convenience function that delegates to save_metadata_to_excel.
    """
    return save_metadata_to_excel(metadata, output_path=output_path, object_type=object_type)
