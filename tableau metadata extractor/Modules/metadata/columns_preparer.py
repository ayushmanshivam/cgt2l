"""
Columns Preparer Module

Contains the preparer for the Columns sheet in the Excel export.
"""

from typing import Dict, List, Any, Optional, Set, Tuple
from .base_preparer import BasePreparer
import logging
import re

logger = logging.getLogger(__name__)

class ColumnsPreparer(BasePreparer):
    """
    Preparer for the Columns sheet.
    Handles the preparation of column information for the Excel export.
    """
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare column information for the Excel export.
        
        Returns:
            List of dictionaries containing column information
        """
        self._log_debug_info("Starting columns data preparation")
        
        try:
            result = []
            # Normalizers
            def _clean_name(val: Any) -> str:
                try:
                    s = str(val).strip()
                    if s.startswith('[') and s.endswith(']'):
                        s = s[1:-1].strip()
                    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
                        s = s[1:-1].strip()
                    return s
                except Exception:
                    return ''

            def _is_bad(s: Any) -> bool:
                try:
                    v = str(s).strip().lower()
                    return v in ('', 'n/a', 'na', 'none', 'null', 'unknown', 'unnamed table')
                except Exception:
                    return True
            # Allowed field types and special field names
            allowed_types = {
                'string','text','varchar','char','nchar','nvarchar','clob',
                'integer','int','bigint','smallint','tinyint','number','numeric','decimal','float','double','real',
                'date','datetime','timestamp','time',
                'boolean','bool',
                'geography','geospatial','geometry','spatial'
            }
            core_fields_allow = {'measure names','measure values','number of records'}
            
            # Get all tables and datasource-level columns
            datasources = self.metadata.get('datasources', [])
            if not isinstance(datasources, list):
                self._log_debug_info("No valid datasources found in metadata")
                return []
                
            # Track processed columns to avoid duplicates
            processed_columns = set()
            column_count = 0
            
            for ds_idx, ds in enumerate(datasources):
                if not isinstance(ds, dict):
                    continue
                    
                ds_name = self._get_safe_value(ds, 'name', f'Datasource_{ds_idx}')
                try:
                    ds_name = self._strip_tds_extension(ds_name)
                except Exception:
                    pass
                # Derive caption once per datasource
                try:
                    ds_caption = self._derive_datasource_caption(ds, ds_name)
                except Exception:
                    ds_caption = ds_name
                try:
                    ds_caption = self._strip_tds_extension(ds_caption)
                except Exception:
                    pass
                tables = ds.get('tables', [])
                ds_level_columns = ds.get('columns', []) if isinstance(ds.get('columns'), list) else []
                
                if not isinstance(tables, list):
                    continue
                    
                # Build a quick lookup of known table names for attribution
                known_table_names = set()
                for t in tables:
                    if isinstance(t, dict):
                        n = t.get('name') or t.get('table') or t.get('caption')
                        if n:
                            known_table_names.add(str(n))
                
                for table_idx, table in enumerate(tables):
                    if not isinstance(table, dict):
                        continue
                        
                    table_name = self._get_safe_value(table, 'name', f'Table_{table_idx}')
                    # Normalize placeholder table names
                    try:
                        if str(table_name).strip().lower() == 'unnamed table':
                            table_name = ''
                    except Exception:
                        pass
                    # Clean trailing hex/numeric noise from table name (e.g., "_6ABE63", "-12345", "(copy 2)")
                    try:
                        if isinstance(table_name, str):
                            s0 = table_name.strip()
                            s1 = re.sub(r"[\s_\-]*\((?:copy|copy\s*\d+|\d+)\)$", "", s0, flags=re.IGNORECASE)
                            s2 = re.sub(r"[\s_\-]+[0-9a-f]{4,}$", "", s1, flags=re.IGNORECASE)
                            s2 = re.sub(r"[\s_\-]+[0-9]{4,}$", "", s2)
                            cleaned = s2.strip()
                            if cleaned:
                                table_name = cleaned
                    except Exception:
                        pass

                    columns = table.get('columns', [])
                    
                    if not isinstance(columns, list):
                        continue
                        
                    for col_idx, column in enumerate(columns):
                        if not isinstance(column, dict):
                            continue
                             
                        # Get basic column info
                        # Prefer caption/display name if available
                        col_name = self._get_safe_value(column, 'caption', '') or self._get_safe_value(column, 'name', f'Column_{col_idx}')
                        # Clean trailing hex/numeric noise from column names only if separated by space/_/-
                        try:
                            if isinstance(col_name, str):
                                s0c = col_name.strip()
                                s1c = re.sub(r"[\s_\-]*\((?:copy|copy\s*\d+|\d+)\)$", "", s0c, flags=re.IGNORECASE)
                                s2c = re.sub(r"[\s_\-]+[0-9a-f]{4,}$", "", s1c, flags=re.IGNORECASE)
                                s2c = re.sub(r"[\s_\-]+[0-9]{4,}$", "", s2c)
                                cleanedc = s2c.strip()
                                if cleanedc:
                                    col_name = cleanedc
                        except Exception:
                            pass
                        col_id = self._get_safe_value(column, 'id', f'col_{ds_idx}_{table_idx}_{col_idx}')

                        # Final clean for display names (strip brackets/quotes)
                        table_name_clean = _clean_name(table_name)
                        col_name_clean = _clean_name(col_name)
                        if _is_bad(col_name_clean):
                            continue
                        # avoid rows where field equals table after cleaning
                        try:
                            if table_name_clean and col_name_clean and table_name_clean.lower() == col_name_clean.lower():
                                continue
                        except Exception:
                            pass
                        
                        # Skip pseudo table entries that are not real fields
                        if str(column.get('data_type', '')).lower() == 'table':
                            continue
                        
                        # Create a unique key for this column
                        column_key = (
                            str(ds_name).lower().strip(),
                            str(table_name_clean).lower().strip(),
                            str(col_name_clean).lower().strip(),
                            str(col_id).lower().strip()
                        )
                        
                        # Skip if we've already processed this column
                        if column_key in processed_columns:
                            continue
                            
                        processed_columns.add(column_key)
                        column_count += 1
                        
                        # Get column properties
                        data_type = self._get_safe_value(column, 'data_type', 'Unknown')
                        role = self._get_safe_value(column, 'role', 'N/A')
                        aggregation = self._get_safe_value(column, 'aggregation', 'N/A')
                        description = self._get_safe_value(column, 'description', '')
                        
                        # Get calculation, even if the is_calculated flag is missing
                        calculation = self._get_safe_value(column, 'calculation', '')
                        if not calculation and column.get('is_calculated', False):
                            # Fallback: if empty but flagged calculated, try to resolve from global calculations list
                            try:
                                calcs = self.metadata.get('calculations', [])
                                if isinstance(calcs, list):
                                    # match by name or caption
                                    for c in calcs:
                                        if not isinstance(c, dict):
                                            continue
                                        if str(c.get('name', '')).strip() == str(col_name).strip() or \
                                           str(c.get('caption', '')).strip() == str(col_name).strip():
                                            calculation = c.get('formula', '') or c.get('calculation', '') or ''
                                            if calculation:
                                                break
                            except Exception:
                                pass
                        
                        # Get default format if available
                        default_format = column.get('default_format', {})
                        if not isinstance(default_format, dict):
                            default_format = {}
                        
                        # Get related fields (for hierarchical data)
                        related_fields = column.get('related_fields', [])
                        related_field_names = []
                        if isinstance(related_fields, list):
                            for field in related_fields:
                                if isinstance(field, dict):
                                    related_field_names.append(field.get('name', 'Unknown'))
                        
                        # Get usage information if available
                        usage = column.get('usage', {})
                        if not isinstance(usage, dict):
                            usage = {}
                        
                        # Get filter information if available
                        filters = column.get('filters', [])
                        filter_count = len(filters) if isinstance(filters, list) else 0
                        
                        # Get data quality information if available
                        data_quality = column.get('data_quality', {})
                        if not isinstance(data_quality, dict):
                            data_quality = {}
                        
                        # For calculated fields, try to get the calculation name
                        calculation_name = ''
                        if calculation and isinstance(calculation, str):
                            # Look for calculation in the global calculations list
                            try:
                                calcs = self.metadata.get('calculations', [])
                                if isinstance(calcs, list):
                                    for calc in calcs:
                                        if not isinstance(calc, dict):
                                            continue
                                        # Match by formula
                                        calc_formula = str(calc.get('formula', '')).strip()
                                        if calc_formula and calc_formula == calculation.strip():
                                            # Prefer caption, then name, then fall back to original
                                            calc_name = calc.get('caption') or calc.get('name')
                                            if calc_name:
                                                calculation_name = str(calc_name).strip()
                                                break
                            except Exception:
                                pass
                        
                        # Create the column data dictionary
                        column_data = {
                            'Workbook Name': self.base_name_only,
                            'File Type': self.file_type,
                            'Datasource': ds_name,
                            'Data Source Caption': ds_caption,
                            'Table': table_name_clean or 'N/A',
                            'From Table': table_name_clean or 'N/A',
                            'Column ID': col_id,
                            'Column Name': calculation_name or col_name_clean,  # Use calculation name if available
                            'Data Type': data_type,
                            'Role': role,
                            'Aggregation': aggregation,
                            'Default Format': default_format.get('format', 'N/A'),
                            'Is Hidden': self._get_safe_value(column, 'is_hidden', False),
                            'Is Calculated': bool(self._get_safe_value(column, 'is_calculated', False) or calculation),
                            'Calculation': calculation,
                            'Formula': calculation,
                            'Description': description,
                            'Filter Count': filter_count,
                            'Related Fields': ', '.join(related_field_names) if related_field_names else 'N/A',
                            'Used In Worksheets': usage.get('worksheet_count', 0),
                            'Used In Dashboards': usage.get('dashboard_count', 0),
                            'Used In Calculations': usage.get('calculation_count', 0),
                            'Null Count': data_quality.get('null_count', 'N/A'),
                            'Unique Values': data_quality.get('unique_count', 'N/A'),
                            'Created': self._get_safe_value(column, 'created', 'N/A'),
                            'Last Modified': self._get_safe_value(column, 'modified', 'N/A')
                        }
                        
                        # For 'Unknown' table rows, only keep those with formulas
                        from_table = column_data.get('From Table', '').strip().lower()
                        if from_table == 'unknown':
                            has_formula = bool(column_data.get('Formula', '').strip())
                            if not has_formula:
                                continue  # Skip 'Unknown' rows without formulas
                        
                        # Add data quality metrics if available
                        if 'distinct_count' in data_quality:
                            column_data['Distinct Values'] = data_quality['distinct_count']
                        if 'min_value' in data_quality:
                            column_data['Min Value'] = data_quality['min_value']
                        if 'max_value' in data_quality:
                            column_data['Max Value'] = data_quality['max_value']
                        if 'avg_value' in data_quality:
                            column_data['Average Value'] = data_quality['avg_value']
                        
                        # Filter to keep only columns/calculations/important core fields
                        try:
                            if not (calculation or (str(data_type).strip().lower() in allowed_types) or (str(col_name).strip().lower() in core_fields_allow)):
                                pass  # skip append
                            else:
                                result.append(column_data)
                        except Exception:
                            result.append(column_data)
                        
                        # Log progress for large numbers of columns
                        if (column_count % 100) == 0:
                            self._log_debug_info(f"Processed {column_count} columns so far...")
            
            # Pass 2: include datasource-level columns that weren't under any table
            for ds_idx, ds in enumerate(datasources):
                if not isinstance(ds, dict):
                    continue
                ds_name = self._get_safe_value(ds, 'name', f'Datasource_{ds_idx}')
                try:
                    ds_name = self._strip_tds_extension(ds_name)
                except Exception:
                    pass
                try:
                    ds_caption = self._derive_datasource_caption(ds, ds_name)
                except Exception:
                    ds_caption = ds_name
                try:
                    ds_caption = self._strip_tds_extension(ds_caption)
                except Exception:
                    pass
                ds_columns = ds.get('columns', []) if isinstance(ds.get('columns'), list) else []
                for col_idx, column in enumerate(ds_columns):
                    if not isinstance(column, dict):
                        continue
                    # Skip pseudo table items
                    if str(column.get('data_type', '')).lower() == 'table':
                        continue
                    col_name = self._get_safe_value(column, 'caption', '') or self._get_safe_value(column, 'name', f'Column_{col_idx}')
                    col_id = self._get_safe_value(column, 'id', f'col_ds_{ds_idx}_{col_idx}')
                    table_name = self._get_safe_value(column, 'table', '') or 'N/A'
                    # Clean trailing hex/numeric noise for table name at datasource-level columns as well
                    try:
                        if isinstance(table_name, str):
                            s0 = table_name.strip()
                            s1 = re.sub(r"[\s_\-]*\((?:copy|copy\s*\d+|\d+)\)$", "", s0, flags=re.IGNORECASE)
                            s2 = re.sub(r"[\s_\-]+[0-9a-f]{4,}$", "", s1, flags=re.IGNORECASE)
                            s2 = re.sub(r"[\s_\-]+[0-9]{4,}$", "", s2)
                            cleaned = s2.strip()
                            if cleaned:
                                table_name = cleaned
                    except Exception:
                        pass
                    # Normalize placeholder table names
                    try:
                        if str(table_name).strip().lower() == 'unnamed table':
                            table_name = ''
                    except Exception:
                        pass
                    # If column references a known table, keep that; else leave as N/A
                    # Final clean
                    table_name_clean = _clean_name(table_name)
                    col_name_clean = _clean_name(col_name)
                    if _is_bad(col_name_clean):
                        continue
                    try:
                        if table_name_clean and col_name_clean and table_name_clean.lower() == col_name_clean.lower():
                            continue
                    except Exception:
                        pass
                    # Build key and skip duplicates
                    column_key = (
                        str(ds_name).lower().strip(),
                        str(table_name_clean).lower().strip(),
                        str(col_name_clean).lower().strip(),
                        str(col_id).lower().strip()
                    )
                    if column_key in processed_columns:
                        continue
                    processed_columns.add(column_key)
                    column_count += 1
                    data_type = self._get_safe_value(column, 'data_type', 'Unknown')
                    role = self._get_safe_value(column, 'role', 'N/A')
                    aggregation = self._get_safe_value(column, 'aggregation', 'N/A')
                    description = self._get_safe_value(column, 'description', '')
                    calculation = self._get_safe_value(column, 'calculation', '')
                    if not calculation and column.get('is_calculated', False):
                        try:
                            calcs = self.metadata.get('calculations', [])
                            if isinstance(calcs, list):
                                for c in calcs:
                                    if not isinstance(c, dict):
                                        continue
                                    if str(c.get('name', '')).strip() == str(col_name).strip() or \
                                       str(c.get('caption', '')).strip() == str(col_name).strip():
                                        calculation = c.get('formula', '') or c.get('calculation', '') or ''
                                        if calculation:
                                            break
                        except Exception:
                            pass
                    default_format = column.get('default_format', {})
                    if not isinstance(default_format, dict):
                        default_format = {}
                    related_fields = column.get('related_fields', [])
                    related_field_names = []
                    if isinstance(related_fields, list):
                        for field in related_fields:
                            if isinstance(field, dict):
                                related_field_names.append(field.get('name', 'Unknown'))
                    usage = column.get('usage', {})
                    if not isinstance(usage, dict):
                        usage = {}
                    filters = column.get('filters', [])
                    filter_count = len(filters) if isinstance(filters, list) else 0
                    data_quality = column.get('data_quality', {})
                    if not isinstance(data_quality, dict):
                        data_quality = {}
                    column_data = {
                        'Workbook Name': self.base_name_only,
                        'File Type': self.file_type,
                        'Datasource': ds_name,
                        'Data Source Caption': ds_caption,
                        'Table': table_name_clean or 'N/A',
                        'From Table': table_name_clean or 'N/A',
                        'Column ID': col_id,
                        'Column Name': col_name_clean,
                        'Data Type': data_type,
                        'Role': role,
                        'Aggregation': aggregation,
                        'Default Format': default_format.get('format', 'N/A'),
                        'Is Hidden': self._get_safe_value(column, 'is_hidden', False),
                        'Is Calculated': bool(self._get_safe_value(column, 'is_calculated', False) or calculation),
                        'Calculation': calculation,
                        'Formula': calculation,
                        'Description': description,
                        'Filter Count': filter_count,
                        'Related Fields': ', '.join(related_field_names) if related_field_names else 'N/A',
                        'Used In Worksheets': usage.get('worksheet_count', 0),
                        'Used In Dashboards': usage.get('dashboard_count', 0),
                        'Used In Calculations': usage.get('calculation_count', 0),
                        'Null Count': data_quality.get('null_count', 'N/A'),
                        'Unique Values': data_quality.get('unique_count', 'N/A'),
                        'Created': self._get_safe_value(column, 'created', 'N/A'),
                        'Last Modified': self._get_safe_value(column, 'modified', 'N/A')
                    }
                    if 'distinct_count' in data_quality:
                        column_data['Distinct Values'] = data_quality['distinct_count']
                    if 'min_value' in data_quality:
                        column_data['Min Value'] = data_quality['min_value']
                    if 'max_value' in data_quality:
                        column_data['Max Value'] = data_quality['max_value']
                    if 'avg_value' in data_quality:
                        column_data['Average Value'] = data_quality['avg_value']
                        
                    # For 'Unknown' table rows, only keep those with formulas
                    from_table = column_data.get('From Table', '').strip().lower()
                    if from_table == 'unknown':
                        has_formula = bool(column_data.get('Formula', '').strip())
                        if not has_formula:
                            continue  # Skip 'Unknown' rows without formulas
                        
                    result.append(column_data)

            # Post-process: filter and deduplicate Columns rows
            try:
                def _norm_table(val: Any) -> str:
                    try:
                        s = str(val).strip().lower()
                        norm = ''.join(ch for ch in s if ch.isalnum())
                        if not norm or norm.startswith('unnamedtable') or s in ('n/a','na','none','null'):
                            return ''
                        
                        # Remove random suffixes like '_afjo284' (alphanumeric after last underscore)
                        if '_' in s:
                            # Split by underscore and check if last part is alphanumeric and at least 3 characters
                            parts = s.split('_')
                            if len(parts) > 1 and len(parts[-1]) >= 3 and parts[-1].isalnum():
                                # Try to find a match without the suffix
                                base_name = '_'.join(parts[:-1])
                                if base_name:  # Only return if we have a valid base name
                                    return base_name
                        return s
                    except Exception:
                        return ''

                # First pass: identify all table names and their base names
                table_name_map = {}
                for row in result:
                    if not isinstance(row, dict):
                        continue
                    table_name = str(row.get('From Table', row.get('Table', ''))).strip().lower()
                    if not table_name or table_name == 'n/a':
                        continue
                    
                    # Get base name by removing any suffix
                    base_name = table_name
                    if '_' in table_name:
                        parts = table_name.split('_')
                        if len(parts) > 1 and len(parts[-1]) >= 3 and parts[-1].isalnum():
                            base_name = '_'.join(parts[:-1])
                    
                    # Map the table name to its base name
                    if base_name != table_name:
                        # If we have a suffixed version, record both
                        if base_name not in table_name_map:
                            table_name_map[base_name] = set()
                        table_name_map[base_name].add(table_name)
                    elif table_name not in table_name_map:
                        table_name_map[table_name] = set()
                
                # Second pass: for each base name, find the shortest table name (prefer original over suffixed)
                preferred_names = {}
                for base_name, variants in table_name_map.items():
                    if not variants:  # Only the base name exists
                        preferred_names[base_name] = base_name
                    else:
                        # Find the shortest name (original is likely shorter than suffixed)
                        all_variants = {base_name, *variants}
                        preferred_names[base_name] = min(all_variants, key=len)
                
                # Third pass: record which (ds, col_name) have any known table rows
                seen: Set[Tuple[str, str, str]] = set()
                deduped: List[Dict[str, Any]] = []
                has_known_table: Set[Tuple[str, str]] = set()
                
                for row in result:
                    if not isinstance(row, dict):
                        continue
                    ds0 = str(row.get('Datasource', row.get('Data Source Caption', row.get('Data Source Name', '')))).strip().lower()
                    col0 = str(row.get('Column Name', row.get('Field Name', ''))).strip().lower()
                    ft0 = _norm_table(row.get('From Table', row.get('Table', '')))
                    if col0 and ft0:
                        has_known_table.add((ds0, col0))

                # Fourth pass: process rows and deduplicate
                for row in result:
                    if not isinstance(row, dict):
                        continue
                        
                    ds = str(row.get('Datasource', row.get('Data Source Caption', row.get('Data Source Name', '')))).strip().lower()
                    col_name = str(row.get('Column Name', row.get('Field Name', ''))).strip().lower()
                    ft_raw = str(row.get('From Table', row.get('Table', ''))).strip()
                    ft_norm = _norm_table(ft_raw)
                    
                    # Get the preferred table name (original without suffix if available)
                    if ft_norm in preferred_names:
                        preferred_name = preferred_names[ft_norm]
                        # If this row's table name is not the preferred one, skip it
                        if ft_raw.lower() != preferred_name and ft_norm != preferred_name:
                            continue
                    
                    # Drop rows where Field/Column Name equals the From Table (table echo rows)
                    try:
                        col_norm = ''.join(ch for ch in col_name if ch.isalnum())
                        if col_norm and (col_norm == ft_norm or col_norm.startswith('unnamedtable')):
                            continue
                    except Exception:
                        pass

                    # Prefer keeping known-table rows; if unknown and a known one exists for same (ds, col), skip
                    if ft_norm == '' and (ds, col_name) in has_known_table:
                        continue
                        
                    # Update the table name to use the preferred name
                    if ft_norm in preferred_names and ft_raw.lower() != preferred_names[ft_norm]:
                        if 'From Table' in row:
                            row['From Table'] = preferred_names[ft_norm]
                        if 'Table' in row:
                            row['Table'] = preferred_names[ft_norm]
                        ft_norm = preferred_names[ft_norm]
                    
                    key = (ds, (ft_norm or '__unknown__'), col_name)

                    if not col_name:
                        # If we don't have a field/column name, skip
                        continue
                    if key in seen:
                        continue
                        
                    seen.add(key)
                    deduped.append(row)
                result = deduped
            except Exception:
                # Best-effort; if anything fails, return unmodified result
                pass

            self._log_debug_info(f"Completed processing {column_count} unique columns (post-dedup: {len(result)})")
            return result
            
        except Exception as e:
            logger.error(f"Error preparing columns data: {str(e)}", exc_info=True)
            # Return a minimal column row with error information
            return [{
                'Workbook Name': self.base_name_only,
                'File Type': self.file_type,
                'Error': f"Error preparing columns data: {str(e)}"
            }]
