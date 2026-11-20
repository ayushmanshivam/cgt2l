"""
Sheet Filters Preparer Module

Contains the preparer for the Sheet Level Filters sheet in the Excel export.
"""

from typing import Dict, List, Any, Optional, Set, Tuple
from .base_preparer import BasePreparer
import logging

logger = logging.getLogger(__name__)

class SheetFiltersPreparer(BasePreparer):
    """
    Preparer for the Sheet Level Filters sheet.
    Handles the preparation of sheet filter information for the Excel export.
    """
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare sheet filter information for the Excel export.
        
        Returns:
            List of dictionaries containing sheet filter information
        """
        self._log_debug_info("Starting sheet filters data preparation")
        
        try:
            result = []
            
            # Get worksheets from metadata
            worksheets = self.metadata.get('worksheets', [])
            # Also get the detailed top-level filters collection (from extractor)
            detailed_filters = self.metadata.get('filters', [])
            if not isinstance(detailed_filters, list):
                detailed_filters = []
            if not isinstance(worksheets, list):
                self._log_debug_info("No valid worksheets found in metadata")
                return []
            
            # Build lookups for enrichment: by (worksheet,name) and (worksheet,field)
            df_by_ws_name: Dict[tuple, Dict[str, Any]] = {}
            df_by_ws_field: Dict[tuple, Dict[str, Any]] = {}
            for df in detailed_filters:
                if not isinstance(df, dict):
                    continue
                if (df.get('class') or '').lower() != 'worksheet':
                    continue
                ws = str(df.get('worksheet') or '').lower().strip()
                nm = str(df.get('name') or '').lower().strip()
                fld = str(df.get('field') or '').lower().strip()
                if ws and nm:
                    df_by_ws_name[(ws, nm)] = df
                if ws and fld:
                    df_by_ws_field[(ws, fld)] = df
                
            # Track processed filters to avoid duplicates
            processed_filters = set()
            filter_count = 0
            
            for ws_idx, worksheet in enumerate(worksheets):
                if not isinstance(worksheet, dict):
                    continue
                    
                # Get worksheet info
                ws_name = self._get_safe_value(worksheet, 'name', f'Worksheet_{ws_idx}')
                ws_type = self._get_safe_value(worksheet, 'type', 'worksheet').lower()
                
                # Get filters for this worksheet
                filters = worksheet.get('filters', [])
                if not isinstance(filters, list):
                    continue
                    
                for filter_idx, filter_data in enumerate(filters):
                    if not isinstance(filter_data, dict):
                        continue
                        
                    # Get basic filter info
                    filter_id = self._get_safe_value(filter_data, 'id', f'filter_{ws_idx}_{filter_idx}')
                    filter_name = self._get_safe_value(filter_data, 'name', f'Filter_{filter_idx}')
                    
                    # Create a unique key for this filter
                    filter_key = (
                        str(ws_name).lower().strip(),
                        str(filter_name).lower().strip(),
                        str(filter_id).lower().strip()
                    )
                    
                    # Skip if we've already processed this filter
                    if filter_key in processed_filters:
                        continue
                        
                    processed_filters.add(filter_key)
                    filter_count += 1
                    
                    # Get filter properties
                    filter_type = self._get_safe_value(filter_data, 'filter_type', 'Unknown')
                    data_type = self._get_safe_value(filter_data, 'data_type', 'Unknown')
                    role = self._get_safe_value(filter_data, 'role', 'N/A')
                    
                    # Get filter values (enrich from detailed_filters if missing)
                    values = filter_data.get('values', [])
                    if not isinstance(values, list):
                        values = []
                        
                    # Get filter configuration (enrich from detailed_filters if missing)
                    config = filter_data.get('config', {})
                    if not isinstance(config, dict):
                        config = {}
                    
                    # Get filter state (enrich from detailed_filters if missing)
                    state = filter_data.get('state', {})
                    if not isinstance(state, dict):
                        state = {}
                    
                    # Get filter target (what the filter is applied to)
                    target = filter_data.get('target', {})
                    if not isinstance(target, dict):
                        target = {}

                    # Get the field being filtered (fallback to filter_data['field'])
                    field = target.get('field', {})
                    if not isinstance(field, dict):
                        field = {}

                    field_name = field.get('name') if isinstance(field, dict) else None
                    if not field_name:
                        # Fallbacks from extracted filter
                        fld = filter_data.get('field') or filter_data.get('name')
                        if isinstance(fld, str) and fld.strip():
                            field_name = fld.strip()
                    
                    # Enrich missing parts from detailed_filters
                    if (not values) or (not state) or (not config):
                        key_name = (str(ws_name).lower().strip(), str(filter_name).lower().strip())
                        key_field = (str(ws_name).lower().strip(), str(field_name or '').lower().strip())
                        df_match = df_by_ws_name.get(key_name) or df_by_ws_field.get(key_field)
                        if isinstance(df_match, dict):
                            if not values:
                                dv = df_match.get('values')
                                if isinstance(dv, list):
                                    values = dv
                            if not state:
                                st = df_match.get('state')
                                if isinstance(st, dict):
                                    state = st
                            if not config:
                                cfg = df_match.get('config')
                                if isinstance(cfg, dict):
                                    config = cfg
                            # If field_name still empty, try from df_match
                            if not field_name:
                                mf = df_match.get('field') or df_match.get('name')
                                if isinstance(mf, str) and mf.strip():
                                    field_name = mf.strip()

                    # Clean field name: remove data source prefix patterns
                    ds_name = filter_data.get('source_datasource') or ''
                    def _strip_ds_prefix(name: str) -> str:
                        if not isinstance(name, str):
                            return name
                        s = name.strip()
                        # Strip {ds}. and [ds]. variants if matching ds_name
                        if ds_name:
                            for pfx in (ds_name, f"[{ds_name}]", f"{{{ds_name}}}"):
                                if s.startswith(pfx + '.'):
                                    s = s[len(pfx) + 1:]
                        # Generic brace/bracket source prefix
                        if s.startswith('{') and '}. ' in s:
                            # rare variant with space
                            s = s.split('}.', 1)[1].lstrip()
                        if s.startswith('{') and '}.' in s:
                            s = s.split('}.', 1)[1]
                        if s.startswith('[') and '].' in s:
                            s = s.split('].', 1)[1]
                        return s
                    if field_name:
                        field_name = _strip_ds_prefix(field_name)
                    
                    # Flatten values: prefer formatted_value/value; handle ranges nicely
                    flat_vals: List[str] = []
                    if isinstance(values, list):
                        for v in values:
                            if isinstance(v, dict):
                                vtype = str(v.get('type', '')).lower()
                                if vtype == 'range':
                                    start = v.get('start') or ''
                                    end = v.get('end') or ''
                                    if start or end:
                                        flat_vals.append(f"{start} - {end}".strip())
                                else:
                                    s = v.get('formatted_value') or v.get('value')
                                    if isinstance(s, str) and s.strip():
                                        flat_vals.append(s.strip())
                            elif isinstance(v, (str, int, float)):
                                flat_vals.append(str(v))
                    values_text = ', '.join([s for s in flat_vals if s]) if flat_vals else 'N/A'
                    # If no explicit values, consider state-derived hints
                    if values_text in ('', 'N/A', None):
                        if isinstance(state, dict):
                            # Wildcard pattern
                            wc = state.get('wildcard')
                            if isinstance(wc, str) and wc.strip():
                                values_text = f"Wildcard: {wc.strip()}"
                            # Numeric/date range
                            if values_text in ('', 'N/A', None):
                                rng = state.get('range')
                                if isinstance(rng, (list, tuple)) and len(rng) >= 2:
                                    start_v = '' if rng[0] is None else str(rng[0])
                                    end_v = '' if rng[1] is None else str(rng[1])
                                    if start_v or end_v:
                                        values_text = f"{start_v} - {end_v}"

                    # Selection synthesis: state.selection > is_exclude > config.selection_type
                    selection_val = 'N/A'
                    # Highest priority: explicit state.selection string
                    if isinstance(state, dict):
                        sel = state.get('selection')
                        if isinstance(sel, str) and sel.strip():
                            selection_val = sel.strip()
                        # Only set All if explicitly flagged
                        if selection_val in ('', 'N/A', None):
                            try:
                                if bool(state.get('is_all_selected')):
                                    selection_val = 'All'
                            except Exception:
                                pass
                    # If we have concrete values (members/range/wildcard), prefer Include/Exclude based on is_exclude
                    if selection_val in ('', 'N/A', None) and values_text not in ('', 'N/A', None):
                        try:
                            selection_val = 'Exclude' if bool(filter_data.get('is_exclude')) else 'Include'
                        except Exception:
                            pass
                    # Do NOT default to All based solely on config.selection_type
                    # If still unknown, surface selection_type only if not 'all'
                    if selection_val in ('', 'N/A', None):
                        sel_type = (config.get('selection_type') or '').strip()
                        if sel_type and sel_type.lower() not in ('all',):
                            selection_val = sel_type

                    # Create the filter data dictionary
                    filter_row = {
                        'Workbook Name': self.base_name_only,
                        'File Type': self.file_type,
                        'Filter ID': filter_id,
                        'Filter Name': filter_name,
                        'Filter Type': filter_type,
                        'Data Type': data_type,
                        'Role': role,
                        'Worksheet': ws_name,
                        'Worksheet Name': ws_name,
                        'Worksheet Type': ws_type.title(),
                        'Field Name': field_name or self._get_safe_value(field, 'name', 'N/A'),
                        'Field Type': self._get_safe_value(field, 'type', 'N/A'),
                        'Is Visible': self._get_safe_value(filter_data, 'is_visible', True),
                        'Is Interactive': self._get_safe_value(filter_data, 'is_interactive', True),
                        'Is Required': self._get_safe_value(filter_data, 'is_required', False),
                        'Is Excluded': self._get_safe_value(filter_data, 'is_excluded', False),
                        'Is All Selected': self._get_safe_value(state, 'is_all_selected', True),
                        'Value Count': len(flat_vals),
                        'Filter Value': values_text,
                        'Selection': selection_val,
                        'Created': self._get_safe_value(filter_data, 'created', 'N/A'),
                        'Last Modified': self._get_safe_value(filter_data, 'modified', 'N/A')
                    }
                    
                    # Add filter configuration
                    if 'data_source' in config:
                        filter_row['Data Source'] = config['data_source']
                    if 'table' in config:
                        filter_row['Table'] = config['table']
                    if 'column' in config:
                        filter_row['Column'] = config['column']
                    
                    # Add filter state information
                    if 'selection' in state and state.get('selection') not in (None, ''):
                        filter_row['Selection'] = state['selection']
                    if 'wildcard' in state:
                        filter_row['Wildcard'] = state['wildcard']
                    if 'range' in state and isinstance(state['range'], (list, tuple)) and len(state['range']) >= 2:
                        filter_row['Range Start'] = state['range'][0]
                        filter_row['Range End'] = state['range'][1]
                    
                    # Add target information
                    if 'type' in target:
                        filter_row['Target Type'] = target['type']
                    if 'field' in target and isinstance(target['field'], dict):
                        field = target['field']
                        filter_row['Field ID'] = field.get('id', 'N/A')
                        filter_row['Field Data Type'] = field.get('data_type', 'N/A')
                    
                    result.append(filter_row)
                    
                    # Log progress for large numbers of filters
                    if (filter_count % 50) == 0:
                        self._log_debug_info(f"Processed {filter_count} filters so far...")
            
            self._log_debug_info(f"Completed processing {filter_count} unique sheet filters")
            return result
            
        except Exception as e:
            logger.error(f"Error preparing sheet filters data: {str(e)}", exc_info=True)
            # Return a minimal filter row with error information
            return [{
                'Workbook Name': self.base_name_only,
                'File Type': self.file_type,
                'Error': f"Error preparing sheet filters data: {str(e)}"
            }]
