"""
Source Filters Preparer Module

Contains the preparer for the Source Level Filters sheet in the Excel export.
"""

from typing import Dict, List, Any, Optional, Set, Tuple, Union
from .base_preparer import BasePreparer
import logging
import json
from datetime import datetime

logger = logging.getLogger(__name__)

class SourceFiltersPreparer(BasePreparer):
    """
    Preparer for the Source Level Filters sheet.
    Handles the preparation of source filter information for the Excel export.
    """
    
    def _format_filter_value(self, value: Any) -> str:
        """Format a single filter value for display."""
        if isinstance(value, dict):
            if 'formatted_value' in value:
                return str(value['formatted_value'])
            if 'value' in value:
                return str(value['value'])
            return json.dumps(value, ensure_ascii=False)
        return str(value)
    
    def _format_filter_values(self, values: List[Any], max_length: int = 1000) -> str:
        """Format a list of filter values for display, with truncation if needed."""
        if not values:
            return 'N/A'
            
        # Format each value
        formatted = [self._format_filter_value(v) for v in values]
        
        # Join with commas and check length
        result = ', '.join(formatted)
        if len(result) > max_length:
            result = result[:max_length] + '...'
            
        return result
    
    def _get_filter_type_description(self, filter_type: str) -> str:
        """Get a human-readable description of the filter type."""
        type_map = {
            'categorical': 'Categorical',
            'quantitative': 'Quantitative',
            'date': 'Date',
            'relative_date': 'Relative Date',
            'top_n': 'Top N',
            'top_percent': 'Top %',
            'top_sum': 'Top Sum',
            'top_avg': 'Top Average',
            'wildcard': 'Wildcard',
            'condition': 'Condition',
            'formula': 'Formula',
            'extract': 'Extract',
            'context': 'Context'
        }
        return type_map.get(filter_type.lower(), filter_type)
    
    def _format_config(self, config: Dict[str, Any]) -> str:
        """Format filter configuration as a string."""
        if not config:
            return 'N/A'
            
        # Format date-related configs
        if 'date-format' in config or 'time-format' in config:
            parts = []
            if 'date-format' in config:
                parts.append(f"Date Format: {config['date-format']}")
            if 'time-format' in config:
                parts.append(f"Time Format: {config['time-format']}")
            return ' | '.join(parts)
            
        # Format selection type for categorical filters
        if 'selection_type' in config:
            return f"Selection: {config['selection_type'].title()}"
            
        # Default: return as JSON
        return json.dumps(config, ensure_ascii=False)
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare source filter information for the Excel export.
        
        Returns:
            List of dictionaries containing source filter information
        """
        self._log_debug_info("Starting source filters data preparation")
        
        try:
            result = []
            
            # Get filters from metadata
            all_filters = self.metadata.get('filters', [])
            if not isinstance(all_filters, list):
                self._log_debug_info("No filters found in metadata")
                return []
            
            # Track processed filters to avoid duplicates
            processed_filters = set()
            filter_count = 0
            
            for filter_data in all_filters:
                if not isinstance(filter_data, dict):
                    continue
                
                # Only process source-level filters (class='source' or 'extract')
                filter_class = filter_data.get('class', '').lower()
                if filter_class not in ('source', 'extract'):
                    continue
                
                # Get basic filter info with robust derivation for Filter Name
                filter_type = self._get_safe_value(filter_data, 'filter_type', 'Unknown')
                datasource = self._get_safe_value(filter_data, 'datasource', 'Unnamed Datasource')
                # Resolve a human-friendly caption with aggressive mapping
                try:
                    ds_caption = self._resolve_ds_caption(datasource)
                except Exception:
                    ds_caption = self._derive_datasource_caption(datasource, str(datasource))
                # Strip .tds/.tdsx if present
                try:
                    ds_caption = self._strip_tds_extension(ds_caption)
                except Exception:
                    pass
                field = self._get_safe_value(filter_data, 'field', '') or self._get_safe_value(filter_data, 'field_name', '') or self._get_safe_value(filter_data, 'column', '')
                # Derive filter name from multiple candidates
                config_ci = filter_data.get('config') if isinstance(filter_data.get('config'), dict) else {}
                name_candidates = [
                    filter_data.get('name'),
                    filter_data.get('filter'),
                    filter_data.get('caption'),
                    filter_data.get('id'),
                    filter_data.get('field'),
                    filter_data.get('field_name'),
                    filter_data.get('column'),
                    config_ci.get('name'),
                ]
                filter_name = ''
                for cand in name_candidates:
                    if isinstance(cand, str) and cand.strip():
                        filter_name = cand.strip()
                        break
                if not filter_name:
                    # Fallback to field if available
                    if isinstance(field, str) and field.strip():
                        filter_name = field.strip()
                    else:
                        filter_name = 'N/A'
                
                # Create a unique key for this filter
                filter_key = (
                    str(datasource).lower().strip(),
                    str(filter_name).lower().strip(),
                    str(field).lower().strip()
                )
                
                # Skip if we've already processed this filter
                if filter_key in processed_filters:
                    continue
                
                processed_filters.add(filter_key)
                filter_count += 1
                
                # Get filter values
                values = filter_data.get('values', [])
                if not isinstance(values, list):
                    values = []
                
                # Get filter configuration
                config = filter_data.get('config', {})
                if not isinstance(config, dict):
                    config = {}
                
                # Format values based on type
                formatted_values = []
                range_start = None
                range_end = None
                
                for value in values:
                    if not isinstance(value, dict):
                        formatted_values.append(str(value))
                        continue
                        
                    value_type = value.get('type', 'value')
                    
                    if value_type == 'range':
                        range_start = value.get('start')
                        range_end = value.get('end')
                        range_str = f"{range_start} to {range_end}"
                        if 'inclusive' in value and not value['inclusive']:
                            range_str += " (exclusive)"
                        formatted_values.append(f"Range: {range_str}")
                    else:
                        formatted_value = value.get('formatted_value', value.get('value', str(value)))
                        formatted_values.append(str(formatted_value))
                
                # Create the filter data dictionary with only the required columns for the Excel template
                filter_row = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type,
                    'Data Source': ds_caption or datasource,
                    'Filter Name': filter_name,
                    'Field': field or filter_data.get('field_name') or 'N/A',
                    'Filter Type': self._get_filter_type_description(filter_type or filter_data.get('type') or 'Unknown'),
                    'Filter Value': self._format_filter_values(formatted_values),
                    'Filter Class': filter_class.title() if filter_class else 'N/A'
                }
                
                # Do not add 'Range Start'/'Range End' to Source Level Filters output
                
                # Add filter class (source or extract)
                filter_row['Filter Class'] = filter_class.title()
                
                # Add any additional metadata
                for key, value in filter_data.items():
                    if key not in filter_row and key not in ('values', 'config', 'class'):
                        filter_row[key] = value
                
                result.append(filter_row)
                
                # Log progress for large numbers of filters
                if (filter_count % 50) == 0:
                    self._log_debug_info(f"Processed {filter_count} source filters so far...")
            
            self._log_debug_info(f"Completed processing {filter_count} unique source filters")
            return result
            
        except Exception as e:
            logger.error(f"Error preparing source filters data: {str(e)}", exc_info=True)
            # Return a minimal filter row with error information
            return [{
                'Source File': self.base_name_only,
                'File Type': self.file_type,
                'Error': f"Error preparing source filters data: {str(e)}"
            }]

    # --- Helpers ---
    def _resolve_ds_caption(self, ds_like: Any) -> str:
        """Resolve datasource caption using multiple strategies to avoid federated IDs."""
        # 1) Try base derivation first
        caption = self._derive_datasource_caption(ds_like, str(ds_like))
        if isinstance(caption, str) and caption.strip() and not caption.strip().lower().startswith('federated.'):
            return caption.strip()
        # 2) Try global map from BasePreparer
        try:
            ds_map = getattr(self, '_ds_caption_map', {}) or {}
            name_candidates: List[str] = []
            if isinstance(ds_like, dict):
                for k in ('name','Name','datasource','Datasource','data source','Data Source','id','Id','ID'):
                    v = ds_like.get(k)
                    if isinstance(v, str) and v.strip():
                        name_candidates.append(v.strip())
            else:
                s = str(ds_like) if ds_like is not None else ''
                if s.strip():
                    name_candidates.append(s.strip())
            for nm in name_candidates:
                if nm in ds_map:
                    c = ds_map.get(nm)
                    if isinstance(c, str) and c.strip():
                        return c.strip()
        except Exception:
            pass
        # 3) Build a local mapping from self.metadata datasources
        try:
            local_map = self._build_local_ds_map()
            for key in list(local_map.keys()):
                # also add lowercase keys for robustness
                val = local_map[key]
                if isinstance(key, str):
                    local_map.setdefault(key.strip().lower(), val)
            # Check candidates in local map
            cand_keys: List[str] = []
            if isinstance(ds_like, dict):
                for k in ('name','Name','datasource','Datasource','data source','Data Source','id','Id','ID'):
                    v = ds_like.get(k)
                    if isinstance(v, str) and v.strip():
                        cand_keys.append(v.strip())
            else:
                s = str(ds_like) if ds_like is not None else ''
                if s.strip():
                    cand_keys.append(s.strip())
            for k in cand_keys:
                c = local_map.get(k) or local_map.get(k.lower())
                if isinstance(c, str) and c.strip():
                    return c.strip()
        except Exception:
            pass
        # 4) Last resort: base derivation result (even if federated)
        return caption

    def _build_local_ds_map(self) -> Dict[str, str]:
        """Construct a mapping of federated names/ids to captions from metadata structures."""
        m: Dict[str, str] = {}
        try:
            import re
            def add_pair(name: str | None, caption: str | None):
                if not isinstance(name, str) or not isinstance(caption, str):
                    return
                n = name.strip(); c = caption.strip()
                if not n or not c:
                    return
                if n.lower().startswith('federated.') and not c.lower().startswith('federated.'):
                    m.setdefault(n, c)
            def parse_xml_like(s: str) -> tuple[Optional[str], Optional[str]]:
                if not isinstance(s, str) or '<' not in s or 'caption' not in s.lower():
                    return None, None
                try:
                    name_m = re.search(r"name\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                    if not name_m:
                        name_m = re.search(r"name\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                    cap_m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                    if not cap_m:
                        cap_m = re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                    nm = name_m.group(1).strip() if name_m else None
                    cp = cap_m.group(1).strip() if cap_m else None
                    return nm, cp
                except Exception:
                    return None, None
            # Inspect datasources collection
            dss = self.metadata.get('datasources')
            if isinstance(dss, list):
                for ds in dss:
                    if not isinstance(ds, dict):
                        continue
                    nm = ds.get('name') or ds.get('id')
                    cp = ds.get('caption') or ds.get('data_source_caption') or ds.get('Data Source Caption')
                    if isinstance(nm, str) and isinstance(cp, str):
                        add_pair(nm, cp)
                    # check nested/alt fields
                    for v in ds.values():
                        if isinstance(v, str):
                            n2, c2 = parse_xml_like(v)
                            add_pair(n2, c2)
            # Flat datasource_info shape
            dsi = self.metadata.get('datasource_info', {})
            if isinstance(dsi, dict):
                nm = dsi.get('name') or dsi.get('id')
                cp = dsi.get('caption') or dsi.get('data_source_caption')
                if isinstance(nm, str) and isinstance(cp, str):
                    add_pair(nm, cp)
                for v in dsi.values():
                    if isinstance(v, str):
                        n2, c2 = parse_xml_like(v)
                        add_pair(n2, c2)
        except Exception:
            return m
        return m
