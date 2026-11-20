"""
Base Preparer Module

Contains the base class for all metadata preparers with common functionality.
"""

import os
import re
from typing import Dict, List, Any, Optional, Union
import logging

# Configure logging
logger = logging.getLogger(__name__)

class BasePreparer:
    """
    Base class for all metadata preparers.
    Provides common functionality and interface for all sheet-specific preparers.
    """
    
    def __init__(self, metadata: Dict[str, Any], base_name: str, object_type: str):
        """
        Initialize the base preparer.
        
        Args:
            metadata: Dictionary containing the metadata
            base_name: Base name of the file being processed
            object_type: Type of object ('workbook', 'datasource', 'combined', etc.)
        """
        self.metadata = metadata
        self.base_name = base_name
        self.object_type = object_type.lower()
        self.base_name_only = os.path.splitext(os.path.basename(base_name))[0]
        self.file_type = self._get_file_type()
        # Build a datasource caption map upfront for preparers that need it
        try:
            self._ds_caption_map: Dict[str, str] = self._build_ds_caption_map(self.metadata)
        except Exception:
            self._ds_caption_map = {}
        
    def _get_file_type(self) -> str:
        """Determine the file type based on object_type."""
        if self.object_type == 'workbook':
            return 'twb'
        elif self.object_type == 'datasource':
            return 'tds'
        elif self.object_type == 'combined':
            return 'combined'
        else:
            return 'unknown'
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Main method to prepare the data for the sheet.
        Must be implemented by all subclasses.
        
        Returns:
            List of dictionaries containing the prepared data for the sheet
        """
        raise NotImplementedError("Subclasses must implement the prepare method")
    
    def _log_debug_info(self, message: str, data: Any = None):
        """Helper method for consistent debug logging."""
        logger.debug(f"[{self.__class__.__name__}] {message}")
        if data is not None:
            logger.debug(f"Data: {data}")
    
    def _get_safe_value(self, data: Dict, key: str, default: Any = '') -> Any:
        """Safely get a value from a dictionary with a default."""
        if not isinstance(data, dict):
            return default
        return data.get(key, default)
    
    def _get_nested_value(self, data: Dict, keys: List[str], default: Any = '') -> Any:
        """Safely get a value from a nested dictionary."""
        if not isinstance(data, dict):
            return default
            
        current = data
        for key in keys:
            if not isinstance(current, dict) or key not in current:
                return default
            current = current[key]
            
        return current if current is not None else default

    def _derive_datasource_caption(self, ds_like: Dict[str, Any] | Any, fallback_name: str) -> str:
        """Return a human-friendly caption for a datasource-like value.
        Prefers explicit 'caption' field; otherwise attempts to extract caption from
        XML-like strings; finally falls back to the provided name.
        Accepts either a dict or a raw string (wrapped internally).
        """
        try:
            # Normalize input to dict for convenience
            if not isinstance(ds_like, dict):
                ds_like = {'name': str(ds_like) if ds_like is not None else ''}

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
                        m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                        if not m:
                            m = re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                        if m:
                            cap = m.group(1).strip()
                            break
            # Try global caption map if still missing or if fallback is a federated id
            try:
                name_candidates = []
                for k in ('name','Name','datasource','Datasource','data source','Data Source'):
                    v = ds_like.get(k)
                    if isinstance(v, str) and v.strip():
                        name_candidates.append(v.strip())
                if isinstance(fallback_name, str) and fallback_name.strip():
                    name_candidates.append(fallback_name.strip())
                ds_map = getattr(self, '_ds_caption_map', {}) or {}
                for nm in name_candidates:
                    if isinstance(nm, str) and nm.lower().startswith('federated.') and nm in ds_map:
                        cap = cap or ds_map.get(nm)
                        break
            except Exception:
                pass
            if not cap:
                # If fallback_name looks readable (not federated.*), use it
                s = str(fallback_name or '').strip()
                if s and not s.lower().startswith('federated.'):
                    cap = s
            return cap or str(fallback_name or '').strip() or 'N/A'
        except Exception:
            return str(fallback_name or '').strip() or 'N/A'

    def _build_ds_caption_map(self, meta: Dict[str, Any]) -> Dict[str, str]:
        """Scan metadata to build a map of federated.* datasource names to human captions.
        Heuristics: look for dicts with ('name','caption') pairs; parse XML-like strings; walk lists/dicts recursively.
        """
        result: Dict[str, str] = {}
        try:
            import re
            def add_pair(name: str | None, caption: str | None):
                if not isinstance(name, str) or not isinstance(caption, str):
                    return
                n = name.strip(); c = caption.strip()
                if not n or not c:
                    return
                if n.lower().startswith('federated.') and not c.lower().startswith('federated.'):
                    result.setdefault(n, c)
            def parse_xml_like(s: str) -> tuple[str|None, str|None]:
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
            def walk(x: Any):
                if isinstance(x, dict):
                    # direct fields
                    nm = x.get('name') or x.get('Name')
                    cp = x.get('caption') or x.get('Caption') or x.get('data_source_caption') or x.get('Data Source Caption')
                    if isinstance(nm, str) and isinstance(cp, str):
                        add_pair(nm, cp)
                    # inspect values for xml-like strings
                    for v in x.values():
                        if isinstance(v, str):
                            n2, c2 = parse_xml_like(v)
                            add_pair(n2, c2)
                        else:
                            walk(v)
                elif isinstance(x, list):
                    for it in x:
                        walk(it)
                else:
                    # strings at top level
                    if isinstance(x, str):
                        n2, c2 = parse_xml_like(x)
                        add_pair(n2, c2)
            walk(meta)
        except Exception:
            return result

    # --- Common normalization helpers ---
    def _strip_tds_extension(self, value: Any) -> Any:
        """Remove trailing .tds or .tdsx from a string, case-insensitive.
        Returns the original value if not a string.
        """
        try:
            if not isinstance(value, str):
                return value
            s = value.strip()
            low = s.lower()
            if low.endswith('.tdsx'):
                return s[:-5]
            if low.endswith('.tds'):
                return s[:-4]
            return s
        except Exception:
            return value
