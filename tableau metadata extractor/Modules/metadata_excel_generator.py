"""
Metadata Excel Generator Module

This module provides functionality to generate Excel files with a structure matching _metadata.xlsx
for Tableau metadata (workbooks, published metadata, and combined).
"""

import os
import pandas as pd
from pathlib import Path
from datetime import datetime
from typing import Dict, List, Optional, Union, Any
import openpyxl
import logging
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

class MetadataExcelGenerator:
    """
    Centralized generator for multi-sheet Tableau metadata Excel files.
    Accepts a dict: {sheet_name: [row_dict, ...]} and writes a modern, styled Excel file.
    """
    def __init__(self, output_dir: str = None):
        self.output_dir = output_dir or os.path.join(os.path.dirname(os.path.dirname(__file__)), 'output')
        # Global legacy schema used across workbook, published datasource, and combined outputs
        self.sheet_structures = {
            'Summary': [
                'Source File', 'File Type', 'Data sources', 'Tables', 'Custom SQL',
                'Initial SQL', 'Dashboards', 'Sheets', 'Total Columns', 'Parameters',
                'Filters', 'Calculations', 'LOD Calculations', 'Groups', 'Sets'
            ],
            'Data Source': [
                'Source File', 'File Type', 'Data Source Caption', 'Connection Type',
                'dbname', 'schema', 'service', 'username', 'warehouse', 'server', 'port'
            ],
            'Tables': [
                'Source File', 'File Type', 'Data Source Name', 'Table Name', 'Table Type'
            ],
            'Relationships': [
                'Source File', 'File Type',
                'Relationship ID', 'Relationship Name', 'Source Table', 'Target Table', 'Custom SQL',
                'Cardinality', 'Source column', 'Target column', 'Operation'
            ],
            'Worksheets': [
                'Source File', 'File Type', 'Worksheet Name', 'Used Column', 'Visual type', 'Dashboard'
            ],
            'Columns': [
                'Source File', 'File Type', 'Data Source Name', 'From Table',
                'Field Name', 'Field Type', 'Measure/Attribute', 'formula'
            ],
            'Sheet Level Filters': [
                'Source File', 'File Type', 'Worksheet Name', 'Field Name',
                'Selection', 'Filter Value'
            ],
            'Data source level filters': [
                'Source File', 'File Type', 'Data Source', 'Filter Name',
                'Field', 'Filter Type', 'Filter Value', 'Filter Class'
            ]
        }
        from openpyxl.styles import Font, PatternFill, Border, Side
        self.header_fill = PatternFill(start_color='FFD9D9D9', end_color='FFD9D9D9', fill_type='solid')
        self.header_font = Font(bold=True)
        self.border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )

    def _normalize_datasource_display(self, value: Any, row_ci: dict | None = None) -> Any:
        """
        Normalize datasource identifiers to a human-friendly caption.
        Accepts raw identifiers like 'federated.xxxxx' or XML-like tags such as
        <datasource caption="CAPTION" ... name="federated.x" ...> and returns just the caption.

        If a caption-like field exists in the current row, prefer it.
        """
        try:
            # Prefer explicit caption from row if available
            if isinstance(row_ci, dict):
                for k in (
                    'data source caption', 'caption', 'datasource caption',
                    'data source name', 'datasource name', 'datasource', 'data source'
                ):  
                    v = row_ci.get(k)
                    if isinstance(v, str) and v.strip():
                        # If this key explicitly indicates caption, return it directly
                        if 'caption' in k:
                            return v.strip()
                        # If candidate is an XML-like tag with caption, extract it
                        try:
                            sv = v.strip()
                            if '<' in sv and 'caption' in sv.lower():
                                import re
                                m = re.search(r"caption\s*=\s*\"([^\"]+)\"", sv, flags=re.IGNORECASE)
                                if not m:
                                    m = re.search(r"caption\s*=\s*'([^']+)'", sv, flags=re.IGNORECASE)
                                if m:
                                    return m.group(1).strip()
                        except Exception:
                            pass
                        # Otherwise keep as candidate if value looks like a readable caption
                        candidate = v.strip()
                        # Heuristic: if candidate contains spaces or parentheses, treat as caption
                        if any(ch in candidate for ch in (' ', '(', ')')) and not candidate.lower().startswith('federated.'):
                            return candidate
                # If row contains a dict-shaped datasource, prefer its caption
                try:
                    for dk in ('datasource', 'data source'):
                        dv = row_ci.get(dk)
                        if isinstance(dv, dict):
                            cap = dv.get('caption') or dv.get('Caption')
                            if isinstance(cap, str) and cap.strip():
                                return cap.strip()
                            nm = dv.get('name') or dv.get('Name')
                            if isinstance(nm, str) and nm.strip():
                                ds_map = getattr(self, '_ds_caption_map', {}) or {}
                                if nm.strip() in ds_map:
                                    return ds_map.get(nm.strip())
                except Exception:
                    pass
            # Parse XML-like tag strings
            s = '' if value is None else str(value)
            if '<' in s and 'caption' in s.lower():
                import re
                # caption="..." or caption='...'
                m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                if not m:
                    m = re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                if m:
                    return m.group(1).strip()
            # If it's a federated.* id, try a global caption map built during save()
            try:
                sv = s.strip()
                if isinstance(sv, str) and sv.lower().startswith('federated.'):
                    ds_map = getattr(self, '_ds_caption_map', {}) or {}
                    if isinstance(ds_map, dict) and sv in ds_map:
                        return ds_map.get(sv, sv)
                    if isinstance(row_ci, dict):
                        nm = (
                            row_ci.get('name') or row_ci.get('datasource') or row_ci.get('data source') or
                            row_ci.get('datasource name') or row_ci.get('data source name')
                        )
                        if isinstance(nm, str) and nm.strip() in ds_map:
                            return ds_map.get(nm.strip(), sv)
            except Exception:
                pass
            # If it's an internal id like federated.*, try to fall back to friendly name if present in value
            # Otherwise, return as-is
            return s
        except Exception:
            return value

    def add_data(self, sheet_name: str, data: List[Dict[str, Any]]) -> bool:
        """
        Add data to a specific sheet in the Excel file.
        
        Args:
            sheet_name: Name of the sheet to add data to
            data: List of dictionaries where each dictionary represents a row
            
        Returns:
            bool: True if data was added successfully, False otherwise
        """
        try:
            # If no workbook exists yet, create one
            if not hasattr(self, 'workbook'):
                self.workbook = openpyxl.Workbook()
                # Remove the default sheet if it exists
                if self.workbook.sheetnames:
                    self.workbook.remove(self.workbook.active)
            
            # Create the sheet if it doesn't exist
            if sheet_name not in self.workbook.sheetnames:
                ws = self.workbook.create_sheet(title=sheet_name)
                # Add headers if this is a known sheet type
                if sheet_name in self.sheet_structures:
                    headers = [h for h in self.sheet_structures[sheet_name] if str(h).strip().lower() != 'workbook name']
                    ws.append(headers)
                # Apply header styling
                for cell in ws[1]:
                    cell.font = self.header_font
                    cell.fill = self.header_fill
            else:
                ws = self.workbook[sheet_name]
            
            # Add the data rows
            # Track Relationship sheet stats
            _rels_received = len(data) if sheet_name == 'Relationships' and isinstance(data, list) else 0
            _rels_written = 0
            _rels_skipped = 0
            for row in data:
                if not row:
                    continue
                # Convert row dict to list in the correct column order
                if sheet_name in self.sheet_structures:
                    row_data = []
                    skip_row = False
                    # Prepare a case-insensitive view of keys
                    row_ci = { (k.strip().lower() if isinstance(k, str) else k): v for k, v in row.items() }
                    # Incrementally build the federated->caption map for add_data path
                    try:
                        ds_map = getattr(self, '_ds_caption_map', {}) or {}
                        import re
                        def _extract_attrs(xml_like: str) -> tuple[str|None, str|None]:
                            try:
                                name_match = re.search(r"name\s*=\s*\"([^\"]+)\"", xml_like, flags=re.IGNORECASE)
                                if not name_match:
                                    name_match = re.search(r"name\s*=\s*'([^']+)'", xml_like, flags=re.IGNORECASE)
                                cap_match = re.search(r"caption\s*=\s*\"([^\"]+)\"", xml_like, flags=re.IGNORECASE)
                                if not cap_match:
                                    cap_match = re.search(r"caption\s*=\s*'([^']+)'", xml_like, flags=re.IGNORECASE)
                                nm = name_match.group(1).strip() if name_match else None
                                cp = cap_match.group(1).strip() if cap_match else None
                                return nm, cp
                            except Exception:
                                return None, None
                        for r in row_ci.values():
                            if not isinstance(r, dict):
                                continue
                            # gather candidate raw ids and captions
                            candidates = []
                            for k in ('Data Source', 'Data Source Name', 'Datasource', 'Datasource Name', 'name', 'datasource'):
                                v = r.get(k)
                                if isinstance(v, str) and v.strip():
                                    candidates.append(v.strip())
                            captions = []
                            for k in (
                                'Data Source Caption', 'Caption',
                                'Data Source Name', 'Datasource', 'Name'
                            ):
                                v = r.get(k)
                                if isinstance(v, str) and v.strip():
                                    sv = v.strip()
                                    if not sv.lower().startswith('federated.'):
                                        captions.append(sv)
                            # parse XML-like
                            for v in list(candidates):
                                if isinstance(v, str) and '<' in v and 'caption' in v.lower():
                                    nm, cp = _extract_attrs(v)
                                    if nm and cp:
                                        candidates.append(nm)
                                        captions.append(cp)
                        cap_val = None
                        for c in captions:
                            if isinstance(c, str) and c:
                                cap_val = c
                                break
                        if cap_val:
                            for c in candidates:
                                if isinstance(c, str) and c.lower().startswith('federated.'):
                                    ds_map.setdefault(c, cap_val)
                        self._ds_caption_map = ds_map
                    except Exception:
                        pass
                    def _is_blank(v) -> bool:
                        try:
                            s = str(v).strip().lower()
                            return s in ('', 'n/a', 'na', 'none', 'null', 'nan')
                        except Exception:
                            return False
                    for col in self.sheet_structures[sheet_name]:
                        # Remove 'Workbook Name' column entirely
                        if str(col).strip().lower() == 'workbook name':
                            continue
                        val = row.get(col, '')
                        # Backward compatibility: map 'Workbook Name' -> 'Source File'
                        if (val == '' or val is None) and col == 'Source File':
                            val = row.get('Workbook Name', '')
                        # Backward compatibility for Columns sheet: 'Calculation' -> 'Formula'
                        if (val == '' or val is None) and col == 'Formula':
                            val = row.get('Calculation', '')
                        # Targeted backfill for Sheet Level Filters critical columns
                        if sheet_name == 'Sheet Level Filters':
                            ck = col.strip().lower()
                            if ck == 'worksheet name':
                                if _is_blank(val):
                                    val = (
                                        row.get('Worksheet Name') or row_ci.get('worksheet name') or
                                        row.get('Worksheet') or row_ci.get('worksheet') or
                                        row.get('Sheet') or row_ci.get('sheet') or
                                        row.get('Name') or row_ci.get('name') or ''
                                    )
                            elif ck == 'field name':
                                if _is_blank(val):
                                    val = (
                                        row.get('Field Name') or row_ci.get('field name') or
                                        row.get('Field') or row_ci.get('field') or
                                        row.get('Column Name') or row_ci.get('column name') or ''
                                    )
                                # Normalize bracketed form like "[none:item_name:nk]" -> "item_name"
                                try:
                                    sval = str(val)
                                    if sval.startswith('[') and sval.endswith(']') and ':' in sval:
                                        inner = sval[1:-1]
                                        parts = inner.split(':')
                                        if len(parts) >= 2:
                                            core = parts[1].strip()
                                            # Only enforce pattern if first/last are typical markers, else still take middle safely
                                            val = core
                                except Exception:
                                    pass
                            # Note: deprecated 'Filtered item' removed from schema; do not backfill it
                            elif ck == 'selection':
                                if _is_blank(val):
                                    val = (row.get('Selection') or row_ci.get('selection') or '')
                            elif ck == 'filter value':
                                if _is_blank(val):
                                    val = (
                                        row.get('Filter Value') or row_ci.get('filter value') or row_ci.get('filtervalue') or
                                        row.get('Values') or row_ci.get('values') or
                                        row.get('Value') or row_ci.get('value') or ''
                                    )
                        # Backward compatibility and explicit handling for Relationships sheet columns
                        if sheet_name == 'Relationships':
                            if (val == '' or val is None) and col == 'Relationships ID':
                                val = row.get('Relationship ID', row.get('id', ''))
                            if (val == '' or val is None) and col == 'Relationship Name':
                                val = row.get('Name', '')
                            # Explicitly populate visible Custom SQL column from hidden keys
                            if col == 'Custom SQL':
                                csq_vis = (
                                    row.get('_Custom SQL Query')
                                    or row.get('Custom SQL')
                                    or row_ci.get('_custom sql query')
                                    or row_ci.get('custom sql')
                                )
                                if csq_vis is not None:
                                    val = csq_vis
                            # Preserve resolved Source/Target table names; only backfill if blank/placeholders
                            if col == 'Source Table':
                                cur = '' if val is None else str(val).strip()
                                if cur == '' or cur.lower() in ('detected', 'n/a', 'na', 'none'):
                                    # Prefer actual table name keys first
                                    fallback = (
                                        row.get('From Table')
                                        or row.get('Table Name')
                                        or row.get('primary_table')
                                        or ''
                                    )
                                    val = fallback
                                    # If still blank, fall back to Custom SQL text
                                    cur2 = '' if val is None else str(val).strip()
                                    if cur2 == '' or cur2.lower() in ('detected', 'n/a', 'na', 'none'):
                                        csq = (
                                            row.get('_Custom SQL Query')
                                            or row.get('Custom SQL')
                                            or row_ci.get('_custom sql query')
                                            or row_ci.get('custom sql')
                                        )
                                        if csq:
                                            val = csq
                            if col == 'Target Table':
                                cur = '' if val is None else str(val).strip()
                                if cur == '' or cur.lower() in ('detected', 'n/a', 'na', 'none'):
                                    fallback = (
                                        row.get('To Table')
                                        or row.get('foreign_table')
                                        or ''
                                    )
                                    val = fallback
                                    cur2 = '' if val is None else str(val).strip()
                                    if cur2 == '' or cur2.lower() in ('detected', 'n/a', 'na', 'none'):
                                        csq = (
                                            row.get('_Custom SQL Query')
                                            or row.get('Custom SQL')
                                            or row_ci.get('_custom sql query')
                                            or row_ci.get('custom sql')
                                        )
                                        if csq:
                                            val = csq
                            if (val == '' or val is None) and col == 'Relationship Type':
                                val = row.get('Type', '')
                        # Backward compatibility for Data Source sheet columns
                        if sheet_name == 'Data Source':
                            # Map caption/name
                            if (val == '' or val is None) and col == 'Data Source Caption':
                                val = (
                                    row.get('Data Source Caption') or
                                    row.get('Data Source Name') or
                                    row.get('Data Source') or
                                    row.get('name') or ''
                                )
                            # Connection type/class
                            if (val == '' or val is None) and col == 'Connection Type':
                                val = row.get('Connection Type') or row.get('class') or row.get('Type') or ''
                            # Standard connection fields
                            if (val == '' or val is None) and col == 'dbname':
                                val = row.get('Database') or row.get('dbname') or ''
                            if (val == '' or val is None) and col == 'schema':
                                val = row.get('Schema') or row.get('schema') or ''
                            if (val == '' or val is None) and col == 'service':
                                val = row.get('Service') or row.get('service') or row.get('service_name') or ''
                            if (val == '' or val is None) and col == 'username':
                                val = row.get('Username') or row.get('username') or ''
                            if (val == '' or val is None) and col == 'warehouse':
                                val = row.get('Warehouse') or row.get('warehouse') or ''
                            if (val == '' or val is None) and col == 'server':
                                val = row.get('Server') or row.get('server') or ''
                            if (val == '' or val is None) and col == 'port':
                                val = row.get('Port') or row.get('port') or ''
                            # Query / Custom SQL
                            if (val == '' or val is None) and col == 'Query':
                                val = row.get('SQL Query') or row.get('Custom SQL') or row.get('Query') or ''
                            # Flags (normalize to Yes/No)
                            if (val == '' or val is None) and col == 'Is Embedded':
                                t = (row.get('Type') or '').lower()
                                val = 'Yes' if t == 'embedded' else ('No' if t else '')
                            if (val == '' or val is None) and col == 'Is Extracted':
                                v = row.get('Is Extract')
                                if v in ('Yes', 'No'):
                                    val = v
                                else:
                                    hv = row.get('has_extract')
                                    if isinstance(hv, bool):
                                        val = 'Yes' if hv else 'No'
                                    else:
                                        val = ''
                            if (val == '' or val is None) and col == 'Extract Location':
                                val = row.get('Extract Location', '')
                            if (val == '' or val is None) and col == 'Last Refreshed':
                                val = row.get('Last Refreshed', '')
                            # Strip file extension from 'Source File'
                            try:
                                if str(col).strip().lower() == 'source file':
                                    s = str(val).strip()
                                    sl = s.lower()
                                    for ext in ('.twb', '.twbx', '.tds', '.tdsx'):
                                        if sl.endswith(ext):
                                            val = s[: -len(ext)]
                                            break
                            except Exception:
                                pass
                            if (val == '' or val is None) and col == 'Extract Size (MB)':
                                val = row.get('Extract Size (MB)', '')
                            if (val == '' or val is None) and col == 'Connection String':
                                val = row.get('Connection String', '')
                            if (val == '' or val is None) and col == 'Authentication Type':
                                val = row.get('authentication') or row.get('Authentication Type') or ''
                            if (val == '' or val is None) and col == 'SSL Required':
                                v = row.get('sslmode') or row.get('SSL Required')
                                if isinstance(v, bool):
                                    val = 'Yes' if v else 'No'
                                else:
                                    val = v or ''
                        # Normalize datasource display values across sheets (except Summary)
                        try:
                            col_lower = str(col).strip().lower()
                            if sheet_name not in ('Summary',):
                                if col_lower in ('data source', 'data source name', 'data source caption'):
                                    val = self._normalize_datasource_display(val, row_ci)
                        except Exception:
                            pass
                        # Final sanitization: remove Unnamed Table values on write and mark row for drop
                        try:
                            col_lower = str(col).strip().lower()
                            if 'table' in col_lower:
                                s = str(val).strip().lower()
                                norm = ''.join(ch for ch in s if ch.isalnum())
                                if norm.startswith('unnamedtable'):
                                    # Always blank the value
                                    val = ''
                                    # Only drop rows for Tables/Columns, never for Relationships
                                    if sheet_name in ('Columns', 'Tables'):
                                        skip_row = True
                        except Exception:
                            pass
                        # Additional cleanup for Sheet Level Filters: convert "[x:middle:y]" -> "middle" for any column
                        try:
                            if sheet_name == 'Sheet Level Filters':
                                sval = str(val).strip()
                                if sval.startswith('[') and sval.endswith(']') and ':' in sval:
                                    inner = sval[1:-1]
                                    parts = inner.split(':')
                                    if len(parts) >= 2:
                                        val = parts[1].strip()
                        except Exception:
                            pass
                        row_data.append(val)
                    if skip_row:
                        # Drop entire row if any table-like column had Unnamed_Table (Tables/Columns only)
                        if sheet_name == 'Relationships':
                            # Safety: should not happen due to guard above, but never drop Relationships
                            pass
                        else:
                            if sheet_name == 'Relationships':
                                _rels_skipped += 1
                            continue
                else:
                    # If sheet structure is unknown, sanitize any 'table' fields and then use the dict values
                    try:
                        cleaned = {}
                        drop_row = False
                        for k, v in row.items():
                            kl = str(k).strip().lower()
                            val = v
                            if 'table' in kl:
                                try:
                                    s = str(v).strip().lower()
                                    norm = ''.join(ch for ch in s if ch.isalnum())
                                    if norm.startswith('unnamedtable'):
                                        drop_row = True
                                        val = ''
                                except Exception:
                                    pass
                            # Drop 'Workbook Name' and strip extensions from 'Source File'
                            if kl == 'workbook name':
                                # skip this key entirely
                                continue
                            if kl == 'source file':
                                try:
                                    s2 = str(val).strip()
                                    sl2 = s2.lower()
                                    for ext in ('.twb', '.twbx', '.tds', '.tdsx'):
                                        if sl2.endswith(ext):
                                            val = s2[: -len(ext)]
                                            break
                                except Exception:
                                    pass
                            cleaned[k] = val
                        if drop_row:
                            continue
                        # For Sheet Level Filters, normalize bracketed patterns in any value
                        if sheet_name == 'Sheet Level Filters':
                            try:
                                for k in list(cleaned.keys()):
                                    sval = str(cleaned[k]).strip()
                                    if sval.startswith('[') and sval.endswith(']') and ':' in sval:
                                        inner = sval[1:-1]
                                        parts = inner.split(':')
                                        if len(parts) >= 2:
                                            cleaned[k] = parts[1]
                            except Exception:
                                pass
                        row_data = list(cleaned.values())
                    except Exception:
                        row_data = list(row.values())
                ws.append(row_data)
                if sheet_name == 'Relationships':
                    _rels_written += 1
            
            # Auto-size columns
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[column_letter].width = min(adjusted_width, 50)  # Cap width at 50
            
            # Emit a concise log for Relationships sheet
            try:
                if sheet_name == 'Relationships' and (_rels_received or _rels_written or _rels_skipped):
                    logging.getLogger(__name__).info(
                        f"Relationships add_data: received={_rels_received}, written={_rels_written}, skipped={_rels_skipped}"
                    )
            except Exception:
                pass
            return True
            
        except Exception as e:
            print(f"Error adding data to sheet '{sheet_name}': {str(e)}")
            import traceback
            traceback.print_exc()
            return False
    
    def save(self, metadata: dict = None, filename: str = None, output_dir: str = None) -> str:
        """
        Save the metadata dict to a multi-sheet Excel file with proper formatting.
        
        Args:
            metadata: Dictionary where keys are sheet names and values are lists of row dicts.
                     If None, saves any data that was added via add_data().
            filename: Base name for the output file (without extension)
            output_dir: Directory where the file should be saved
            
        Returns:
            str: Path to the saved Excel file, or empty string on failure
        """
        try:
            import openpyxl
            from openpyxl.utils import get_column_letter
            from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
            
            # Set up output directory and file path
            output_dir = output_dir or self.output_dir
            os.makedirs(output_dir, exist_ok=True)
            # Stable default filename to allow overwrite on repeat saves
            if filename and filename.strip():
                fname = filename
            else:
                # Default to generic stable name
                fname = "metadata"
            path = os.path.join(output_dir, f"{fname}.xlsx")
            
            # Create a new workbook
            wb = openpyxl.Workbook()
            
            # Remove the default sheet if it exists
            if wb.sheetnames and len(wb.active._cells) == 0:
                wb.remove(wb.active)
            
            # Define styles
            header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True)
            header_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            cell_alignment = Alignment(vertical='top', wrap_text=True)
            
            # Create all expected sheets with headers, even if they're empty
            for sheet_name in self.sheet_structures.keys():
                ws = wb.create_sheet(title=sheet_name)
                headers = self.sheet_structures[sheet_name]
                
                # Add headers
                for col_num, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col_num, value=str(header))
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.border = header_border
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            
            # Build a datasource caption map across all provided rows to resolve plain federated IDs
            try:
                ds_map: dict[str, str] = {}
                import re
                def _extract_attrs(xml_like: str) -> tuple[str|None, str|None]:
                    try:
                        name_match = re.search(r"name\s*=\s*\"([^\"]+)\"", xml_like, flags=re.IGNORECASE)
                        if not name_match:
                            name_match = re.search(r"name\s*=\s*'([^']+)'", xml_like, flags=re.IGNORECASE)
                        cap_match = re.search(r"caption\s*=\s*\"([^\"]+)\"", xml_like, flags=re.IGNORECASE)
                        if not cap_match:
                            cap_match = re.search(r"caption\s*=\s*'([^']+)'", xml_like, flags=re.IGNORECASE)
                        nm = name_match.group(1).strip() if name_match else None
                        cp = cap_match.group(1).strip() if cap_match else None
                        return nm, cp
                    except Exception:
                        return None, None
                if isinstance(metadata, dict):
                    for sh, rows in metadata.items():
                        if not isinstance(rows, list):
                            continue
                        for r in rows:
                            if not isinstance(r, dict):
                                continue
                            # gather candidate raw ids and captions
                            candidates = []
                            for k in ('Data Source', 'Data Source Name', 'Datasource', 'name', 'datasource'):
                                v = r.get(k)
                                if isinstance(v, str) and v.strip():
                                    candidates.append(v.strip())
                                # If dict-shaped, extract potential name/caption
                                if isinstance(v, dict):
                                    nm = v.get('name') or v.get('Name')
                                    cp = v.get('caption') or v.get('Caption')
                                    if isinstance(nm, str) and nm.strip():
                                        candidates.append(nm.strip())
                                    if isinstance(cp, str) and cp.strip():
                                        # Only accept non-federated captions
                                        if not cp.strip().lower().startswith('federated.'):
                                            # prioritize dict-provided caption
                                            pass
                            captions = []
                            for k in (
                                'Data Source Caption', 'Caption',
                                'Data Source Name', 'Datasource', 'Datasource Name', 'Name'
                            ):
                                v = r.get(k)
                                if isinstance(v, str) and v.strip():
                                    sv = v.strip()
                                    # Heuristic: treat as caption if not federated and looks human-readable
                                    if not sv.lower().startswith('federated.'):
                                        captions.append(sv)
                                if isinstance(v, dict):
                                    cp = v.get('caption') or v.get('Caption')
                                    if isinstance(cp, str) and cp.strip() and not cp.strip().lower().startswith('federated.'):
                                        captions.append(cp.strip())
                            # Parse XML-like strings
                            for v in list(candidates):
                                if '<' in v and 'caption' in v.lower():
                                    nm, cp = _extract_attrs(v)
                                    if nm and cp:
                                        candidates.append(nm)
                                        captions.append(cp)
                            # Map any federated.* candidate to any available caption
                            cap_val = None
                            for c in captions:
                                if isinstance(c, str) and c:
                                    cap_val = c
                                    break
                            if cap_val:
                                for c in candidates:
                                    if isinstance(c, str) and c.lower().startswith('federated.'):
                                        ds_map.setdefault(c, cap_val)
                # Stash for normalization during this save()
                self._ds_caption_map = ds_map
            except Exception:
                self._ds_caption_map = {}

            # Process the metadata dictionary if provided
            if metadata is not None and isinstance(metadata, dict):
                # Define legacy-style renames and aliases to maximize population
                legacy_renames_by_sheet = {
                    'Data Source': {
                        'Workbook Name': 'Source File',
                        'Data Source Name': 'Data Source Caption',
                        'Datasource Name': 'Data Source Caption',
                        'Caption': 'Data Source Caption',
                        'Name': 'Data Source Caption',
                        'Datasource': 'Data Source Caption',
                        'Server': 'server',
                        'Database': 'dbname',
                        'Schema': 'schema',
                        'Username': 'username',
                        'Port': 'port',
                        'Service': 'service',
                        'Warehouse': 'warehouse',
                        'class': 'Connection Type',
                        'connectionType': 'Connection Type',
                        'Type': 'Connection Type',
                    },
                    'Tables': {
                        'Workbook Name': 'Source File',
                        'Datasource': 'Data Source Name',
                        'Data Source': 'Data Source Name',
                        'Data Source Caption': 'Data Source Name',
                        'Type': 'Table Type',
                        'Table Type': 'Table Type',
                    },
                    'Columns': {
                        'Workbook Name': 'Source File',
                        'Datasource': 'Data Source Name',
                        'Data Source': 'Data Source Name',
                        'Data Source Caption': 'Data Source Name',
                        'Table': 'From Table',
                        'Table Name': 'From Table',
                        'Column Name': 'Field Name',
                        'Field': 'Field Name',
                        'Data Type': 'Field Type',
                        'Role': 'Measure/Attribute',
                        'Calculation': 'formula',
                        'Formula': 'formula',
                    },
                    'Worksheets': {
                        'Workbook Name': 'Source File',
                        'Name': 'Worksheet Name',
                        'Sheet Name': 'Worksheet Name',
                        'Type': 'Visual type',
                        'Visual Type': 'Visual type',
                        'Is Dashboard': 'Dashboard',
                    },
                    'Sheet Level Filters': {
                        'Workbook Name': 'Source File',
                        'Worksheet': 'Worksheet Name',
                        'Sheet': 'Worksheet Name',
                        # Do not collapse Selection/Filter Value into Filtered item; keep distinct
                        'Values': 'Filter Value',
                        'Value': 'Filter Value',
                    },
                    'Source Level Filters': {
                        'Workbook Name': 'Source File',
                        'Data Source': 'Data Source Name',
                        'Filter Name': 'Filter',
                        'Field': 'Field Name',
                        'Filter Value': 'Filter Value',
                        'Values': 'Filter Value',
                        'Value': 'Filter Value',
                    },
                    'Relationships': {
                        'Relationship ID': 'Relationships ID',
                        'id': 'Relationships ID',
                        'Name': 'Relationship Name',
                        'Relationship Name': 'Relationship Name',
                        'From Table': 'Source Table',
                        'primary_table': 'Source Table',
                        'Table Name': 'Source Table',
                        'Table': 'Source Table',
                        'To Table': 'Target Table',
                        'foreign_table': 'Target Table',
                        'Join Type': 'Join Type',
                        'Cardinality': 'Cardinality',
                        'Type': 'Relationship Type',
                        'Relationship Type': 'Relationship Type',
                        '_Custom SQL Query': 'Custom SQL',
                        'Custom SQL Query': 'Custom SQL',
                        'SQL Query': 'Custom SQL',
                    },
                }
                legacy_aliases_by_sheet = {
                    'Tables': {
                        'Data Source Name': ['Data Source', 'Datasource', 'DataSource', 'Data Source Caption'],
                        'Table Name': ['From Table', 'Table'],
                    },
                    'Columns': {
                        'From Table': ['Table', 'Table Name'],
                        'formula': ['Formula', 'Calculation', 'Calculated Field'],
                    },
                    'Worksheets': {
                        'Visual type': ['Visual Type'],
                        'Worksheet Name': ['Sheet Name'],
                    },
                    'Sheet Level Filters': {
                        'Worksheet Name': ['Worksheet', 'Sheet'],
                        'Field Name': ['Field', 'Column'],
                        'Selection': ['Selected', 'Selection State'],
                        'Filter Value': ['Values', 'Value', 'Selection'],
                    },
                    'Source Level Filters': {
                        'Data Source': ['Data Source Name', 'Datasource'],
                        'Filter Name': ['Filter'],
                        'Field': ['Field Name'],
                        'Filter Value': ['Values', 'Value'],
                        'Filter Type': ['Type'],
                        'Filter Class': ['Class']
                    },
                }
                for sheet_name, rows in metadata.items():
                    if not isinstance(rows, list) or not rows:
                        continue
                        
                    try:
                        # Get the worksheet (should exist from above)
                        if sheet_name in wb.sheetnames:
                            ws = wb[sheet_name]
                            start_row = 2  # Start after the header row
                            
                            # Get the expected headers for this sheet
                            expected_headers = self.sheet_structures.get(sheet_name, [])
                            
                            # Special handling for Summary metrics -> single legacy row
                            if sheet_name == 'Summary' and rows and isinstance(rows[0], dict) and 'Metric' in rows[0]:
                                metric_map = {}
                                for r in rows:
                                    if isinstance(r, dict):
                                        k = str(r.get('Metric', '')).strip()
                                        if k:
                                            metric_map[k] = r.get('Value', 'N/A')
                                # Fallback: if Sets missing/zero, derive from other sheets in metadata
                                try:
                                    import re
                                    def _to_int_safe(v):
                                        try:
                                            iv = int(str(v))
                                            return iv
                                        except Exception:
                                            return 0
                                    sets_val = _to_int_safe(metric_map.get('Sets', 0))
                                    derived_sets = 0
                                    # 1) From Columns sheet
                                    try:
                                        cols_rows = metadata.get('Columns') or []
                                        if isinstance(cols_rows, list) and cols_rows:
                                            cnt = 0
                                            for rr in cols_rows:
                                                if not isinstance(rr, dict):
                                                    continue
                                                ft = rr.get('Field Type') or rr.get('Type') or ''
                                                if isinstance(ft, str) and ft.strip().lower() == 'set':
                                                    cnt += 1
                                            derived_sets = max(derived_sets, cnt)
                                    except Exception:
                                        pass
                                    # 2) From Sheet Level Filters by scanning for set tokens
                                    try:
                                        slf_rows = metadata.get('Sheet Level Filters') or []
                                        if isinstance(slf_rows, list) and slf_rows:
                                            token_re = re.compile(r"\[([^\]]*?set:[^\]]+)\]", flags=re.IGNORECASE)
                                            seen = set()
                                            for rr in slf_rows:
                                                if not isinstance(rr, dict):
                                                    continue
                                                for vv in rr.values():
                                                    if isinstance(vv, str):
                                                        for m in token_re.finditer(vv):
                                                            tok = m.group(1)
                                                            base = tok.split('set:', 1)[0].strip() or tok.strip()
                                                            if base:
                                                                seen.add(base.lower())
                                            if seen:
                                                derived_sets = max(derived_sets, len(seen))
                                    except Exception:
                                        pass
                                    if derived_sets > sets_val:
                                        metric_map['Sets'] = derived_sets
                                except Exception:
                                    pass
                                # Normalize Type -> File Type: map DATASOURCE/tds->TDS, WORKBOOK/twb->TWB
                                type_val = str(metric_map.get('Type', 'WORKBOOK')).strip().lower()
                                if type_val in ('datasource', 'tds', 'data source'):
                                    type_out = 'TDS'
                                elif type_val in ('workbook', 'twb'):
                                    type_out = 'TWB'
                                else:
                                    # Infer from Name extension if possible
                                    name_val = str(metric_map.get('Name', '')).strip().lower()
                                    if name_val.endswith(('.tds', '.tdsx')):
                                        type_out = 'TDS'
                                    elif name_val.endswith(('.twb', '.twbx')):
                                        type_out = 'TWB'
                                    else:
                                        type_out = 'TWB'

                                legacy_row = [
                                    metric_map.get('Name', 'N/A'),
                                    type_out,
                                    metric_map.get('Data Sources', metric_map.get('Data sources', 'N/A')),
                                    metric_map.get('Tables', 'N/A'),
                                    metric_map.get('Custom SQL', 'N/A'),
                                    metric_map.get('Initial SQL', 'N/A'),
                                    metric_map.get('Dashboards', 'N/A'),
                                    metric_map.get('Worksheets', metric_map.get('Sheets', 'N/A')),
                                    metric_map.get('Columns', metric_map.get('Total Columns', 'N/A')),
                                    metric_map.get('Parameters', 'N/A'),
                                    metric_map.get('Filters', 'N/A'),
                                    metric_map.get('Total', metric_map.get('Calculations', 'N/A')),
                                    metric_map.get('LOD', metric_map.get('LOD Calculations', 'N/A')),
                                    metric_map.get('Groups', 'N/A'),
                                    metric_map.get('Sets', 'N/A'),
                                ]
                                ws.append(legacy_row)
                            else:
                                # Write data rows with robust mapping for synonyms
                                for row in rows:
                                    if not isinstance(row, dict):
                                        continue
                                    row_ci = { (k.strip().lower() if isinstance(k, str) else k): v for k, v in row.items() }
                                    # Sheet-specific row filters before mapping
                                    # 1) Data Source: exclude Connection Type 'Unknown'
                                    if sheet_name == 'Data Source':
                                        ct_val = (
                                            row.get('Connection Type')
                                            or row_ci.get('connection type')
                                            or (row.get('connection', {}) or {}).get('class')
                                        )
                                        if isinstance(ct_val, str) and ct_val.strip().lower() in ('unknown', 'unkown'):
                                            continue
                                    # 2) Tables: include only Table Type in {'table','text'}
                                    if sheet_name == 'Tables':
                                        tt_val = (
                                            row.get('Table Type')
                                            or row.get('Type')
                                            or row_ci.get('table type')
                                            or row_ci.get('type')
                                        )
                                        if isinstance(tt_val, str):
                                            if tt_val.strip().lower() not in ('table', 'text'):
                                                continue
                                        elif tt_val is not None and tt_val != '':
                                            # Non-string unexpected type; skip to be safe
                                            continue
                                    row_data = []
                                    drop_row = False
                                    for header in expected_headers:
                                        # Skip 'Workbook Name' column entirely
                                        if str(header).strip().lower() == 'workbook name':
                                            continue
                                        value = row.get(header, '')
                                        # Global backward compatibility: map 'Workbook Name' -> 'Source File'
                                        if (value == '' or value is None) and header == 'Source File':
                                            value = row.get('Workbook Name') or row_ci.get('workbook name')
                                        # Normalize File Type to TWB/TDS using source filename if available
                                        if header == 'File Type':
                                            src_name = (
                                                row.get('Source File')
                                                or row.get('Workbook Name')
                                                or row_ci.get('source file')
                                                or row_ci.get('workbook name')
                                            )
                                            ft_raw = row.get('File Type') or row_ci.get('file type') or value
                                            ft_norm = None
                                            if isinstance(src_name, str):
                                                s = src_name.strip().lower()
                                                if s.endswith(('.twb', '.twbx')):
                                                    ft_norm = 'TWB'
                                                elif s.endswith(('.tds', '.tdsx')):
                                                    ft_norm = 'TDS'
                                            if not ft_norm and isinstance(ft_raw, str):
                                                r = ft_raw.strip().lower()
                                                if r in ('twb', 'twbx', 'workbook'):
                                                    ft_norm = 'TWB'
                                                elif r in ('tds', 'tdsx', 'datasource', 'data source'):
                                                    ft_norm = 'TDS'
                                            if ft_norm:
                                                value = ft_norm
                                        # Clean Field Name pattern for Sheet Level Filters: "[x:middle:y]" -> "middle"
                                        try:
                                            if sheet_name == 'Sheet Level Filters':
                                                h_lower2 = str(header).strip().lower()
                                                if 'field name' in h_lower2:
                                                    s2 = str(value).strip()
                                                    if s2.startswith('[') and s2.endswith(']') and ':' in s2:
                                                        inner2 = s2[1:-1]
                                                        parts2 = inner2.split(':')
                                                        if len(parts2) >= 2:
                                                            value = parts2[1]
                                        except Exception:
                                            pass
                                        # Pre-mapping sanitization to prevent Unnamed Table on save path
                                        try:
                                            h_lower = str(header).strip().lower()
                                            if 'table' in h_lower and sheet_name in ('Columns', 'Tables'):
                                                s = str(value).strip().lower()
                                                norm = ''.join(ch for ch in s if ch.isalnum())
                                                if norm.startswith('unnamedtable'):
                                                    value = ''
                                                    drop_row = True
                                            elif 'table' in h_lower and sheet_name == 'Relationships':
                                                # Do not drop Relationships rows due to 'Unnamed Table';
                                                # preserve the row to surface available metadata.
                                                s = str(value).strip().lower()
                                                norm = ''.join(ch for ch in s if ch.isalnum())
                                                if norm.startswith('unnamedtable'):
                                                    value = ''
                                        except Exception:
                                            pass
                                        # Strip extension from Source File value
                                        try:
                                            if str(header).strip().lower() == 'source file':
                                                s4 = str(value).strip()
                                                sl4 = s4.lower()
                                                for ext in ('.twb', '.twbx', '.tds', '.tdsx'):
                                                    if sl4.endswith(ext):
                                                        value = s4[: -len(ext)]
                                                        break
                                        except Exception:
                                            pass
                                        # For Relationships, pre-adjust key columns before direct match to avoid
                                        # overwriting resolved table names and to surface Custom SQL properly
                                        try:
                                            if sheet_name == 'Relationships':
                                                hk2 = str(header).strip().lower()
                                                if hk2 in ('source table', 'target table'):
                                                    curv = '' if value is None else str(value).strip()
                                                    if curv == '' or curv.lower() in ('detected', 'n/a', 'na', 'none'):
                                                        # Prefer actual table keys if present
                                                        if hk2 == 'source table':
                                                            for k in ['From Table', 'Table Name', 'primary_table', 'Table']:
                                                                kv = row.get(k) or row_ci.get(str(k).lower())
                                                                if kv:
                                                                    value = kv
                                                                    break
                                                        else:
                                                            for k in ['To Table', 'foreign_table']:
                                                                kv = row.get(k) or row_ci.get(str(k).lower())
                                                                if kv:
                                                                    value = kv
                                                                    break
                                                        # If still blank/placeholder, fall back to Custom SQL text
                                                        curv2 = '' if value is None else str(value).strip()
                                                        if curv2 == '' or curv2.lower() in ('detected', 'n/a', 'na', 'none'):
                                                            csq0 = (
                                                                row.get('_Custom SQL Query')
                                                                or row.get('Custom SQL')
                                                                or row_ci.get('_custom sql query')
                                                                or row_ci.get('custom sql')
                                                            )
                                                            if csq0:
                                                                value = csq0
                                                elif hk2 == 'custom sql':
                                                    csq1 = (
                                                        row.get('_Custom SQL Query')
                                                        or row.get('Custom SQL')
                                                        or row_ci.get('_custom sql query')
                                                        or row_ci.get('custom sql')
                                                    )
                                                    if csq1 is not None:
                                                        value = csq1
                                        except Exception:
                                            pass
                                        # Direct CI match
                                        if header in row:
                                            row_data.append(value)
                                            continue
                                        if (value == '' or value is None):
                                            hk = header.strip().lower()
                                            if hk in row_ci:
                                                value = row_ci[hk]
                                        # Map via aliases
                                        if (value == '' or value is None):
                                            alias_map = legacy_aliases_by_sheet.get(sheet_name, {})
                                            for alias in alias_map.get(header, []):
                                                if alias in row:
                                                    value = row[alias]
                                                    break
                                                ak = alias.strip().lower()
                                                if ak in row_ci:
                                                    value = row_ci[ak]
                                                    break
                                        # Map via renames
                                        if (value == '' or value is None):
                                            for src_key, legacy_key in legacy_renames_by_sheet.get(sheet_name, {}).items():
                                                if legacy_key == header:
                                                    if src_key in row:
                                                        value = row[src_key]
                                                        break
                                                    sk = src_key.strip().lower()
                                                    if sk in row_ci:
                                                        value = row_ci[sk]
                                                        break
                                        # Extra logic for Relationships
                                        if sheet_name == 'Relationships':
                                            hk = header.strip().lower()
                                            # Explicitly populate visible Custom SQL column from hidden keys
                                            if hk == 'custom sql':
                                                csq = (
                                                    row.get('_Custom SQL Query')
                                                    or row.get('Custom SQL')
                                                    or row_ci.get('_custom sql query')
                                                    or row_ci.get('custom sql')
                                                )
                                                if csq is not None:
                                                    value = csq
                                            # Preserve resolved Source/Target tables; only backfill if empty/placeholders
                                            elif hk == 'source table':
                                                cur = '' if value is None else str(value).strip()
                                                if cur == '' or cur.lower() in ('detected', 'n/a', 'na', 'none'):
                                                    # Prefer actual table names if available
                                                    for k in ['From Table', 'Table Name', 'primary_table', 'Table']:
                                                        kv = row.get(k) or row_ci.get(str(k).lower())
                                                        if kv:
                                                            value = kv
                                                            break
                                                    # If still blank, fall back to Custom SQL text
                                                    if (value == '' or value is None):
                                                        csq = (
                                                            row.get('_Custom SQL Query')
                                                            or row.get('Custom SQL')
                                                            or row_ci.get('_custom sql query')
                                                            or row_ci.get('custom sql')
                                                        )
                                                        if csq:
                                                            value = csq
                                            elif hk == 'target table':
                                                cur = '' if value is None else str(value).strip()
                                                if cur == '' or cur.lower() in ('detected', 'n/a', 'na', 'none'):
                                                    for k in ['To Table', 'foreign_table']:
                                                        kv = row.get(k) or row_ci.get(str(k).lower())
                                                        if kv:
                                                            value = kv
                                                            break
                                                    if (value == '' or value is None):
                                                        csq = (
                                                            row.get('_Custom SQL Query')
                                                            or row.get('Custom SQL')
                                                            or row_ci.get('_custom sql query')
                                                            or row_ci.get('custom sql')
                                                        )
                                                        if csq:
                                                            value = csq
                                        # Extra logic for Data Source nested connection
                                        if sheet_name == 'Data Source':
                                            conn = row.get('connection') if isinstance(row.get('connection'), dict) else {}
                                            hk = header.strip().lower()
                                            if (value == '' or value is None) and isinstance(conn, dict):
                                                if hk in ('dbname', 'database', 'db name', 'db'):
                                                    value = conn.get('dbname') or conn.get('database')
                                                elif hk in ('schema',):
                                                    value = conn.get('schema')
                                                elif hk in ('service', 'sid', 'service name'):
                                                    value = conn.get('service') or conn.get('sid') or conn.get('service_name')
                                                elif hk in ('username', 'user name', 'login'):
                                                    value = conn.get('username') or conn.get('user')
                                                elif hk in ('warehouse', 'wh'):
                                                    value = conn.get('warehouse') or conn.get('wh')
                                                elif hk in ('server', 'host'):
                                                    value = conn.get('server') or conn.get('host')
                                                elif hk in ('port', 'tcp port'):
                                                    value = conn.get('port') or conn.get('tcp port')
                                            if (value == '' or value is None) and header == 'Data Source Caption':
                                                value = row.get('Datasource Name') or row.get('Data Source Name') or row.get('name')

                                        # Extra logic for Source Level Filters: synthesize 'Range'
                                        if sheet_name == 'Source Level Filters':
                                            hk = header.strip().lower()
                                            if hk == 'range' and (value == '' or value is None):
                                                rs = row.get('Range Start') or row_ci.get('range start')
                                                re_ = row.get('Range End') or row_ci.get('range end')
                                                if rs is not None or re_ is not None:
                                                    value = f"{'' if rs is None else rs} to {'' if re_ is None else re_}"

                                        # Fuzzy fallbacks for filter sheets if aliases didn't resolve
                                        if (value == '' or value is None) and sheet_name == 'Sheet Level Filters':
                                            hk = header.strip().lower()
                                            if hk == 'field name':
                                                for k, v in row.items():
                                                    ks = str(k).strip().lower()
                                                    if any(s in ks for s in ['field', 'column']):
                                                        if v not in (None, ''):
                                                            value = v
                                                            break
                                        if (value == '' or value is None) and sheet_name == 'Source Level Filters':
                                            hk = header.strip().lower()
                                            if hk == 'filter name':
                                                for k, v in row.items():
                                                    ks = str(k).strip().lower()
                                                    if 'filter' in ks and 'name' in ks:
                                                        if v not in (None, ''):
                                                            value = v
                                                            break
                                                # fallback: any 'filter'
                                                if value in ('', None):
                                                    for k, v in row.items():
                                                        ks = str(k).strip().lower()
                                                        if ks == 'filter' or (ks.startswith('filter') and 'type' not in ks):
                                                            if v not in (None, ''):
                                                                value = v
                                                                break
                                            elif hk == 'filter type':
                                                for k, v in row.items():
                                                    ks = str(k).strip().lower()
                                                    if ks == 'type' or 'filter type' in ks:
                                                        if v not in (None, ''):
                                                            value = v
                                                            break
                                            elif hk == 'field':
                                                for k, v in row.items():
                                                    ks = str(k).strip().lower()
                                                    if ks == 'field name' or ks == 'field' or 'field' in ks:
                                                        if v not in (None, ''):
                                                            value = v
                                                            break
                                            elif hk == 'range':
                                                # attempt to build from any start/end-like keys
                                                rs = None; re_ = None
                                                for k, v in row.items():
                                                    ks = str(k).strip().lower()
                                                    if 'range start' in ks or ks.endswith('start'):
                                                        rs = v if v not in (None, '') else rs
                                                    if 'range end' in ks or ks.endswith('end'):
                                                        re_ = v if v not in (None, '') else re_
                                                if rs is not None or re_ is not None:
                                                    value = f"{'' if rs is None else rs} to {'' if re_ is None else re_}"

                                        # Normalize datasource display across workbook save path as well
                                        try:
                                            hk_norm = str(header).strip().lower()
                                            if sheet_name not in ('Summary',) and hk_norm in ('data source', 'data source name', 'data source caption'):
                                                value = self._normalize_datasource_display(value, row_ci)
                                        except Exception:
                                            pass

                                        if value is not None and not isinstance(value, (str, int, float, bool)):
                                            value = str(value)
                                        row_data.append('' if value is None else value)
                                    if row_data:
                                        ws.append(row_data)
                            
                            # Auto-size columns after adding all data
                            for column in ws.columns:
                                max_length = 0
                                column_letter = column[0].column_letter
                                for cell in column:
                                    try:
                                        if len(str(cell.value)) > max_length:
                                            max_length = len(str(cell.value))
                                    except:
                                        pass
                                adjusted_width = (max_length + 2) * 1.2
                                ws.column_dimensions[column_letter].width = min(adjusted_width, 50)  # Cap width at 50
                    except Exception as e:
                        print(f"Error processing sheet '{sheet_name}': {str(e)}")
                        import traceback
                        traceback.print_exc()
                        continue
            
            # Auto-size columns for all sheets
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if cell.value and len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = (max_length + 2) * 1.2
                    ws.column_dimensions[column_letter].width = min(adjusted_width, 50)  # Cap at 50 chars
            
            # Ensure the directory exists
            os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
            
            # Save the workbook
            wb.save(path)
            
            # Verify the file was created
            if not os.path.exists(path):
                raise FileNotFoundError(f"Failed to create Excel file at {path}")
                
            print(f"Successfully saved Excel file with {len(wb.sheetnames)} sheets: {path}")
            return os.path.abspath(path)
            
        except Exception as e:
            error_msg = f"Error saving Excel file to {path}: {str(e)}"
            print(error_msg)
            import traceback
            traceback.print_exc()
            raise RuntimeError(error_msg) from e


def save_metadata_to_excel(metadata: dict, output_path: str = None, object_type: str = None) -> str:
    """
    Unified utility function for all Tableau metadata Excel exports.
    
    Args:
        metadata: dict mapping sheet names to lists of row dicts.
        output_path: Optional full path (directory or file). If directory, auto-name file.
        object_type: Optional string for naming (Workbook, Data Source, Combined, etc.)
        
    Returns:
        str: Path to the generated Excel file.
    """
    try:
        import os
        from datetime import datetime
        
        # Set up output directory and filename
        output_dir = None
        fname = None
        
        if output_path:
            if output_path.endswith('.xlsx'):
                output_dir = os.path.dirname(output_path)
                fname = os.path.splitext(os.path.basename(output_path))[0]
            else:
                output_dir = output_path
                
        if not fname:
            # Use stable filename to allow overwriting on repeated exports
            base = (object_type or 'metadata')
            # Normalize common object types to consistent prefixes
            norm = base.strip().lower()
            if norm in ('workbook', 'workbooks'):
                base = 'workbook_metadata'
            elif norm in ('datasource', 'data source', 'published datasource', 'datasources'):
                base = 'datasource_metadata'
            elif norm in ('combined', 'all'):
                base = 'combined_metadata'
            else:
                base = f"{norm}_metadata" if norm else 'metadata'
            fname = base
        
        # Create the generator and save the file
        generator = MetadataExcelGenerator(output_dir)
        result_path = generator.save(metadata, filename=fname, output_dir=output_dir)
        
        # Apply additional formatting if needed
        if result_path and os.path.exists(result_path):
            try:
                # Add any post-processing here (e.g., data validation, conditional formatting)
                pass
            except Exception as e:
                print(f"Warning: Could not apply post-processing to {result_path}: {str(e)}")
        
        return result_path
        
    except Exception as e:
        error_msg = f"Error in save_metadata_to_excel: {str(e)}"
        print(error_msg)
        import traceback
        print(traceback.format_exc())
        return ""

    """Class to generate Excel files with structure matching _metadata.xlsx for Tableau metadata."""
    
    def __init__(self, output_dir: str = None):
        """Initialize the Excel generator.
        
        Args:
            output_dir: Directory where the Excel file will be saved. If None, a default will be used.
        """
        self.output_dir = output_dir or os.path.join(os.path.dirname(os.path.dirname(__file__)), 'output')
        self.writer = None
        self.workbook = None
        
        # Define the global legacy structure used across all exports
        self.sheet_structures = {
            'Summary': [
                'Source File', 'File Type', 'Data sources', 'Tables', 'Custom SQL',
                'Initial SQL', 'Dashboards', 'Sheets', 'Total Columns', 'Parameters',
                'Filters', 'Calculations', 'LOD Calculations', 'Groups', 'Sets'
            ],
            'Data Source': [
                'Source File', 'File Type', 'Data Source Caption', 'Connection Type',
                'dbname', 'schema', 'service', 'username', 'warehouse', 'server', 'port'
            ],
            'Tables': [
                'Source File', 'File Type', 'Data Source Name', 'Table Name', 'Table Type'
            ],
            'Relationships': [
                'Source File', 'Workbook Name', 'File Type',
                'Relationship ID', 'Relationship Name', 'Source Table', 'Target Table',
                'Cardinality', 'Source column', 'Target column', 'Operation'
            ],
            'Worksheets': [
                'Source File', 'File Type', 'Worksheet Name', 'Used Column', 'Visual type', 'Dashboard'
            ],
            'Columns': [
                'Source File','File Type','Data Source Name','From Table','Field Name','Field Type','Measure/Attribute','formula'
            ],
            'Sheet Level Filters': [
                'Source File', 'File Type', 'Worksheet Name', 'Field Name', 'Selection', 'Filter Value'
            ],
            'Source Level Filters': [
                'Source File', 'File Type', 'Data Source', 'Filter Name',
                'Field', 'Filter Type', 'Filter Value'
            ]
        }
        
        # Define styles
        self.header_fill = PatternFill(start_color='FFD9D9D9', end_color='FFD9D9D9', fill_type='solid')
        self.header_font = Font(bold=True)
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
    
    def _get_output_path(self, prefix: str = 'metadata') -> str:
        """Generate output file path with timestamp.
        
        Args:
            prefix: Prefix for the output filename
            
        Returns:
            str: Full path to the output file
        """
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"{prefix}_{timestamp}.xlsx"
        return os.path.join(self.output_dir, filename)
    
    def _create_workbook(self) -> None:
        """Create a new Excel workbook with all required sheets."""
        # Create output directory if it doesn't exist
        os.makedirs(self.output_dir, exist_ok=True)
        
        # Create a new workbook and remove the default sheet
        self.workbook = openpyxl.Workbook()
        self.workbook.remove(self.workbook.active)
        
        # Create all sheets with headers
        for sheet_name, columns in self.sheet_structures.items():
            self._add_sheet_with_headers(sheet_name, columns)
    
    def _add_sheet_with_headers(self, sheet_name: str, columns: List[str]) -> None:
        """Add a new sheet with formatted headers.
        
        Args:
            sheet_name: Name of the sheet to add
            columns: List of column headers
        """
        if not self.workbook:
            raise RuntimeError("Workbook not initialized. Call _create_workbook() first.")
        
        # Create the sheet
        ws = self.workbook.create_sheet(title=sheet_name)
        
        # Add headers with formatting (skip 'Workbook Name')
        filtered_columns = [c for c in columns if str(c).strip().lower() != 'workbook name']
        for col_num, column in enumerate(filtered_columns, 1):
            cell = ws.cell(row=1, column=col_num, value=column)
            cell.font = self.header_font
            cell.fill = self.header_fill
            cell.border = self.border
            
            # Set column width
            column_letter = get_column_letter(col_num)
            ws.column_dimensions[column_letter].width = max(15, len(column) * 1.2)
    
    def add_data(self, sheet_name: str, data: List[Dict[str, Any]]) -> bool:
        """Add data to a specific sheet.
        
        Args:
            sheet_name: Name of the target sheet
            data: List of dictionaries containing the data to add
            
        Returns:
            bool: True if data was added successfully, False otherwise
        """
        if not self.workbook:
            self._create_workbook()
        
        if sheet_name not in self.workbook.sheetnames:
            print(f"Warning: Sheet '{sheet_name}' does not exist. Creating it with default columns.")
            self._add_sheet_with_headers(sheet_name, data[0].keys() if data else [])
        
        ws = self.workbook[sheet_name]
        
        try:
            # Get the headers from the first row
            headers = [cell.value for cell in ws[1]]
            
            # Add data rows
            for row_data in data:
                row = []
                drop_row = False
                for header in headers:
                    # Skip 'Workbook Name' column entirely
                    if str(header).strip().lower() == 'workbook name':
                        continue
                    # Use empty string if the column doesn't exist in the data
                    val = row_data.get(header, '')
                    try:
                        h_lower = str(header).strip().lower()
                        if 'table' in h_lower and sheet_name in ('Columns', 'Tables', 'Relationships'):
                            s = str(val).strip().lower()
                            norm = ''.join(ch for ch in s if ch.isalnum())
                            if norm.startswith('unnamedtable'):
                                val = ''
                                drop_row = True
                        # Clean bracketed pattern in Sheet Level Filters for any column: "[x:middle:y]" -> middle
                        if sheet_name == 'Sheet Level Filters':
                            sval = str(val).strip()
                            if sval.startswith('[') and sval.endswith(']') and ':' in sval:
                                inner = sval[1:-1]
                                parts = inner.split(':')
                                if len(parts) >= 2:
                                    val = parts[1]
                        # Strip extension from Source File
                        if h_lower == 'source file':
                            try:
                                s3 = str(val).strip()
                                sl3 = s3.lower()
                                for ext in ('.twb', '.twbx', '.tds', '.tdsx'):
                                    if sl3.endswith(ext):
                                        val = s3[: -len(ext)]
                                        break
                            except Exception:
                                pass
                    except Exception:
                        pass
                    row.append(val)
                if drop_row:
                    continue
                ws.append(row)
            
            # Apply formatting to new rows
            for row in ws.iter_rows(min_row=ws.max_row - len(data) + 1, max_row=ws.max_row):
                for cell in row:
                    cell.border = self.border
            
            return True
            
        except Exception as e:
            print(f"Error adding data to sheet '{sheet_name}': {str(e)}")
            return False
    
    def has_data(self) -> bool:
        """Return True if the workbook exists and at least one sheet has data rows."""
        try:
            if not hasattr(self, 'workbook') or self.workbook is None:
                return False
            for ws in getattr(self.workbook, 'worksheets', []):
                # Header occupies row 1; check for at least one data row
                if getattr(ws, 'max_row', 0) and ws.max_row > 1:
                    return True
            return False
        except Exception:
            return False

    def get_sheets(self) -> List[str]:
        """Return the list of sheet names currently in the workbook (or empty)."""
        try:
            if not hasattr(self, 'workbook') or self.workbook is None:
                return []
            return [ws.title for ws in getattr(self.workbook, 'worksheets', [])]
        except Exception:
            return []
    
    def save(self, filename: str = None) -> str:
        """Save the workbook to a file.
        
        Args:
            filename: Custom filename (optional). If not provided, a default will be generated.
            
        Returns:
            str: Path to the saved file
        """
        if not self.workbook:
            print("No data to save. Workbook is empty.")
            return ""
        
        output_path = filename or self._get_output_path()
        
        try:
            # Check if we have any sheets to save
            if not hasattr(self.workbook, 'sheetnames') or not self.workbook.sheetnames:
                print("No sheets to save in the workbook")
                return ""
                
            # If only the default sheet exists and it's empty, remove it
            if len(self.workbook.sheetnames) == 1 and len(self.workbook.active._cells) == 0:
                self.workbook.remove(self.workbook.active)
                if not self.workbook.sheetnames:
                    print("No data to save")
                    return ""
            
            try:
                # Ensure the output directory exists
                output_dir = os.path.dirname(os.path.abspath(output_path))
                os.makedirs(output_dir, exist_ok=True)
                
                # Save the workbook
                self.workbook.save(output_path)
                print(f"Successfully saved workbook to {output_path}")
                return output_path
            except Exception as e:
                print(f"Error saving workbook: {str(e)}")
                import traceback
                traceback.print_exc()
                return ""
        except Exception as e:
            print(f"Error saving workbook: {str(e)}")
            import traceback
            traceback.print_exc()
            return ""


def generate_metadata_excel(metadata: Dict[str, List[Dict[str, Any]]], 
                          output_path: str = None) -> str:
    """
    Generate a standardized Excel file with Tableau metadata.
    
    This function creates an Excel file with multiple sheets, each containing
    specific metadata about Tableau workbooks, data sources, or other components.
    
    Args:
        metadata: Dictionary where keys are sheet names and values are lists of 
                 dictionaries containing the data for each sheet. Each dictionary
                 should have keys matching the column names defined in the 
                 MetadataExcelGenerator class.
        output_path: Full path where the Excel file should be saved. If a directory
                   is provided, a filename will be generated automatically.
                   
    Returns:
        str: Path to the generated Excel file, or empty string on failure.
        
    Example:
        metadata = {
            'Summary': [
                {'Source File': 'workbook1.twb', 'File Type': 'Workbook', ...},
                ...
            ],
            'Data Source': [
                {'Workbook Name': 'workbook1.twb', 'Data Source Caption': 'DS1', ...},
                ...
            ],
            ...
        }
        output_path = generate_metadata_excel(metadata, 'output/metadata.xlsx')
    """
    try:
        # Initialize the Excel generator
        generator = MetadataExcelGenerator()
        
        # Create the output directory if it doesn't exist
        if output_path and not os.path.exists(os.path.dirname(output_path)):
            os.makedirs(os.path.dirname(output_path), exist_ok=True)
        
        # Save the metadata to Excel
        result_path = generator.save(metadata, 
                                  filename=os.path.basename(output_path) if output_path else None,
                                  output_dir=os.path.dirname(output_path) if output_path else None)
        
        if not result_path:
            print("Error: Failed to generate Excel file")
            return ""
            
        print(f"Successfully generated Excel file: {result_path}")
        return result_path
        
    except Exception as e:
        error_msg = f"Error in generate_metadata_excel: {str(e)}"
        print(error_msg)
        import traceback
        print(traceback.format_exc())
        return ""


# Example usage
if __name__ == "__main__":
    # Sample data for demonstration
    sample_metadata = {
        'Summary': [
            {
                'Workbook Name': 'Sample Workbook',
                'File Type': 'TWBX',
                'Sheet Name': 'Sample Sheet',
                'Dashboard Name': 'Sample Dashboard',
                'Data Source Name': 'Sample Data Source',
                'Created Date': '2025-01-01',
                'Last Updated Date': '2025-01-15',
                'Owner': 'John Doe',
                'Project': 'Sample Project',
                'View Count': 100,
                'Has Extracts': 'Yes',
                'Has Live Connections': 'No'
            }
        ],
        'Data Source': [
            {
                'Data Source Name': 'Sample Data Source',
                'Connection Type': 'SQL Server',
                'Server': 'sample-server.database.windows.net',
                'Database': 'SampleDB',
                'Schema': 'dbo',
                'Is Embedded': 'No',
                'Is Published Separately': 'Yes'
            }
        ]
    }
    
    # Generate the Excel file
    output_file = generate_metadata_excel(sample_metadata)
    print(f"Generated Excel file: {output_file}")
