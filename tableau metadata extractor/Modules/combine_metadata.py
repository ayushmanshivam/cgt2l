"""
Combine Metadata Module (active)

Provides functions to combine multiple extracted metadata Excel files into a
single workbook. This is a cleaned, non-archived implementation intended for
use by the Streamlit UI and CLI.
"""
from __future__ import annotations

import os
import re
from typing import Optional, Dict, List

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font


def _log(status_container, msg: str, level: str = "info") -> None:
    if status_container is None:
        print(f"[{level.upper()}] {msg}")
        return
    # Streamlit-friendly logging
    try:
        if level == "error":
            status_container.error(msg)
        elif level == "warning":
            status_container.warning(msg)
        else:
            status_container.info(msg)
    except Exception:
        # Fallback to print if status_container is not a Streamlit container
        print(f"[{level.upper()}] {msg}")


def _list_excel_files(directory: str) -> List[str]:
    if not os.path.isdir(directory):
        return []
    files = [
        os.path.join(directory, f)
        for f in os.listdir(directory)
        if (f.endswith((".xlsx", ".xls")) and not f.startswith("~$"))
    ]
    return sorted(files)


def _safe_read_all_sheets(xlsx_path: str) -> Dict[str, pd.DataFrame]:
    """Read all sheets from a workbook into {sheet_name: DataFrame}.
    On error, returns an empty dict for that file instead of raising.
    """
    try:
        xl = pd.ExcelFile(xlsx_path)
        out: Dict[str, pd.DataFrame] = {}
        for sheet in xl.sheet_names:
            try:
                df = pd.read_excel(xl, sheet_name=sheet)
                out[sheet] = df
            except Exception:
                # Skip bad sheets, continue reading others
                continue
        return out
    except Exception:
        return {}


def _normalize_tds_source(name: str) -> str:
    """Normalize a datasource 'Source File' to a canonical .tds name.
    Handles values like 'Groups.tds.tdsx' -> 'Groups.tds', 'Groups.tds' -> 'Groups.tds',
    and arbitrary strings by stripping extensions and appending .tds.
    """
    try:
        s = str(name).strip()
        if not s:
            return 'N/A'
        base = os.path.basename(s)
        # Remove one extension
        base_no_ext = os.path.splitext(base)[0]
        # If the remaining base still ends with .tds (from double extension), trim it
        if base_no_ext.lower().endswith('.tds'):
            base_no_ext = base_no_ext[:-4]
        return f"{base_no_ext}.tds"
    except Exception:
        return str(name)


def _auto_format_openpyxl(path: str) -> None:
    """Apply minimal formatting: bold headers, gray fill, freeze panes, filters, and
    reasonable column widths."""
    try:
        wb = load_workbook(path)
        header_fill = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
        header_font = Font(bold=True)
        for ws in wb.worksheets:
            if ws.max_row >= 1:
                for cell in ws[1]:
                    cell.font = header_font
                    cell.fill = header_fill
                ws.freeze_panes = "A2"
                try:
                    if ws.max_column >= 1:
                        ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=ws.max_column).coordinate}"
                except Exception:
                    pass
            # Auto width
            for column in ws.columns:
                max_len = 10
                col_letter = column[0].column_letter
                for c in column:
                    val = c.value
                    if val is None:
                        continue
                    try:
                        l = len(str(val))
                        if l > max_len:
                            max_len = l
                    except Exception:
                        continue
                ws.column_dimensions[col_letter].width = max(10, min((max_len + 2) * 1.2, 50))
        # SAFEGUARD: Ensure at least one visible sheet
        try:
            if wb.worksheets:
                any_visible = any(getattr(ws, 'sheet_state', 'visible') == 'visible' for ws in wb.worksheets)
                if not any_visible:
                    wb.worksheets[0].sheet_state = 'visible'
        except Exception:
            pass
        wb.save(path)
    except Exception:
        # Non-fatal formatting errors should not block file creation
        pass


def combine_enhanced_metadata(directory: str, outname: str, status_container=None) -> Optional[str]:
    """Combine enhanced workbook/datasource metadata files into a single Excel.

    This function aggregates sheets across all metadata workbooks in the
    directory, adds a 'Source File' column, and writes a combined workbook.
    """
    try:
        files = _list_excel_files(directory)
        if not files:
            _log(status_container, f"No Excel files found in {directory}", "warning")
            return None

        _log(status_container, f"Found {len(files)} metadata files to combine")

        # Legacy sheet order and column schemas (aligned with tableau_metadata_extractor.py)
        legacy_order = [
            'Summary', 'Data Source', 'Tables', 'Columns',
            'Relationships', 'Worksheets', 'Sheet Level Filters', 'Data source level filters'
        ]
        legacy_columns: Dict[str, List[str]] = {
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
                'Source File', 'File Type', 'Data Source', 'Filter Name', 'Field', 'Filter Type', 'Filter Value',
                'Filter Class'
            ],
        }

        # Gather all sheets across files (standardizing names)
        sheets: Dict[str, List[pd.DataFrame]] = {name: [] for name in legacy_order}
        for path in files:
            source_name = os.path.splitext(os.path.basename(path))[0].replace("_metadata", "")
            # Build a per-file datasource caption map across sheets
            file_ds_map: Dict[str, str] = {}
            def _scan_df_for_ds_pairs(df_scan):
                try:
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
                    if df_scan is None or df_scan.empty:
                        return
                    # Iterate over likely columns to source names/captions
                    cols = [c for c in df_scan.columns]
                    for c in cols:
                        ser = df_scan[c]
                        if ser is None:
                            continue
                        for v in ser.tolist():
                            # XML-like strings
                            if isinstance(v, str) and '<' in v and 'caption' in v.lower():
                                nm, cp = _extract_attrs(v)
                                if isinstance(nm, str) and isinstance(cp, str) and nm.lower().startswith('federated.') and not cp.lower().startswith('federated.'):
                                    file_ds_map.setdefault(nm, cp)
                            # dict-shaped cells are rare here, but handle generically
                            if isinstance(v, dict):
                                nm = v.get('name') or v.get('Name')
                                cp = v.get('caption') or v.get('Caption')
                                if isinstance(nm, str) and isinstance(cp, str) and nm.lower().startswith('federated.') and not cp.lower().startswith('federated.'):
                                    file_ds_map.setdefault(nm.strip(), cp.strip())
                except Exception:
                    pass
            # First pass: scan all sheets once to populate file_ds_map
            all_sheets = _safe_read_all_sheets(path)
            for _sn, _df in all_sheets.items():
                _scan_df_for_ds_pairs(_df)
            for sheet_name, df in all_sheets.items():
                if df is None or df.empty:
                    continue
                df = df.copy()
                # Normalize source identifier and ensure workbook name is set
                # Prefer 'Source File' (align with extractor). If only 'Source_File' exists, rename it.
                if "Source File" not in df.columns and "Source_File" in df.columns:
                    df.rename(columns={"Source_File": "Source File"}, inplace=True)
                if "Source File" not in df.columns:
                    df["Source File"] = source_name
                # Preserve 'Source File' exactly as in the original extractor outputs for enhanced combine
                # Ensure 'Workbook Name' is populated where needed (derive from 'Source File')
                # Do not inject 'Workbook Name' into combined outputs (removed by requirement)
                # Preserve original 'File Type' from the source files; do not override here
                # If 'Source File' appears without an extension, append based on per-row File Type
                try:
                    if 'File Type' in df.columns and 'Source File' in df.columns:
                        def _ensure_ext(name: object, ftype: object) -> str:
                            n = str(name) if name is not None else ''
                            t = str(ftype).strip().lower() if ftype is not None else ''
                            base, ext = os.path.splitext(n)
                            # ext could be '' if missing; guard against dot-only
                            if not base:
                                return n
                            if ext.lower() in ('.twb', '.twbx', '.tds', '.tdsx'):
                                return n
                            if t in ('twb', 'twbx', 'workbook'):
                                return base + '.twb'
                            if t in ('tds', 'tdsx', 'datasource', 'data source'):
                                return base + '.tds'
                            return n
                        df['Source File'] = [
                            _ensure_ext(n, f)
                            for n, f in zip(df['Source File'].tolist(), df['File Type'].tolist())
                        ]
                except Exception:
                    pass
                # Per-sheet normalization of columns to ensure expected headers have data
                try:
                    sn = sheet_name.strip()
                    sn_lower = sn.lower()
                    # Build a case-insensitive, space/underscore-insensitive column lookup
                    def _keyize(s: str) -> str:
                        s2 = str(s).strip().lower()
                        return s2.replace(' ', '').replace('_', '')
                    col_lookup = {}
                    for c in df.columns:
                        col_lookup[str(c).strip().lower()] = c
                        col_lookup[_keyize(c)] = c
                    def col(name: str) -> str:
                        return col_lookup.get(name.strip().lower()) or col_lookup.get(_keyize(name))
                    # Helper to normalize datasource display to caption
                    def _normalize_ds(value: object) -> object:
                        try:
                            s = '' if value is None else str(value)
                            # Prefer caption in XML-like tag
                            if '<' in s and 'caption' in s.lower():
                                m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE)
                                if not m:
                                    m = re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                                if m:
                                    out = m.group(1).strip()
                                    low = out.lower()
                                    if low.endswith('.tds'):
                                        return out[:-4]
                                    if low.endswith('.tdsx'):
                                        return out[:-5]
                                    return out
                            # If it's a federated id, try per-file map
                            sv = s.strip()
                            if isinstance(sv, str) and sv.lower().startswith('federated.') and file_ds_map:
                                cap = file_ds_map.get(sv)
                                if isinstance(cap, str) and cap.strip():
                                    out = cap.strip()
                                    low = out.lower()
                                    if low.endswith('.tds'):
                                        return out[:-4]
                                    if low.endswith('.tdsx'):
                                        return out[:-5]
                                    return out
                            # Otherwise return string as-is
                            low = sv.lower()
                            if low.endswith('.tds'):
                                return sv[:-4]
                            if low.endswith('.tdsx'):
                                return sv[:-5]
                            return sv
                        except Exception:
                            return value
                    # Helper: determine blank cells including placeholders
                    def is_blank(series):
                        if series is None:
                            return None
                        s = series.astype(str).str.strip().str.lower()
                        return s.isin(['', 'na', 'n/a', 'none', 'null', 'nan'])
                    # Datasource caption normalization across key sheets
                    if sn in ('Tables', 'Columns', 'Data source level filters', 'Data Source'):
                        # Try to normalize a few likely columns if they exist
                        for cand in ['Data Source Name', 'Data Source', 'Datasource', 'Data Source Caption']:
                            real = col(cand)
                            if real in df.columns:
                                try:
                                    df[real] = df[real].apply(_normalize_ds)
                                except Exception:
                                    pass
                    # Sheet Level Filters: populate expected columns (without deprecated 'Filtered item')
                    if sn_lower == 'sheet level filters':
                        # Worksheet Name
                        if 'Worksheet Name' not in df.columns:
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Worksheet Name'] = df[alt_real]
                                    break
                        else:
                            # If present but empty, backfill from alternates
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    mask = is_blank(df['Worksheet Name'])
                                    df['Worksheet Name'] = df['Worksheet Name'].where(~mask, df[alt_real])
                                    break
                        # Field Name
                        fld_real = col('Field') or 'Field'
                        if 'Field Name' not in df.columns and fld_real in df.columns:
                            df['Field Name'] = df[fld_real]
                        elif 'Field Name' in df.columns and fld_real in df.columns:
                            mask = is_blank(df['Field Name'])
                            df['Field Name'] = df['Field Name'].where(~mask, df[fld_real])
                        # Ensure Selection exists
                        if 'Selection' not in df.columns:
                            fv_src = col('Filter Value') or col('FilterValue') or 'Filter Value'
                            if fv_src in df.columns:
                                df['Selection'] = df[fv_src]
                            else:
                                df['Selection'] = 'N/A'
                        else:
                            # If present but empty, backfill from Filter Value
                            fv_src = col('Filter Value') or col('FilterValue') or 'Filter Value'
                            if fv_src in df.columns:
                                mask = is_blank(df['Selection'])
                                df['Selection'] = df['Selection'].where(~mask, df[fv_src])
                        # Ensure Filter Value exists
                        if (col('Filter Value') or col('FilterValue') or 'Filter Value') not in df.columns:
                            # try to source from common alternates
                            for alt in ['Values', 'Value', 'Selection']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Filter Value'] = df[alt_real]
                                    break

                    # Data source level filters: populate expected columns
                    if sn == 'Data source level filters':
                        if 'Filter Name' not in df.columns and 'Filter' in df.columns:
                            df['Filter Name'] = df['Filter']
                        if 'Filter Type' not in df.columns:
                            # Try 'Type' first
                            if 'Type' in df.columns:
                                df['Filter Type'] = df['Type']
                        if 'Field' not in df.columns and 'Field Name' in df.columns:
                            df['Field'] = df['Field Name']
                        # Ensure Filter Class exists
                        if 'Filter Class' not in df.columns:
                            for alt in ['Class', 'Filter class', 'FilterClass']:
                                if alt in df.columns:
                                    df['Filter Class'] = df[alt]
                                    break
                            if 'Filter Class' not in df.columns:
                                df['Filter Class'] = 'N/A'
                    # Tables: replace 'Custom SQL Query' names using SQL text when available
                    if sn == 'Tables':
                        try:
                            import re
                            def _extract_table_from_sql_text(s: str) -> str:
                                try:
                                    if not isinstance(s, str):
                                        return ''
                                    text = re.sub(r"\s+", " ", s.strip())
                                    m = re.search(r"\bfrom\s+([^\s,\)]+)", text, flags=re.IGNORECASE)
                                    if not m:
                                        return ''
                                    token = m.group(1)
                                    token = token.replace('[','').replace(']','').replace('`','').replace('"','')
                                    return token
                                except Exception:
                                    return ''
                            sql_col = None
                            for c in ['SQL','Custom SQL','Query','Raw SQL','custom_sql','sql','query']:
                                if c in df.columns:
                                    sql_col = c; break
                            if sql_col is not None and 'Table Name' in df.columns:
                                tname = df['Table Name'].astype(str).str.strip().str.lower()
                                is_custom_name = tname.isin(['custom sql query','custom sql','customsql']) | (tname == '')
                                if 'Table Type' in df.columns:
                                    is_custom_name = is_custom_name | df['Table Type'].astype(str).str.lower().str.contains('custom')
                                try:
                                    extr = df[sql_col].apply(_extract_table_from_sql_text)
                                    mask_valid = is_custom_name & extr.astype(str).str.strip().ne('')
                                    df['Table Name'] = df['Table Name'].where(~mask_valid, extr)
                                except Exception:
                                    pass

                        except Exception:
                            # Safeguard: any failure in table-name normalization shouldn't break combining
                            pass

                    # Standardize sheet name and append to sheets map
                    s_raw = sheet_name.strip()
                    s_key = s_raw.lower().replace('_', ' ').replace('-', ' ')
                    while '  ' in s_key:
                        s_key = s_key.replace('  ', ' ')
                    name_map = {
                        'summary': 'Summary',
                        'data source': 'Data Source',
                        'data sources': 'Data Source',
                        'tables': 'Tables',
                        'columns': 'Columns',
                        'relationships': 'Relationships',
                        'worksheets': 'Worksheets',
                        'worksheet': 'Worksheets',
                        'sheet level filters': 'Sheet Level Filters',
                        'sheet filters': 'Sheet Level Filters',
                        'filters (sheet level)': 'Sheet Level Filters',
                        'worksheet filters': 'Sheet Level Filters',
                        'sheet filters (level)': 'Sheet Level Filters',
                        'source level filters': 'Data source level filters',
                        'datasource level filters': 'Data source level filters',
                        'data source filters': 'Data source level filters',
                        'source filters': 'Data source level filters',
                    }
                    normalized = name_map.get(s_key, s_raw)
                    if normalized in sheets:
                        sheets[normalized].append(df)
                    else:
                        # Log and skip truly unknown sheets
                        _log(status_container, f"Skipping unrecognized sheet '{sheet_name}' from {source_name}", "warning")
                except Exception:
                    # Per-sheet normalization is best-effort; continue on errors
                    pass

        if not any(sheets.values()):
            _log(status_container, "No valid data found in any of the files.", "error")
            return None

        os.makedirs(os.path.dirname(outname) or ".", exist_ok=True)

        # Helper to build accurate Summary per source
        def _build_combined_summary(sheets_map: Dict[str, List[pd.DataFrame]], expected_cols: List[str]) -> pd.DataFrame:
            # Concatenate each sheet once
            ds_df = pd.concat(sheets_map.get('Data Source', []), ignore_index=True) if sheets_map.get('Data Source') else pd.DataFrame(columns=['Source File'])
            tbl_df = pd.concat(sheets_map.get('Tables', []), ignore_index=True) if sheets_map.get('Tables') else pd.DataFrame(columns=['Source File', 'Table Type'])
            col_df = pd.concat(sheets_map.get('Columns', []), ignore_index=True) if sheets_map.get('Columns') else pd.DataFrame(columns=['Source File'])
            wks_df = pd.concat(sheets_map.get('Worksheets', []), ignore_index=True) if sheets_map.get('Worksheets') else pd.DataFrame(columns=['Source File'])
            slf_df = pd.concat(sheets_map.get('Sheet Level Filters', []), ignore_index=True) if sheets_map.get('Sheet Level Filters') else pd.DataFrame(columns=['Source File'])
            srcf_df = pd.concat(sheets_map.get('Data source level filters', []), ignore_index=True) if sheets_map.get('Data source level filters') else pd.DataFrame(columns=['Source File'])
            # Define Relationships sheet (was missing previously)
            rel_df = pd.concat(sheets_map.get('Relationships', []), ignore_index=True) if sheets_map.get('Relationships') else pd.DataFrame(columns=['Source File'])
            # Optional: try to reuse existing Summary to fill non-derivable fields
            sum_df = pd.concat(sheets_map.get('Summary', []), ignore_index=True) if sheets_map.get('Summary') else pd.DataFrame()

            # Normalize column names
            def norm_cols(df: pd.DataFrame) -> pd.DataFrame:
                if df is None or df.empty:
                    return df
                df = df.copy()
                df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]
                return df
            ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, sum_df = map(norm_cols, [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, sum_df])

            # Determine all sources present (preserve as-is; do not normalize to .tds here)
            all_sources = pd.Series(dtype=str)
            for d in [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df]:
                if not d.empty and 'Source File' in d.columns:
                    all_sources = pd.concat([all_sources, d['Source File'].astype(str)], ignore_index=True)
            if sum_df is not None and not sum_df.empty and 'Source File' in sum_df.columns:
                all_sources = pd.concat([all_sources, sum_df['Source File'].astype(str)], ignore_index=True)
            # Remove any sources containing .tds.tdsx to avoid duplicates like name.tds and name.tds.tdsx
            if not all_sources.empty:
                try:
                    all_sources = all_sources[~all_sources.str.lower().str.contains('.tds.tdsx')]
                except Exception:
                    pass
            all_sources = sorted(all_sources.dropna().unique().tolist())

            rows: List[Dict[str, object]] = []
            for src in all_sources:
                # Slices per source
                ds_s = ds_df[ds_df.get('Source File', '') == src] if not ds_df.empty else pd.DataFrame()
                tbl_s = tbl_df[tbl_df.get('Source File', '') == src] if not tbl_df.empty else pd.DataFrame()
                col_s = col_df[col_df.get('Source File', '') == src] if not col_df.empty else pd.DataFrame()
                wks_s = wks_df[wks_df.get('Source File', '') == src] if not wks_df.empty else pd.DataFrame()
                slf_s = slf_df[slf_df.get('Source File', '') == src] if not slf_df.empty else pd.DataFrame()
                srcf_s = srcf_df[srcf_df.get('Source File', '') == src] if not srcf_df.empty else pd.DataFrame()
                sum_s = sum_df[sum_df.get('Source File', '') == src] if not sum_df.empty else pd.DataFrame()

                # Counts
                data_sources_cnt = int(len(ds_s)) if not ds_s.empty else 0
                tables_cnt = int(len(tbl_s)) if not tbl_s.empty else 0
                total_columns_cnt = int(len(col_s)) if not col_s.empty else 0

                # Fallback for Total Columns: if Columns slice is empty use Summary's 'Total Columns' for this source
                if total_columns_cnt == 0 and not sum_s.empty:
                    for c in ['Total Columns', 'Columns Total', 'Columns', 'Fields']:
                        if c in sum_s.columns:
                            try:
                                val = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                                if val > total_columns_cnt:
                                    total_columns_cnt = val
                                break
                            except Exception:
                                pass

                # Custom SQL count:
                # - Tables: any 'Table Type' that contains 'custom sql'
                custom_sql_from_tables = 0
                if not tbl_s.empty:
                    tt = tbl_s.get('Table Type')
                    if tt is not None:
                        tts = tt.astype(str).str.lower()
                        custom_sql_from_tables = int(tts.str.contains('custom sql|text').sum())
                    # Additional heuristic: Table Name textual signals
                    tn = tbl_s.get('Table Name')
                    if tn is not None:
                        tn_low = tn.astype(str).str.strip().str.lower()
                        signals = tn_low.isin(['custom sql query','custom sql']) | tn_low.eq('')
                        try:
                            custom_sql_from_tables = max(custom_sql_from_tables, int(signals.sum()))
                        except Exception:
                            pass
                custom_sql_from_ds = 0
                if not ds_s.empty:
                    hcs = ds_s.get('Has Custom SQL')
                    if hcs is not None:
                        custom_sql_from_ds = int((hcs.astype(str).str.lower() == 'yes').sum())
                    # Some writers may have 'Custom SQL Count'
                    csc = ds_s.get('Custom SQL Count')
                    if csc is not None:
                        try:
                            custom_sql_from_ds = max(custom_sql_from_ds, int(pd.to_numeric(csc, errors='coerce').fillna(0).sum()))
                        except Exception:
                            pass
                # Relationships-based signals:
                # - Relationship Type contains 'custom sql'
                # - Explicit 'Custom SQL' column has non-empty text
                # - Fallback: Source/Target Table looks like SQL (SELECT/WITH)
                custom_sql_from_rel = 0
                if 'rel_df' in locals() and not rel_df.empty:
                    rel_s = rel_df[rel_df.get('Source File', '') == src]
                    if not rel_s.empty:
                        hits = pd.Series(False, index=rel_s.index)
                        if 'Relationship Type' in rel_s.columns:
                            rt = rel_s['Relationship Type'].astype(str).str.lower()
                            hits = hits | rt.str.contains('custom sql')
                        if 'Custom SQL' in rel_s.columns:
                            cs = rel_s['Custom SQL'].astype(str).str.strip()
                            hits = hits | cs.replace({'nan': ''}).ne('')
                        def looks_sql(s: pd.Series) -> pd.Series:
                            sv = s.astype(str).str.lower()
                            return sv.str.contains(r"\bselect\b|\bwith\b", regex=True)
                        if 'Source Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Source Table'])
                        if 'Target Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Target Table'])
                        custom_sql_from_rel = int(hits.sum())
                # Treat Custom SQL presence as a boolean per source to avoid duplicate counting
                custom_sql_cnt = 1 if (custom_sql_from_tables > 0 or custom_sql_from_ds > 0 or custom_sql_from_rel > 0) else 0

                # Fallback to Summary's own metric if present; take the max to avoid undercounting
                if not sum_s.empty:
                    for c in ['Custom SQL', 'CustomSQL', 'Custom_Sql', 'Custom SQL Queries']:
                        if c in sum_s.columns:
                            try:
                                val = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                                custom_sql_cnt = max(custom_sql_cnt, val)
                            except Exception:
                                pass

                # Initial SQL count: try Summary column; otherwise zero
                initial_sql_cnt = 0
                if not sum_s.empty:
                    init_col = None
                    for c in ['Initial SQL', 'InitialSQL', 'Initial_Sql']:
                        if c in sum_s.columns:
                            init_col = c
                            break
                    if init_col:
                        try:
                            initial_sql_cnt = int(pd.to_numeric(sum_s[init_col], errors='coerce').fillna(0).max())
                        except Exception:
                            pass

                # Dashboards / Sheets
                dashboards_cnt = 0
                sheets_cnt = 0
                if not wks_s.empty:
                    # Dashboard by explicit flag or visual type
                    dash_col = wks_s.get('Dashboard')
                    vt_col = wks_s.get('Visual type')
                    if dash_col is not None:
                        dashboards_cnt = int((dash_col.astype(str).str.lower().isin(['yes', 'true', '1'])).sum())
                    elif vt_col is not None:
                        dashboards_cnt = int((vt_col.astype(str).str.lower() == 'dashboard').sum())
                    # Sheets: count rows that are not dashboards
                    if vt_col is not None:
                        sheets_cnt = int((vt_col.astype(str).str.lower() != 'dashboard').sum())
                    else:
                        sheets_cnt = int(len(wks_s))

                # Filters count from both filter sheets
                filters_cnt = int((0 if slf_s.empty else len(slf_s)) + (0 if srcf_s.empty else len(srcf_s)))

                # Total Calculations, LOD, Groups, Sets: prefer Summary if present
                def pick_from_summary(col_name: str, default_val: int = 0) -> int:
                    if not sum_s.empty and col_name in sum_s.columns:
                        try:
                            return int(pd.to_numeric(sum_s[col_name], errors='coerce').fillna(0).max())
                        except Exception:
                            return default_val
                    return default_val
                calculations_cnt = pick_from_summary('Calculations', 0)
                lod_cnt = pick_from_summary('LOD Calculations', 0)
                parameters_cnt = pick_from_summary('Parameters', 0)
                groups_cnt = pick_from_summary('Groups', 0)
                sets_cnt = pick_from_summary('Sets', 0)

                # Heuristic backfill for Sets/Groups if missing in Summary: derive from Columns sheet
                try:
                    if (sets_cnt == 0) and not col_s.empty:
                        ft = col_s.get('Field Type')
                        if ft is not None:
                            sets_cnt = int(ft.astype(str).str.strip().str.lower().eq('set').sum())
                    if (groups_cnt == 0) and not col_s.empty:
                        ft = col_s.get('Field Type')
                        if ft is not None:
                            groups_cnt = int(ft.astype(str).str.strip().str.lower().eq('group').sum())
                except Exception:
                    pass

                # Secondary backfill for Sets when still zero: scan Sheet Level Filters text for set tokens
                try:
                    if (sets_cnt == 0) and not slf_s.empty:
                        import re
                        set_token = re.compile(r"\[([^\]]*?set:[^\]]+)\]", flags=re.IGNORECASE)
                        seen = set()
                        for c in slf_s.columns:
                            ser = slf_s[c]
                            if ser is None:
                                continue
                            for val in ser.astype(str).tolist():
                                if not isinstance(val, str) or not val:
                                    continue
                                for m in set_token.finditer(val):
                                    token = m.group(1)
                                    base = token.split('set:', 1)[0].strip() or token.strip()
                                    if base:
                                        seen.add(base.lower())
                        if seen:
                            sets_cnt = max(sets_cnt, len(seen))
                except Exception:
                    pass

                # File Type: prefer TWB if any candidate indicates workbook; else TDS; else mode
                file_type = 'WORKBOOK'
                candidates: List[str] = []
                for d in [ds_s, tbl_s, col_s, wks_s, sum_s]:
                    if not d.empty and 'File Type' in d.columns:
                        candidates += d['File Type'].dropna().astype(str).tolist()
                if candidates:
                    c_low = [str(c).strip().lower() for c in candidates]
                    if any(c in ('twb', 'twbx', 'workbook') for c in c_low):
                        file_type = 'TWB'
                    elif any(c in ('tds', 'tdsx', 'datasource', 'data source') for c in c_low):
                        file_type = 'TDS'
                    else:
                        try:
                            file_type = str(pd.Series(candidates).mode().iat[0]).upper()
                        except Exception:
                            file_type = 'WORKBOOK'

                rows.append({
                    'Source File': src,
                    'File Type': file_type,
                    'Data sources': data_sources_cnt,
                    'Tables': tables_cnt,
                    'Custom SQL': custom_sql_cnt,
                    'Initial SQL': initial_sql_cnt,
                    'Dashboards': dashboards_cnt,
                    'Sheets': sheets_cnt,
                    'Total Columns': total_columns_cnt,
                    'Parameters': parameters_cnt,
                    'Filters': filters_cnt,
                    'Calculations': calculations_cnt,
                    'LOD Calculations': lod_cnt,
                    'Groups': groups_cnt,
                    'Sets': sets_cnt,
                })

            out = pd.DataFrame(rows)
            # Ensure all expected columns exist and order them
            for col in expected_cols:
                if col not in out.columns:
                    out[col] = 0 if col not in ('Source File', 'File Type') else 'N/A'
            out = out[[c for c in expected_cols if c in out.columns]]
            return out

        # Build Columns-based lookup to infer table names when SQL text is absent
        columns_lookup = None
        try:
            cols_list = sheets.get('Columns', [])
            if cols_list:
                cols_all = pd.concat(cols_list, ignore_index=True)
                cols_all = cols_all.copy()
                cols_all.columns = [c.strip() if isinstance(c, str) else c for c in cols_all.columns]
                # Normalize key columns
                if 'Source File' not in cols_all.columns and 'Source_File' in cols_all.columns:
                    cols_all.rename(columns={'Source_File': 'Source File'}, inplace=True)
                # Derive From Table if missing from Field Name like schema.table.column
                if 'From Table' not in cols_all.columns:
                    cols_all['From Table'] = ' '
                if 'Field Name' in cols_all.columns:
                    fn = cols_all['Field Name'].astype(str)
                    # Extract first two dot-separated tokens as schema.table when present
                    parts = fn.str.split('.')
                    try:
                        inferred = parts.apply(lambda p: '.'.join([t for t in p if t][:2]) if isinstance(p, list) and len([t for t in p if t]) >= 2 else '')
                        cols_all['From Table'] = cols_all['From Table'].where(cols_all['From Table'].astype(str).str.strip() != '', inferred)
                    except Exception:
                        pass
                # Build mode per (Source File, Data Source Name) then fallback to per (Source File)
                key_cols = [c for c in ['Source File','Data Source Name'] if c in cols_all.columns]
                if key_cols:
                    grp = cols_all.groupby(key_cols)['From Table'].agg(lambda s: s.dropna().astype(str).replace('', pd.NA).mode().iat[0] if not s.dropna().astype(str).replace('', pd.NA).empty else '')
                    columns_lookup = grp.reset_index().rename(columns={'From Table':'__inferred_table'})
                else:
                    grp = cols_all.groupby('Source File')['From Table'].agg(lambda s: s.dropna().astype(str).replace('', pd.NA).mode().iat[0] if not s.dropna().astype(str).replace('', pd.NA).empty else '')
                    columns_lookup = grp.reset_index().rename(columns={'From Table':'__inferred_table'})
        except Exception:
            columns_lookup = None

        with pd.ExcelWriter(outname, engine="openpyxl") as writer:
            for sheet_name in legacy_order:
                dfs = sheets.get(sheet_name, [])
                expected = legacy_columns.get(sheet_name, [])
                if not dfs:
                    # For Summary, still write empty frame with headers
                    pd.DataFrame(columns=expected).to_excel(writer, index=False, sheet_name=sheet_name[:31])
                    continue
                if sheet_name == 'Summary':
                    combined = _build_combined_summary(sheets, expected)
                else:
                    combined = pd.concat(dfs, ignore_index=True)
                # Final backfill for Sheet Level Filters at combined level
                if sheet_name.lower() == 'sheet level filters' and not combined.empty:
                    # Define blank mask helper for combined frame
                    def _is_blank_col(name: str):
                        if name not in combined.columns:
                            return None
                        s = combined[name].astype(str).str.strip().str.lower()
                        return s.isin(['', 'na', 'n/a', 'none', 'null', 'nan'])
                    def _bf(to_col: str, from_cols: list):
                        if to_col in combined.columns:
                            for src in from_cols:
                                if src in combined.columns:
                                    mask = _is_blank_col(to_col)
                                    if mask is not None:
                                        combined[to_col] = combined[to_col].where(~mask, combined[src])
                        elif any(src in combined.columns for src in from_cols):
                            # Create it from the first available source
                            for src in from_cols:
                                if src in combined.columns:
                                    combined[to_col] = combined[src]
                                    break
                    _bf('Worksheet Name', ['Worksheet', 'Sheet'])
                    _bf('Field Name', ['Field'])
                    _bf('Selection', ['Filter Value', 'FilterValue', 'Values', 'Value'])
                    _bf('Filter Value', ['Selection', 'Values', 'Value'])
                # Clean columns
                combined.columns = [c.strip() if isinstance(c, str) else c for c in combined.columns]
                # Final backfill for Sheet Level Filters at combined level
                if sheet_name.lower() == 'sheet level filters' and not combined.empty:
                    def _bf(to_col: str, from_cols: list):
                        if to_col in combined.columns:
                            for src in from_cols:
                                if src in combined.columns:
                                    combined[to_col] = combined[to_col].where(
                                        combined[to_col].notna() & (combined[to_col].astype(str).str.strip() != ''),
                                        combined[src]
                                    )
                        elif any(src in combined.columns for src in from_cols):
                            for src in from_cols:
                                if src in combined.columns:
                                    combined[to_col] = combined[src]
                                    break
                    _bf('Worksheet Name', ['Worksheet', 'Sheet'])
                    _bf('Field Name', ['Field'])
                    _bf('Selection', ['Filter Value', 'Values', 'Value'])
                    _bf('Filter Value', ['Selection', 'Values', 'Value'])
                # Remove '.tds.tdsx' duplicates: drop any rows whose Source File contains '.tds.tdsx'
                if 'Source File' in combined.columns:
                    try:
                        sf = combined['Source File'].astype(str)
                        mask = ~sf.str.lower().str.contains('.tds.tdsx')
                        combined = combined[mask]
                    except Exception:
                        pass
                # For Tables: use Columns-based lookup to replace Custom SQL placeholders when SQL text absent
                if sheet_name == 'Tables' and columns_lookup is not None:
                    try:
                        # Merge by keys available
                        keys = [k for k in ['Source File','Data Source Name'] if k in combined.columns and k in columns_lookup.columns]
                        if keys:
                            combined = combined.merge(columns_lookup, on=keys, how='left')
                        else:
                            combined = combined.merge(columns_lookup, on='Source File', how='left')
                        # Identify rows to replace
                        tname = combined['Table Name'].astype(str).str.strip().str.lower() if 'Table Name' in combined.columns else pd.Series([], dtype=str)
                        custom_like = tname.isin(['custom sql query','custom sql','']) if not tname.empty else pd.Series([False]*len(combined))
                        if 'Table Type' in combined.columns:
                            custom_like = custom_like | combined['Table Type'].astype(str).str.lower().str.contains('custom|text')
                        if '__inferred_table' in combined.columns:
                            combined['Table Name'] = combined.apply(
                                lambda r: r['__inferred_table'] if custom_like.loc[r.name] and isinstance(r.get('__inferred_table', ''), str) and str(r['__inferred_table']).strip() else r.get('Table Name'),
                                axis=1
                            )
                            combined.drop(columns=['__inferred_table'], inplace=True, errors='ignore')
                    except Exception:
                        pass
                # Ensure expected columns exist
                for col in expected:
                    if col not in combined.columns:
                        combined[col] = "N/A"
                # Remove 'Workbook Name' column if present (per new requirement)
                try:
                    if 'Workbook Name' in combined.columns:
                        combined = combined.drop(columns=['Workbook Name'])
                except Exception:
                    pass

                # Order: exact legacy expected order (sans 'Workbook Name'), then rest
                expected_wo = [c for c in expected if c != 'Workbook Name']
                ordered = [c for c in expected_wo if c in combined.columns]
                ordered += [c for c in combined.columns if c not in ordered]
                combined = combined[ordered]

                # Strip extension from 'Source File'
                try:
                    if 'Source File' in combined.columns:
                        def _strip_ext(v):
                            try:
                                s = str(v).strip()
                                sl = s.lower()
                                for ext in ('.twb', '.twbx', '.tds', '.tdsx'):
                                    if sl.endswith(ext):
                                        return s[: -len(ext)]
                                return v
                            except Exception:
                                return v
                        combined['Source File'] = combined['Source File'].apply(_strip_ext)
                except Exception:
                    pass

                # Normalize Field Name for Sheet Level Filters: '[none:item_name:nk]' -> 'item_name'
                try:
                    if sheet_name == 'Sheet Level Filters' and 'Field Name' in combined.columns:
                        def _clean_field_name(v):
                            try:
                                s = str(v).strip()
                                if s.startswith('[') and s.endswith(']') and ':' in s:
                                    inner = s[1:-1]
                                    parts = inner.split(':')
                                    if len(parts) >= 2:
                                        return parts[1]
                                return v
                            except Exception:
                                return v
                        combined['Field Name'] = combined['Field Name'].apply(_clean_field_name)
                except Exception:
                    pass

                # Deduplicate Columns sheet by (Source File, Data Source Name, normalized From Table, Field Name)
                try:
                    if sheet_name == 'Columns' and not combined.empty:
                        # Filter to only real columns/calculations/core fields
                        try:
                            allowed_types = set([
                                'string','text','varchar','char','nchar','nvarchar','clob',
                                'integer','int','bigint','smallint','tinyint','number','numeric','decimal','float','double','real',
                                'date','datetime','timestamp','time',
                                'boolean','bool',
                                'geography','geospatial','geometry','spatial'
                            ])
                            core_fields_allow = set(['measure names','measure values','number of records'])
                            # Use 'Field Type' or fallback to 'Data Type'
                            if 'Field Type' in combined.columns:
                                ftype = combined['Field Type'].astype(str).str.strip().str.lower()
                            elif 'Data Type' in combined.columns:
                                ftype = combined['Data Type'].astype(str).str.strip().str.lower()
                            else:
                                ftype = pd.Series(['']*len(combined))
                            fname = combined['Field Name'].astype(str).str.strip().str.lower() if 'Field Name' in combined.columns else pd.Series(['']*len(combined))
                            # Accept either 'formula' or 'Formula'
                            if 'formula' in combined.columns:
                                has_calc = combined['formula'].astype(str).str.strip().ne('')
                            elif 'Formula' in combined.columns:
                                has_calc = combined['Formula'].astype(str).str.strip().ne('')
                            else:
                                has_calc = pd.Series([False]*len(combined))
                            keep_mask = has_calc | ftype.isin(list(allowed_types)) | fname.isin(list(core_fields_allow))
                            combined = combined.loc[keep_mask].copy()
                        except Exception:
                            pass
                        # Ensure necessary columns exist
                        for col in ['Source File', 'Data Source Name', 'From Table', 'Field Name']:
                            if col not in combined.columns:
                                combined[col] = ''
                        sf = combined['Source File'].astype(str).str.strip().str.lower()
                        dsn = combined['Data Source Name'].astype(str).str.strip().str.lower()
                        fn = combined['Field Name'].astype(str).str.strip().str.lower()
                        # Normalize From Table similar to other code paths
                        ft_raw = combined['From Table'].astype(str).str.strip().str.lower()
                        ft_norm = ft_raw.str.replace(r"[^0-9a-z]", "", regex=True)
                        # Drop table-echo rows where Field Name equals From Table
                        fn_norm = fn.str.replace(r"[^0-9a-z]", "", regex=True)
                        echo_mask = fn_norm.eq(ft_norm) | fn_norm.str.startswith('unnamedtable')
                        if echo_mask.any():
                            combined = combined.loc[~echo_mask].copy()
                            # recompute series after filter
                            sf = combined['Source File'].astype(str).str.strip().str.lower()
                            dsn = combined['Data Source Name'].astype(str).str.strip().str.lower()
                            fn = combined['Field Name'].astype(str).str.strip().str.lower()
                            ft_raw = combined['From Table'].astype(str).str.strip().str.lower()
                            ft_norm = ft_raw.str.replace(r"[^0-9a-z]", "", regex=True)
                        # Treat blank/unnamed as unknown bucket
                        unk_mask = (ft_norm == '') | ft_norm.str.startswith('unnamedtable') | ft_raw.isin(['n/a','na','none','null'])
                        ft_bucket = ft_norm.where(~unk_mask, '__unknown__')
                        keys = sf + '|' + dsn + '|' + ft_bucket + '|' + fn
                        dedup_mask = ~keys.duplicated(keep='first')
                        combined = combined.loc[dedup_mask].copy()
                except Exception:
                    pass

                # Final sanitization: drop any rows with Unnamed Table variants in any header containing 'table'
                try:
                    table_like_cols = [c for c in combined.columns if 'table' in str(c).strip().lower()]
                    if table_like_cols:
                        def _is_unnamed_table(val) -> bool:
                            try:
                                s = str(val).strip().lower()
                                norm = ''.join(ch for ch in s if ch.isalnum())
                                return norm.startswith('unnamedtable')
                            except Exception:
                                return False
                        mask = None
                        for c in table_like_cols:
                            colmask = combined[c].apply(_is_unnamed_table)
                            mask = colmask if mask is None else (mask | colmask)
                        if mask is not None:
                            combined = combined.loc[~mask].copy()
                except Exception:
                    pass
                combined.to_excel(writer, index=False, sheet_name=sheet_name[:31])

        _auto_format_openpyxl(outname)
        _log(status_container, f"Successfully created combined metadata file: {os.path.basename(outname)}")
        return outname

    except Exception as e:
        _log(status_container, f"Error creating combined file: {e}", "error")
        return None


def combine_published_datasources(input_dir: str, output_path: str, status_container=None) -> Optional[str]:
    """Combine published datasource metadata workbooks into a single Excel, preserving
    sheet names by concatenating rows per sheet across files."""
    try:
        files = _list_excel_files(input_dir)
        if not files:
            _log(status_container, "No metadata Excel files found in the specified directory.", "error")
            return None

        _log(status_container, f"Found {len(files)} datasource metadata files to combine")

        # Legacy sheet order and column schemas (aligned with tableau_metadata_extractor.py)
        legacy_order = [
            'Summary', 'Data Source', 'Tables', 'Columns',
            'Relationships', 'Worksheets', 'Sheet Level Filters', 'Data source level filters'
        ]
        legacy_columns: Dict[str, List[str]] = {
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
            ],
        }

        # Collect sheets with standardized names
        sheets: Dict[str, List[pd.DataFrame]] = {name: [] for name in legacy_order}
        for path in files:
            source_name = os.path.splitext(os.path.basename(path))[0].replace("_metadata", "")
            for sheet_name, df in _safe_read_all_sheets(path).items():
                if df is None or df.empty:
                    continue
                df = df.copy()
                # Standardize to 'Source File'
                if "Source File" not in df.columns and "Source_File" in df.columns:
                    df.rename(columns={"Source_File": "Source File"}, inplace=True)
                if "Source File" not in df.columns:
                    df["Source File"] = source_name
                # Case-insensitive normalization for Sheet Level Filters (published datasources as well)
                try:
                    sn = sheet_name.strip()
                    sn_lower = sn.lower()
                    col_lookup = {str(c).strip().lower(): c for c in df.columns}
                    def col(name: str) -> str:
                        return col_lookup.get(name.strip().lower())
                    if sn_lower == 'sheet level filters':
                        # Worksheet Name
                        if 'Worksheet Name' not in df.columns:
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Worksheet Name'] = df[alt_real]
                                    break
                        else:
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Worksheet Name'] = df['Worksheet Name'].where(
                                        df['Worksheet Name'].notna() & (df['Worksheet Name'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                        # Field Name
                        fld_real = col('Field') or 'Field'
                        if 'Field Name' not in df.columns and fld_real in df.columns:
                            df['Field Name'] = df[fld_real]
                        elif 'Field Name' in df.columns and fld_real in df.columns:
                            df['Field Name'] = df['Field Name'].where(
                                df['Field Name'].notna() & (df['Field Name'].astype(str).str.strip() != ''),
                                df[fld_real]
                            )
                        # Selection
                        if 'Selection' not in df.columns:
                            filled = False
                            for alt in ['Filter Value', 'Values', 'Value', 'Selection']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Selection'] = df[alt_real]
                                    filled = True
                                    break
                            if not filled:
                                df['Selection'] = 'N/A'
                        else:
                            for alt in ['Filter Value', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Selection'] = df['Selection'].where(
                                        df['Selection'].notna() & (df['Selection'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                        # Filter Value
                        if (col('Filter Value') or 'Filter Value') not in df.columns:
                            filled = False
                            for alt in ['Selection', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Filter Value'] = df[alt_real]
                                    filled = True
                                    break
                            if not filled:
                                df['Filter Value'] = 'N/A'
                        else:
                            for alt in ['Selection', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Filter Value'] = df['Filter Value'].where(
                                        df['Filter Value'].notna() & (df['Filter Value'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                except Exception:
                    pass
                normalized = "Data Source" if sheet_name == "Data Sources" else sheet_name
                # Normalize Relationships sheet: ensure join cols and populate 'Custom SQL'
                try:
                    if normalized == 'Relationships':
                        # Standardize columns
                        df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]
                        lower_map = {str(c).strip().lower(): c for c in df.columns}
                        if 'relationships id' in lower_map and 'relationship id' not in lower_map:
                            df.rename(columns={lower_map['relationships id']: 'Relationship ID'}, inplace=True)
                            lower_map = {str(c).strip().lower(): c for c in df.columns}
                        for key_lower, proper in [('source column','Source column'),('target column','Target column'),('operation','Operation')]:
                            if key_lower in lower_map:
                                actual = lower_map[key_lower]
                                if actual != proper:
                                    df.rename(columns={actual: proper}, inplace=True)
                            else:
                                df[proper] = 'N/A'
                        # Populate Custom SQL
                        if 'Custom SQL' not in df.columns:
                            df['Custom SQL'] = ''
                        for alt in ['_Custom SQL Query', 'Custom SQL', 'SQL', 'Query', 'Raw SQL', 'custom_sql', 'sql', 'query']:
                            real = lower_map.get(str(alt).strip().lower())
                            if real in df.columns:
                                df['Custom SQL'] = df['Custom SQL'].where(
                                    df['Custom SQL'].astype(str).str.strip().ne(''),
                                    df[real]
                                )
                        if 'Relationship Type' in df.columns:
                            rt = df['Relationship Type'].astype(str).str.lower()
                            df['Custom SQL'] = df['Custom SQL'].where(
                                df['Custom SQL'].astype(str).str.strip().ne(''),
                                rt.where(~rt.str.contains('custom sql'), 'Custom SQL')
                            )
                        def _looks_sql_series(s):
                            sv = s.astype(str).str.strip().str.lower()
                            return sv.str.contains(r"\bselect\b|\bwith\b", regex=True)
                        for side in ['Source Table', 'Target Table']:
                            if side in df.columns:
                                mask = _looks_sql_series(df[side])
                                df['Custom SQL'] = df['Custom SQL'].where(
                                    df['Custom SQL'].astype(str).str.strip().ne(''),
                                    df[side].where(mask, '')
                                )
                        def _is_placeholder(s):
                            sv = s.astype(str).str.strip().str.lower()
                            return sv.isin(['', 'n/a', 'na', 'none', 'null', 'nan', 'detected'])
                        has_sql = df['Custom SQL'].astype(str).str.strip().ne('') if 'Custom SQL' in df.columns else None
                        if has_sql is not None:
                            for side in ['Source Table', 'Target Table']:
                                if side in df.columns:
                                    ph = _is_placeholder(df[side])
                                    df[side] = df[side].where(~(ph & has_sql), df['Custom SQL'])
                except Exception:
                    pass
                if normalized in sheets:
                    sheets[normalized].append(df)

        if not any(sheets.values()):
            _log(status_container, "No valid data found in any of the files.", "error")
            return None

        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        # Helper to build accurate Summary (same logic as enhanced)
        def _build_combined_summary(sheets_map: Dict[str, List[pd.DataFrame]], expected_cols: List[str]) -> pd.DataFrame:
            ds_df = pd.concat(sheets_map.get('Data Source', []), ignore_index=True) if sheets_map.get('Data Source') else pd.DataFrame(columns=['Source File'])
            tbl_df = pd.concat(sheets_map.get('Tables', []), ignore_index=True) if sheets_map.get('Tables') else pd.DataFrame(columns=['Source File', 'Table Type'])
            col_df = pd.concat(sheets_map.get('Columns', []), ignore_index=True) if sheets_map.get('Columns') else pd.DataFrame(columns=['Source File'])
            wks_df = pd.concat(sheets_map.get('Worksheets', []), ignore_index=True) if sheets_map.get('Worksheets') else pd.DataFrame(columns=['Source File'])
            slf_df = pd.concat(sheets_map.get('Sheet Level Filters', []), ignore_index=True) if sheets_map.get('Sheet Level Filters') else pd.DataFrame(columns=['Source File'])
            srcf_df = pd.concat(sheets_map.get('Data source level filters', []), ignore_index=True) if sheets_map.get('Data source level filters') else pd.DataFrame(columns=['Source File'])
            # Include Relationships similar to enhanced combine to improve Custom SQL detection
            rel_df = pd.concat(sheets_map.get('Relationships', []), ignore_index=True) if sheets_map.get('Relationships') else pd.DataFrame(columns=['Source File'])
            # Optional: existing Summary sheets
            sum_df = pd.concat(sheets_map.get('Summary', []), ignore_index=True) if sheets_map.get('Summary') else pd.DataFrame()
            def norm_cols(df: pd.DataFrame) -> pd.DataFrame:
                if df is None or df.empty:
                    return df
                df = df.copy(); df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]; return df
            ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df, sum_df = map(norm_cols, [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df, sum_df])
            all_sources = pd.Series(dtype=str)
            for d in [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df]:
                if not d.empty and 'Source File' in d.columns:
                    all_sources = pd.concat([all_sources, d['Source File'].astype(str)], ignore_index=True)
            if not sum_df.empty and 'Source File' in sum_df.columns:
                all_sources = pd.concat([all_sources, sum_df['Source File'].astype(str)], ignore_index=True)
            all_sources = sorted(all_sources.dropna().unique().tolist())
            rows: List[Dict[str, object]] = []
            for src in all_sources:
                ds_s = ds_df[ds_df.get('Source File', '') == src] if not ds_df.empty else pd.DataFrame()
                tbl_s = tbl_df[tbl_df.get('Source File', '') == src] if not tbl_df.empty else pd.DataFrame()
                col_s = col_df[col_df.get('Source File', '') == src] if not col_df.empty else pd.DataFrame()
                wks_s = wks_df[wks_df.get('Source File', '') == src] if not wks_df.empty else pd.DataFrame()
                slf_s = slf_df[slf_df.get('Source File', '') == src] if not slf_df.empty else pd.DataFrame()
                srcf_s = srcf_df[srcf_df.get('Source File', '') == src] if not srcf_df.empty else pd.DataFrame()
                sum_s = sum_df[sum_df.get('Source File', '') == src] if not sum_df.empty else pd.DataFrame()
                # Counts
                data_sources_cnt = int(len(ds_s)) if not ds_s.empty else 0
                tables_cnt = int(len(tbl_s)) if not tbl_s.empty else 0
                total_columns_cnt = int(len(col_s)) if not col_s.empty else 0
                # Custom SQL: aggregate from Tables, Data Sources, and Relationships
                custom_sql_from_tables = 0
                if not tbl_s.empty:
                    tt = tbl_s.get('Table Type')
                    if tt is not None:
                        tts = tt.astype(str).str.lower()
                        custom_sql_from_tables = int(tts.str.contains('custom sql').sum())
                custom_sql_from_ds = 0
                if not ds_s.empty:
                    if 'Has Custom SQL' in ds_s.columns:
                        custom_sql_from_ds = int((ds_s['Has Custom SQL'].astype(str).str.lower() == 'yes').sum())
                    if 'Custom SQL Count' in ds_s.columns:
                        try:
                            custom_sql_from_ds = max(custom_sql_from_ds, int(pd.to_numeric(ds_s['Custom SQL Count'], errors='coerce').fillna(0).sum()))
                        except Exception:
                            pass
                    # If a textual 'Custom SQL' column exists, count non-empty entries as additional signals
                    if 'Custom SQL' in ds_s.columns:
                        try:
                            non_empty_sql = ds_s['Custom SQL'].astype(str).str.strip().replace({'nan': ''}).ne('').sum()
                            custom_sql_from_ds = max(custom_sql_from_ds, int(non_empty_sql))
                        except Exception:
                            pass
                custom_sql_from_rel = 0
                if 'rel_df' in locals() and not rel_df.empty:
                    rel_s = rel_df[rel_df.get('Source File', '') == src]
                    if not rel_s.empty:
                        hits = pd.Series(False, index=rel_s.index)
                        if 'Relationship Type' in rel_s.columns:
                            rt = rel_s['Relationship Type'].astype(str).str.lower()
                            hits = hits | rt.str.contains('custom sql')
                        if 'Custom SQL' in rel_s.columns:
                            cs = rel_s['Custom SQL'].astype(str).str.strip()
                            hits = hits | cs.replace({'nan': ''}).ne('')
                        def looks_sql(s: pd.Series) -> pd.Series:
                            sv = s.astype(str).str.lower()
                            return sv.str.contains(r"\bselect\b|\bwith\b", regex=True)
                        if 'Source Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Source Table'])
                        if 'Target Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Target Table'])
                        custom_sql_from_rel = int(hits.sum())
                custom_sql_cnt = custom_sql_from_tables + custom_sql_from_ds + custom_sql_from_rel
                # Fallback to Summary's own metric if present; take the max
                if not sum_s.empty:
                    for c in ['Custom SQL', 'CustomSQL', 'Custom_Sql', 'Custom SQL Queries']:
                        if c in sum_s.columns:
                            try:
                                val = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                                custom_sql_cnt = max(custom_sql_cnt, val)
                            except Exception:
                                pass
                # Initial SQL
                initial_sql_cnt = 0
                if not sum_s.empty:
                    for c in ['Initial SQL', 'InitialSQL', 'Initial_Sql']:
                        if c in sum_s.columns:
                            try:
                                initial_sql_cnt = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                            except Exception:
                                initial_sql_cnt = 0
                            break
                dashboards_cnt = 0; sheets_cnt = 0
                if not wks_s.empty:
                    if 'Dashboard' in wks_s.columns:
                        dashboards_cnt = int((wks_s['Dashboard'].astype(str).str.lower().isin(['yes','true','1'])).sum())
                    elif 'Visual type' in wks_s.columns:
                        dashboards_cnt = int((wks_s['Visual type'].astype(str).str.lower() == 'dashboard').sum())
                    if 'Visual type' in wks_s.columns:
                        sheets_cnt = int((wks_s['Visual type'].astype(str).str.lower() != 'dashboard').sum())
                    else:
                        sheets_cnt = int(len(wks_s))
                filters_cnt = int((0 if slf_s.empty else len(slf_s)) + (0 if srcf_s.empty else len(srcf_s)))
                def pick_from_summary(col_name: str, default_val: int = 0) -> int:
                    if not sum_s.empty and col_name in sum_s.columns:
                        try:
                            return int(pd.to_numeric(sum_s[col_name], errors='coerce').fillna(0).max())
                        except Exception:
                            return default_val
                    return default_val
                calculations_cnt = pick_from_summary('Calculations', 0)
                lod_cnt = pick_from_summary('LOD Calculations', 0)
                parameters_cnt = pick_from_summary('Parameters', 0)
                groups_cnt = pick_from_summary('Groups', 0)
                sets_cnt = pick_from_summary('Sets', 0)
                file_type = 'DATASOURCE'
                candidates = []
                for d in [ds_s, tbl_s, col_s, wks_s, sum_s]:
                    if not d.empty and 'File Type' in d.columns:
                        candidates += d['File Type'].dropna().astype(str).tolist()
                if candidates:
                    file_type = pd.Series(candidates).mode().iat[0]
                # Datasource-only sources (no worksheets) should be marked TDS in Summary
                if wks_s is None or wks_s.empty:
                    file_type = 'TDS'
                # If there are no worksheet rows for this source, treat as datasource-only -> TDS
                if wks_s is None or wks_s.empty:
                    file_type = 'TDS'
                rows.append({
                    'Source File': src,
                    'File Type': file_type,
                    'Data sources': data_sources_cnt,
                    'Tables': tables_cnt,
                    'Custom SQL': custom_sql_cnt,
                    'Initial SQL': initial_sql_cnt,
                    'Dashboards': dashboards_cnt,
                    'Sheets': sheets_cnt,
                    'Total Columns': total_columns_cnt,
                    'Parameters': parameters_cnt,
                    'Filters': filters_cnt,
                    'Calculations': calculations_cnt,
                    'LOD Calculations': lod_cnt,
                    'Groups': groups_cnt,
                    'Sets': sets_cnt,
                })
            out = pd.DataFrame(rows)
            for col in expected_cols:
                if col not in out.columns:
                    out[col] = 0 if col not in ('Source File','File Type') else 'N/A'
            out = out[[c for c in expected_cols if c in out.columns]]
            return out
        # Build Columns-based lookup for published datasources as well
        ds_columns_lookup = None
        try:
            cols_list = sheets.get('Columns', [])
            if cols_list:
                cols_all = pd.concat(cols_list, ignore_index=True)
                cols_all = cols_all.copy()
                cols_all.columns = [c.strip() if isinstance(c, str) else c for c in cols_all.columns]
                if 'Source File' not in cols_all.columns and 'Source_File' in cols_all.columns:
                    cols_all.rename(columns={'Source_File': 'Source File'}, inplace=True)
                if 'From Table' not in cols_all.columns:
                    cols_all['From Table'] = ' '
                if 'Field Name' in cols_all.columns:
                    fn = cols_all['Field Name'].astype(str)
                    parts = fn.str.split('.')
                    try:
                        inferred = parts.apply(lambda p: '.'.join([t for t in p if t][:2]) if isinstance(p, list) and len([t for t in p if t]) >= 2 else '')
                        cols_all['From Table'] = cols_all['From Table'].where(cols_all['From Table'].astype(str).str.strip() != '', inferred)
                    except Exception:
                        pass
                key_cols = [c for c in ['Source File','Data Source Name'] if c in cols_all.columns]
                if key_cols:
                    grp = cols_all.groupby(key_cols)['From Table'].agg(lambda s: s.dropna().astype(str).replace('', pd.NA).mode().iat[0] if not s.dropna().astype(str).replace('', pd.NA).empty else '')
                    ds_columns_lookup = grp.reset_index().rename(columns={'From Table':'__inferred_table'})
                else:
                    grp = cols_all.groupby('Source File')['From Table'].agg(lambda s: s.dropna().astype(str).replace('', pd.NA).mode().iat[0] if not s.dropna().astype(str).replace('', pd.NA).empty else '')
                    ds_columns_lookup = grp.reset_index().rename(columns={'From Table':'__inferred_table'})
        except Exception:
            ds_columns_lookup = None

        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name in legacy_order:
                dfs = sheets.get(sheet_name, [])
                expected = legacy_columns.get(sheet_name, [])
                if not dfs:
                    pd.DataFrame(columns=expected).to_excel(writer, index=False, sheet_name=sheet_name[:31])
                    continue
                if sheet_name == 'Summary':
                    combined = _build_combined_summary(sheets, expected)
                else:
                    combined = pd.concat(dfs, ignore_index=True)
                # Clean columns
                combined.columns = [c.strip() if isinstance(c, str) else c for c in combined.columns]
                # Remove deprecated columns for Data source level filters
                if sheet_name == 'Data source level filters':
                    for col_to_drop in ['Range', 'Range Start', 'Range End']:
                        if col_to_drop in combined.columns:
                            try:
                                combined.drop(columns=[col_to_drop], inplace=True)
                            except Exception:
                                pass
                # Ensure 'Filtered item' is removed from Sheet Level Filters outputs
                if sheet_name == 'Sheet Level Filters':
                    try:
                        lower_map = {str(c).strip().lower(): c for c in combined.columns}
                        if 'filtered item' in lower_map:
                            combined = combined.drop(columns=[lower_map['filtered item']])
                    except Exception:
                        pass
                # Remove .tds.tdsx duplicates specifically for published datasources
                if 'Source File' in combined.columns:
                    try:
                        sf = combined['Source File'].astype(str)
                        mask = ~sf.str.lower().str.contains('.tds.tdsx')
                        combined = combined[mask]
                    except Exception:
                        pass
                # For Tables: enrich using Columns-based lookup
                if sheet_name == 'Tables' and ds_columns_lookup is not None:
                    try:
                        keys = [k for k in ['Source File','Data Source Name'] if k in combined.columns and k in ds_columns_lookup.columns]
                        if keys:
                            combined = combined.merge(ds_columns_lookup, on=keys, how='left')
                        else:
                            combined = combined.merge(ds_columns_lookup, on='Source File', how='left')
                        tname = combined['Table Name'].astype(str).str.strip().str.lower() if 'Table Name' in combined.columns else pd.Series([], dtype=str)
                        custom_like = tname.isin(['custom sql query','custom sql','']) if not tname.empty else pd.Series([False]*len(combined))
                        if 'Table Type' in combined.columns:
                            custom_like = custom_like | combined['Table Type'].astype(str).str.lower().str.contains('custom|text')
                        if '__inferred_table' in combined.columns:
                            combined['Table Name'] = combined.apply(
                                lambda r: r['__inferred_table'] if custom_like.loc[r.name] and isinstance(r.get('__inferred_table', ''), str) and str(r['__inferred_table']).strip() else r.get('Table Name'),
                                axis=1
                            )
                            combined.drop(columns=['__inferred_table'], inplace=True, errors='ignore')
                    except Exception:
                        pass
                # Ensure expected columns exist
                for col in expected:
                    if col not in combined.columns:
                        combined[col] = "N/A"
                # Remove 'Workbook Name' if present (align with enhanced combine) - case-insensitive
                try:
                    lower_map = {str(c).strip().lower(): c for c in combined.columns}
                    if 'workbook name' in lower_map:
                        combined = combined.drop(columns=[lower_map['workbook name']])
                except Exception:
                    pass
                # Order: legacy expected (excluding 'Workbook Name'), then rest
                expected_wo = [c for c in expected if c != 'Workbook Name']
                ordered: List[str] = [c for c in expected_wo if c in combined.columns]
                ordered += [c for c in combined.columns if c not in ordered]
                combined = combined[ordered]
                combined.to_excel(writer, index=False, sheet_name=sheet_name[:31])

        _auto_format_openpyxl(output_path)
        _log(status_container, f"Successfully saved combined file: {output_path}")
        return output_path

    except Exception as e:
        _log(status_container, f"Error combining metadata files: {e}", "error")
        return None


def combine_all_metadata(workbooks_dir: str, datasources_dir: str, output_path: str, status_container=None) -> Optional[str]:
    """Combine both workbook and published datasource metadata into a single Excel
    that mirrors the workbook metadata Excel structure.

    Args:
        workbooks_dir: Directory with workbook metadata Excel files
        datasources_dir: Directory with published datasource metadata Excel files
        output_path: Path to write the combined Excel
    """
    try:
        files: List[str] = []
        files += _list_excel_files(workbooks_dir) if workbooks_dir and os.path.isdir(workbooks_dir) else []
        files += _list_excel_files(datasources_dir) if datasources_dir and os.path.isdir(datasources_dir) else []
        if not files:
            _log(status_container, "No Excel files found to combine in provided directories", "warning")
            return None

        _log(status_container, f"Found {len(files)} files (workbooks + datasources) to combine")

        # Legacy sheet order and column schemas (aligned)
        legacy_order = [
            'Summary', 'Data Source', 'Tables', 'Columns',
            'Relationships', 'Worksheets', 'Sheet Level Filters', 'Data source level filters'
        ]
        legacy_columns: Dict[str, List[str]] = {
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
                'Source File', 'File Type', 'Worksheet Name', 'Field Name', 'Selection', 'Filter Value'
            ],
            'Data source level filters': [
                'Source File', 'File Type', 'Data Source', 'Filter Name',
                'Field', 'Filter Type', 'Filter Value'
            ],
        }

        sheets: Dict[str, List[pd.DataFrame]] = {name: [] for name in legacy_order}
        for path in files:
            source_name = os.path.splitext(os.path.basename(path))[0].replace("_metadata", "")
            for sheet_name, df in _safe_read_all_sheets(path).items():
                if df is None or df.empty:
                    continue
                df = df.copy()
                # Normalize source identifier and ensure workbook name is set
                if "Source File" not in df.columns and "Source_File" in df.columns:
                    df.rename(columns={"Source_File": "Source File"}, inplace=True)
                if "Source File" not in df.columns:
                    df["Source File"] = source_name
                if "Workbook Name" not in df.columns:
                    df["Workbook Name"] = df["Source File"].apply(
                        lambda x: os.path.splitext(str(x))[0] if pd.notna(x) else os.path.splitext(source_name)[0]
                    )
                # Per-sheet normalization to ensure expected columns have data
                try:
                    sn = sheet_name.strip()
                    sn_lower = sn.lower()
                    col_lookup = {str(c).strip().lower(): c for c in df.columns}
                    def col(name: str) -> str:
                        return col_lookup.get(name.strip().lower())
                    if sn_lower == 'sheet level filters':
                        # Worksheet Name
                        if 'Worksheet Name' not in df.columns:
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Worksheet Name'] = df[alt_real]
                                    break
                        else:
                            for alt in ['Worksheet', 'Sheet']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Worksheet Name'] = df['Worksheet Name'].where(
                                        df['Worksheet Name'].notna() & (df['Worksheet Name'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                        # Field Name
                        fld_real = col('Field') or 'Field'
                        if 'Field Name' not in df.columns and fld_real in df.columns:
                            df['Field Name'] = df[fld_real]
                        elif 'Field Name' in df.columns and fld_real in df.columns:
                            df['Field Name'] = df['Field Name'].where(
                                df['Field Name'].notna() & (df['Field Name'].astype(str).str.strip() != ''),
                                df[fld_real]
                            )
                        # Selection
                        if 'Selection' not in df.columns:
                            filled = False
                            for alt in ['Filter Value', 'Values', 'Value', 'Selection']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Selection'] = df[alt_real]
                                    filled = True
                                    break
                            if not filled:
                                df['Selection'] = 'N/A'
                        else:
                            for alt in ['Filter Value', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Selection'] = df['Selection'].where(
                                        df['Selection'].notna() & (df['Selection'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                        # Filter Value
                        if (col('Filter Value') or 'Filter Value') not in df.columns:
                            filled = False
                            for alt in ['Selection', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Filter Value'] = df[alt_real]
                                    filled = True
                                    break
                            if not filled:
                                df['Filter Value'] = 'N/A'
                        else:
                            for alt in ['Selection', 'Values', 'Value']:
                                alt_real = col(alt) or alt
                                if alt_real in df.columns:
                                    df['Filter Value'] = df['Filter Value'].where(
                                        df['Filter Value'].notna() & (df['Filter Value'].astype(str).str.strip() != ''),
                                        df[alt_real]
                                    )
                                    break
                    if sn == 'Data source level filters':
                        if 'Filter Name' not in df.columns and 'Filter' in df.columns:
                            df['Filter Name'] = df['Filter']
                        if 'Filter Type' not in df.columns and 'Type' in df.columns:
                            df['Filter Type'] = df['Type']
                        if 'Field' not in df.columns and 'Field Name' in df.columns:
                            df['Field'] = df['Field Name']
                        if 'Filter Class' not in df.columns:
                            for alt in ['Class', 'Filter class', 'FilterClass']:
                                if alt in df.columns:
                                    df['Filter Class'] = df[alt]
                                    break
                            if 'Filter Class' not in df.columns:
                                df['Filter Class'] = 'N/A'
                        # Do not synthesize deprecated 'Range' column
                except Exception:
                    pass
                normalized = "Data Source" if sheet_name == "Data Sources" else sheet_name
                # Relationships: enforce consistent ID and ensure join details columns (pre-append)
                try:
                    if normalized == 'Relationships':
                        # Trim column headers and build case-insensitive lookup
                        df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]
                        lower_map = {str(c).strip().lower(): c for c in df.columns}
                        # Rename legacy ID to the unified name
                        if 'relationships id' in lower_map and 'relationship id' not in lower_map:
                            df.rename(columns={lower_map['relationships id']: 'Relationship ID'}, inplace=True)
                            lower_map = {str(c).strip().lower(): c for c in df.columns}
                        # Ensure join detail columns exist (keep existing values regardless of case)
                        needed = [
                            ('source column', 'Source column'),
                            ('target column', 'Target column'),
                            ('operation', 'Operation')
                        ]
                        for key_lower, proper in needed:
                            if key_lower in lower_map:
                                # Standardize to proper casing if needed
                                actual = lower_map[key_lower]
                                if actual != proper:
                                    df.rename(columns={actual: proper}, inplace=True)
                            else:
                                df[proper] = 'N/A'
                        # Populate 'Custom SQL' column, preferring explicit SQL text when available
                        try:
                            # Ensure column exists
                            if 'Custom SQL' not in df.columns:
                                df['Custom SQL'] = ''
                            # Prefer hidden/alternate sources
                            for alt in ['_Custom SQL Query', 'Custom SQL', 'SQL', 'Query', 'Raw SQL', 'custom_sql', 'sql', 'query']:
                                real = lower_map.get(str(alt).strip().lower())
                                if real in df.columns:
                                    df['Custom SQL'] = df['Custom SQL'].where(
                                        df['Custom SQL'].astype(str).str.strip().ne(''),
                                        df[real]
                                    )
                            # Relationship Type heuristic
                            if 'Relationship Type' in df.columns:
                                rt = df['Relationship Type'].astype(str).str.lower()
                                df['Custom SQL'] = df['Custom SQL'].where(
                                    df['Custom SQL'].astype(str).str.strip().ne(''),
                                    rt.where(~rt.str.contains('custom sql'), 'Custom SQL')
                                )
                            # Pull SQL-looking text from Source/Target Table
                            def _looks_sql_series(s):
                                sv = s.astype(str).str.strip().str.lower()
                                return sv.str.contains(r"\bselect\b|\bwith\b", regex=True)
                            for side in ['Source Table', 'Target Table']:
                                if side in df.columns:
                                    mask = _looks_sql_series(df[side])
                                    df['Custom SQL'] = df['Custom SQL'].where(
                                        df['Custom SQL'].astype(str).str.strip().ne(''),
                                        df[side].where(mask, '')
                                    )
                            # Detect label-style markers (e.g., 'Custom SQL', 'Custom SQL Query')
                            for side in ['Source Table', 'Target Table']:
                                if side in df.columns:
                                    lbl = df[side].astype(str).str.strip().str.lower().str.contains(r"custom\s*sql")
                                    df['Custom SQL'] = df['Custom SQL'].where(
                                        df['Custom SQL'].astype(str).str.strip().ne(''),
                                        lbl.map(lambda x: 'Custom SQL' if x else '').astype(object)
                                    )
                            # If placeholders in Source/Target and Custom SQL present, display it
                            def _is_placeholder(s):
                                sv = s.astype(str).str.strip().str.lower()
                                return sv.isin(['', 'n/a', 'na', 'none', 'null', 'nan', 'detected'])
                            if 'Custom SQL' in df.columns:
                                has_sql = df['Custom SQL'].astype(str).str.strip().ne('')
                                for side in ['Source Table', 'Target Table']:
                                    if side in df.columns:
                                        ph = _is_placeholder(df[side])
                                        df[side] = df[side].where(~(ph & has_sql), df['Custom SQL'])
                        except Exception:
                            pass
                except Exception:
                    pass
                if normalized in sheets:
                    sheets[normalized].append(df)
                # End Relationships normalization
                

        if not any(sheets.values()):
            _log(status_container, "No valid data found in the provided files.", "error")
            return None

        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        # Helper to build accurate Summary (same logic as enhanced)
        def _build_combined_summary(sheets_map: Dict[str, List[pd.DataFrame]], expected_cols: List[str]) -> pd.DataFrame:
            ds_df = pd.concat(sheets_map.get('Data Source', []), ignore_index=True) if sheets_map.get('Data Source') else pd.DataFrame(columns=['Source File'])
            tbl_df = pd.concat(sheets_map.get('Tables', []), ignore_index=True) if sheets_map.get('Tables') else pd.DataFrame(columns=['Source File', 'Table Type'])
            col_df = pd.concat(sheets_map.get('Columns', []), ignore_index=True) if sheets_map.get('Columns') else pd.DataFrame(columns=['Source File'])
            wks_df = pd.concat(sheets_map.get('Worksheets', []), ignore_index=True) if sheets_map.get('Worksheets') else pd.DataFrame(columns=['Source File'])
            slf_df = pd.concat(sheets_map.get('Sheet Level Filters', []), ignore_index=True) if sheets_map.get('Sheet Level Filters') else pd.DataFrame(columns=['Source File'])
            srcf_df = pd.concat(sheets_map.get('Data source level filters', []), ignore_index=True) if sheets_map.get('Data source level filters') else pd.DataFrame(columns=['Source File'])
            # Include Relationships for robust Custom SQL detection
            rel_df = pd.concat(sheets_map.get('Relationships', []), ignore_index=True) if sheets_map.get('Relationships') else pd.DataFrame(columns=['Source File'])
            sum_df = pd.concat(sheets_map.get('Summary', []), ignore_index=True) if sheets_map.get('Summary') else pd.DataFrame()
            def norm_cols(df: pd.DataFrame) -> pd.DataFrame:
                if df is None or df.empty:
                    return df
                df = df.copy(); df.columns = [c.strip() if isinstance(c, str) else c for c in df.columns]; return df
            ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df, sum_df = map(norm_cols, [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df, sum_df])
            all_sources = pd.Series(dtype=str)
            for d in [ds_df, tbl_df, col_df, wks_df, slf_df, srcf_df, rel_df]:
                if not d.empty and 'Source File' in d.columns:
                    all_sources = pd.concat([all_sources, d['Source File'].astype(str)], ignore_index=True)
            if not sum_df.empty and 'Source File' in sum_df.columns:
                all_sources = pd.concat([all_sources, sum_df['Source File'].astype(str)], ignore_index=True)
            all_sources = sorted(all_sources.dropna().unique().tolist())
            rows: List[Dict[str, object]] = []
            for src in all_sources:
                ds_s = ds_df[ds_df.get('Source File', '') == src] if not ds_df.empty else pd.DataFrame()
                tbl_s = tbl_df[tbl_df.get('Source File', '') == src] if not tbl_df.empty else pd.DataFrame()
                col_s = col_df[col_df.get('Source File', '') == src] if not col_df.empty else pd.DataFrame()
                wks_s = wks_df[wks_df.get('Source File', '') == src] if not wks_df.empty else pd.DataFrame()
                slf_s = slf_df[slf_df.get('Source File', '') == src] if not slf_df.empty else pd.DataFrame()
                srcf_s = srcf_df[srcf_df.get('Source File', '') == src] if not srcf_df.empty else pd.DataFrame()
                sum_s = sum_df[sum_df.get('Source File', '') == src] if not sum_df.empty else pd.DataFrame()
                # Counts
                data_sources_cnt = int(len(ds_s)) if not ds_s.empty else 0
                tables_cnt = int(len(tbl_s)) if not tbl_s.empty else 0
                total_columns_cnt = int(len(col_s)) if not col_s.empty else 0
                # Custom SQL from Tables/DataSources/Relationships
                custom_sql_from_tables = 0
                if not tbl_s.empty:
                    tt = tbl_s.get('Table Type')
                    if tt is not None:
                        tts = tt.astype(str).str.lower()
                        custom_sql_from_tables = int(tts.str.contains('custom sql').sum())
                custom_sql_from_ds = 0
                if not ds_s.empty:
                    if 'Has Custom SQL' in ds_s.columns:
                        custom_sql_from_ds = int((ds_s['Has Custom SQL'].astype(str).str.lower() == 'yes').sum())
                    if 'Custom SQL Count' in ds_s.columns:
                        try:
                            custom_sql_from_ds = max(custom_sql_from_ds, int(pd.to_numeric(ds_s['Custom SQL Count'], errors='coerce').fillna(0).sum()))
                        except Exception:
                            pass
                custom_sql_from_rel = 0
                if 'rel_df' in locals() and not rel_df.empty:
                    rel_s = rel_df[rel_df.get('Source File', '') == src]
                    if not rel_s.empty:
                        hits = pd.Series(False, index=rel_s.index)
                        if 'Relationship Type' in rel_s.columns:
                            rt = rel_s['Relationship Type'].astype(str).str.lower()
                            hits = hits | rt.str.contains('custom sql')
                        if 'Custom SQL' in rel_s.columns:
                            cs = rel_s['Custom SQL'].astype(str).str.strip()
                            hits = hits | cs.replace({'nan': ''}).ne('')
                        def looks_sql(s: pd.Series) -> pd.Series:
                            sv = s.astype(str).str.lower()
                            return sv.str.contains(r"\bselect\b|\bwith\b", regex=True)
                        if 'Source Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Source Table'])
                        if 'Target Table' in rel_s.columns:
                            hits = hits | looks_sql(rel_s['Target Table'])
                        custom_sql_from_rel = int(hits.sum())
                custom_sql_cnt = custom_sql_from_tables + custom_sql_from_ds + custom_sql_from_rel
                # Fallback to Summary's own metric if present; take the max
                if not sum_s.empty:
                    for c in ['Custom SQL', 'CustomSQL', 'Custom_Sql', 'Custom SQL Queries']:
                        if c in sum_s.columns:
                            try:
                                val = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                                custom_sql_cnt = max(custom_sql_cnt, val)
                            except Exception:
                                pass
                # Initial SQL
                initial_sql_cnt = 0
                if not sum_s.empty:
                    for c in ['Initial SQL', 'InitialSQL', 'Initial_Sql']:
                        if c in sum_s.columns:
                            try:
                                initial_sql_cnt = int(pd.to_numeric(sum_s[c], errors='coerce').fillna(0).max())
                            except Exception:
                                initial_sql_cnt = 0
                            break
                dashboards_cnt = 0; sheets_cnt = 0
                if not wks_s.empty:
                    if 'Dashboard' in wks_s.columns:
                        dashboards_cnt = int((wks_s['Dashboard'].astype(str).str.lower().isin(['yes','true','1'])).sum())
                    elif 'Visual type' in wks_s.columns:
                        dashboards_cnt = int((wks_s['Visual type'].astype(str).str.lower() == 'dashboard').sum())
                    if 'Visual type' in wks_s.columns:
                        sheets_cnt = int((wks_s['Visual type'].astype(str).str.lower() != 'dashboard').sum())
                    else:
                        sheets_cnt = int(len(wks_s))
                filters_cnt = int((0 if slf_s.empty else len(slf_s)) + (0 if srcf_s.empty else len(srcf_s)))
                def pick_from_summary(col_name: str, default_val: int = 0) -> int:
                    if not sum_s.empty and col_name in sum_s.columns:
                        try:
                            return int(pd.to_numeric(sum_s[col_name], errors='coerce').fillna(0).max())
                        except Exception:
                            return default_val
                    return default_val
                calculations_cnt = pick_from_summary('Calculations', 0)
                lod_cnt = pick_from_summary('LOD Calculations', 0)
                parameters_cnt = pick_from_summary('Parameters', 0)
                groups_cnt = pick_from_summary('Groups', 0)
                sets_cnt = pick_from_summary('Sets', 0)
                file_type = 'WORKBOOK'
                candidates = []
                for d in [ds_s, tbl_s, col_s, wks_s, sum_s]:
                    if not d.empty and 'File Type' in d.columns:
                        candidates += d['File Type'].dropna().astype(str).tolist()
                if candidates:
                    file_type = pd.Series(candidates).mode().iat[0]
                rows.append({
                    'Source File': src,
                    'File Type': file_type,
                    'Data sources': data_sources_cnt,
                    'Tables': tables_cnt,
                    'Custom SQL': custom_sql_cnt,
                    'Initial SQL': initial_sql_cnt,
                    'Dashboards': dashboards_cnt,
                    'Sheets': sheets_cnt,
                    'Total Columns': total_columns_cnt,
                    'Parameters': parameters_cnt,
                    'Filters': filters_cnt,
                    'Calculations': calculations_cnt,
                    'LOD Calculations': lod_cnt,
                    'Groups': groups_cnt,
                    'Sets': sets_cnt,
                })
            out = pd.DataFrame(rows)
            for col in expected_cols:
                if col not in out.columns:
                    out[col] = 0 if col not in ('Source File','File Type') else 'N/A'
            out = out[[c for c in expected_cols if c in out.columns]]
            return out
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            for sheet_name in legacy_order:
                dfs = sheets.get(sheet_name, [])
                expected = legacy_columns.get(sheet_name, [])
                if not dfs:
                    pd.DataFrame(columns=expected).to_excel(writer, index=False, sheet_name=sheet_name[:31])
                    continue
                if sheet_name == 'Summary':
                    combined = _build_combined_summary(sheets, expected)
                else:
                    combined = pd.concat(dfs, ignore_index=True)
                combined.columns = [c.strip() if isinstance(c, str) else c for c in combined.columns]
                for col in expected:
                    if col not in combined.columns:
                        combined[col] = "N/A"
                # Remove 'Workbook Name' to align with combined outputs
                try:
                    if 'Workbook Name' in combined.columns:
                        combined = combined.drop(columns=['Workbook Name'])
                except Exception:
                    pass
                # Ensure 'Filtered item' is removed from Sheet Level Filters outputs
                if sheet_name == 'Sheet Level Filters':
                    try:
                        lower_map = {str(c).strip().lower(): c for c in combined.columns}
                        if 'filtered item' in lower_map:
                            combined = combined.drop(columns=[lower_map['filtered item']])
                    except Exception:
                        pass
                # Order excluding 'Workbook Name'
                expected_wo = [c for c in expected if c != 'Workbook Name']
                ordered = [c for c in expected_wo if c in combined.columns]
                ordered += [c for c in combined.columns if c not in ordered]
                combined = combined[ordered]
                combined.to_excel(writer, index=False, sheet_name=sheet_name[:31])

        _auto_format_openpyxl(output_path)
        _log(status_container, f"Successfully saved combined file: {output_path}")
        return output_path

    except Exception as e:
        _log(status_container, f"Error combining all metadata files: {e}", "error")
        return None
