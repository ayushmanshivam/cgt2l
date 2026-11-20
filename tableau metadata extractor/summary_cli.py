import os
import sys
import zipfile
import tempfile
import xml.etree.ElementTree as ET
import re
from typing import Dict, List, Any
import pandas as pd

SUMMARY_COLUMNS = [
    'Source File', 'File Type', 'Data sources', 'Tables', 'Custom SQL',
    'Initial SQL', 'Dashboards', 'Sheets', 'Total Columns', 'Parameters',
    'Filters', 'Calculations', 'LOD Calculations', 'Groups', 'Sets',
    'Automatic', 'Bar', 'Line', 'Area', 'Square', 'Circle', 'Shape', 
    'Text', 'Maps', 'Pie', 'Gantt Bar', 'Polygon', 'Density'
]

def _safe_len(x: Any) -> int:
    try:
        return int(len(x))
    except Exception:
        return 0

def _strip_ext_name(path: str) -> str:
    try:
        base = os.path.basename(path)
        name, _ = os.path.splitext(base)
        return name
    except Exception:
        return os.path.basename(path)

def _strip_namespaces(root: Any) -> None:
    try:
        for elem in root.iter():
            if elem.tag and isinstance(elem.tag, str) and '}' in elem.tag:
                elem.tag = elem.tag.split('}', 1)[1]
            if hasattr(elem, 'attrib') and isinstance(elem.attrib, dict):
                for k in list(elem.attrib.keys()):
                    if '}' in k:
                        v = elem.attrib.pop(k)
                        elem.attrib[k.split('}', 1)[1]] = v
    except Exception:
        pass

def _load_workbook_root(file_path: str) -> tuple[Any, str]:
    """Return (xml_root, file_type) where file_type is 'twb' or 'twbx'."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == '.twbx':
        with tempfile.TemporaryDirectory() as tmp:
            with zipfile.ZipFile(file_path, 'r') as zf:
                twbs = [n for n in zf.namelist() if n.lower().endswith('.twb')]
                if not twbs:
                    raise RuntimeError('No .twb found inside .twbx')
                inner = twbs[0]
                zf.extract(inner, tmp)
                p = os.path.join(tmp, inner)
                with open(p, 'rb') as f:
                    data = f.read()
                root = ET.fromstring(data)
                _strip_namespaces(root)
                return root, 'twbx'
    else:
        # assume .twb
        with open(file_path, 'rb') as f:
            data = f.read()
        root = ET.fromstring(data)
        _strip_namespaces(root)
        return root, 'twb'

def _text_like(v: Any) -> str:
    try:
        return '' if v is None else str(v)
    except Exception:
        return ''

def _count_initial_sql_from_root(root: Any) -> int:
    sigs: set[str] = set()
    try:
        for conn in root.findall('.//connection'):
            # attribute form
            for k in ('initial_sql', 'initial-sql'):
                val = conn.attrib.get(k)
                if isinstance(val, str) and val.strip():
                    sigs.add(_norm(val))
            # child form
            for k in ('initial_sql', 'initial-sql'):
                child = conn.find(f'.//{k}')
                if child is not None and _text_like(child.text).strip():
                    sigs.add(_norm(_text_like(child.text)))
    except Exception:
        pass
    return int(len(sigs))

def _collect_custom_sql_signatures(root: Any) -> set[str]:
    sigs: set[str] = set()
    try:
        # relation nodes with inline SQL or type markers
        for rel in root.findall('.//relation'):
            t = _text_like(rel.attrib.get('type')).strip().lower()
            if t in ('text', 'custom_sql', 'custom-sql'):
                # prefer explicit sql-like attributes
                for k in ('custom_sql', 'custom-sql', 'sql', 'query', 'text'):
                    v = _text_like(rel.attrib.get(k)).strip()
                    if v:
                        sigs.add('sql:' + _norm(v))
                # fall back to name if available
                name = _text_like(rel.attrib.get('name')).strip()
                if name:
                    sigs.add('name:' + _norm(name))
        # explicit <sql> tags
        for sql_node in root.findall('.//sql'):
            s = _text_like(sql_node.text).strip()
            if s:
                sigs.add('sql:' + _norm(s))
        # SQL-like text in join/relationship attributes or text
        for elem in root.iter():
            if elem.tag.lower() in ('join', 'relationship', 'clause', 'expression'):
                for v in list(elem.attrib.values()):
                    s = _text_like(v).strip()
                    sl = s.lower()
                    if 'select ' in sl or sl.startswith('with '):
                        sigs.add('sql:' + _norm(s))
                s2 = _text_like(elem.text).strip()
                sl2 = s2.lower()
                if 'select ' in sl2 or sl2.startswith('with '):
                    sigs.add('sql:' + _norm(s2))
    except Exception:
        pass
    return sigs

def _detect_custom_sql_from_root(root: Any) -> int:
    try:
        return int(len(_collect_custom_sql_signatures(root)))
    except Exception:
        return 0

def _norm(s: str) -> str:
    try:
        return ' '.join(s.split()).strip().lower()
    except Exception:
        return str(s).strip().lower()

def _ds_identity(ds: Any) -> str:
    cap = _text_like(getattr(ds, 'attrib', {}).get('caption')).strip()
    nm = _text_like(getattr(ds, 'attrib', {}).get('name')).strip()
    # Prefer human caption, fall back to name only if not federated.*
    ident = cap if cap else ('' if nm.lower().startswith('federated.') else nm)
    ident = ident.strip()
    # If still empty, do not force a placeholder; let caller skip it
    return _norm(ident) if ident else ''

def _is_unnamed_table(nm: str) -> bool:
    try:
        s = _norm(nm)
        al = ''.join(ch for ch in s if ch.isalnum())
        return (not s) or al.startswith('unnamedtable') or s in ('n/a','na','none','null')
    except Exception:
        return False

def _clean_qualified_name(s: str) -> str:
    try:
        v = _text_like(s)
        # remove brackets and quotes commonly used in Tableau names
        v = v.replace('[', '').replace(']', '').replace('"', '')
        v = re.sub(r"\s+", ' ', v).strip()
        return v
    except Exception:
        return s

def _canonical_table_name(s: str) -> str:
    try:
        v = _clean_qualified_name(s)
        # take last piece after dot to ignore db.schema prefixes
        if '.' in v:
            v = v.split('.')[-1]
        return v
    except Exception:
        return s

def _canonicalize_table_display_name(val: str) -> str:
    """Canonicalize a table display name by stripping common Tableau suffix noise.

    This mirrors the heuristics used in the legacy Tables/Columns preparers:
    - remove trailing "(copy)", "(copy 2)", or "(2)" patterns
    - remove trailing hex/id fragments like "_6ABE63" or "-12345"
    """
    try:
        s0 = _text_like(val).strip()
        # remove trailing (copy), (copy 2), (2), etc.
        s1 = re.sub(r"[\s_\-]*\((?:copy|copy\s*\d+|\d+)\)$", "", s0, flags=re.IGNORECASE)
        # remove trailing hex or numeric id fragments
        s2 = re.sub(r"[\s_\-]+[0-9a-f]{4,}$", "", s1, flags=re.IGNORECASE)
        s2 = re.sub(r"[\s_\-]+[0-9]{4,}$", "", s2)
        return s2.strip()
    except Exception:
        return _text_like(val)

def _extract_worksheet_summaries(root: Any) -> List[Dict[str, Any]]:
    """Lightweight replica of extractor _extract_worksheets for summary counts.

    Builds a list of worksheet dicts with 'tables' and 'used_columns' fields,
    matching the shape expected by legacy SummaryPreparer._analyze_tables_columns.
    """
    worksheets: List[Dict[str, Any]] = []
    try:
        idx = 0
        for ws in root.findall('.//worksheet'):
            idx += 1
            ws_name = _text_like(ws.attrib.get('name') or f'Worksheet_{idx}').strip()
            ws_dict: Dict[str, Any] = {
                'name': ws_name,
                'tables': [],
                'used_columns': [],
            }
            # Tables under this worksheet (mirror _extract_worksheets: prefer name, fallback to Table_{n})
            tables = ws.findall('.//table')
            t_idx = 0
            for tbl in tables:
                t_idx += 1
                tname = _text_like(tbl.attrib.get('name') or f'Table_{t_idx}').strip()
                if tname:
                    ws_dict['tables'].append({'name': tname})
            # Columns used in this worksheet: only include columns that have a name, as in legacy extractor
            columns = ws.findall('.//column')
            for col in columns:
                cname = _text_like(col.attrib.get('name')).strip()
                if not cname:
                    continue
                ccap = _text_like(col.attrib.get('caption')).strip()
                ws_dict['used_columns'].append({'name': cname, 'caption': ccap})
            worksheets.append(ws_dict)
    except Exception:
        pass
    return worksheets

def _analyze_tables_columns_from_root(root: Any) -> tuple[int, int]:
    """Mirror SummaryPreparer._analyze_tables_columns on raw XML.

    Returns (unique_tables_count, unique_columns_count).
    """
    worksheets = _extract_worksheet_summaries(root)
    tables: set[str] = set()
    columns: set[str] = set()
    for ws in worksheets:
        if not isinstance(ws, dict):
            continue
        # Tables: match SummaryPreparer._analyze_tables_columns (use raw names)
        if isinstance(ws.get('tables'), list):
            for table in ws['tables']:
                if isinstance(table, dict):
                    name = table.get('name')
                    if name:
                        tables.add(name)
        # Columns: prefer used_columns, fall back to columns (same as legacy)
        col_list = None
        if isinstance(ws.get('used_columns'), list):
            col_list = ws['used_columns']
        elif isinstance(ws.get('columns'), list):
            col_list = ws['columns']
        if col_list:
            for col in col_list:
                if isinstance(col, dict):
                    name = col.get('name') or col.get('caption')
                    if name:
                        columns.add(name)
    return len(tables), len(columns)

def _collect_unique_tables_count(root: Any) -> int:
    """Approximate legacy TablesPreparer/combined summary: unique canonical table names across datasources."""
    names: set[str] = set()
    try:
        for ds in root.findall('.//datasource'):
            # Tables referenced via relation nodes
            for rel in ds.findall('.//relation'):
                t = _text_like(rel.attrib.get('type')).strip().lower()
                if t == 'table':
                    nm = _text_like(rel.attrib.get('table') or rel.attrib.get('name')).strip()
                    nm = _canonical_table_name(nm)
                    nm = _canonicalize_table_display_name(nm)
                    if nm and not _is_unnamed_table(nm):
                        names.add(nm)
            # Direct table tags
            for tbl in ds.findall('.//table'):
                nm = _text_like(tbl.attrib.get('name') or tbl.attrib.get('table')).strip()
                nm = _canonical_table_name(nm)
                nm = _canonicalize_table_display_name(nm)
                if nm and not _is_unnamed_table(nm):
                    names.add(nm)
    except Exception:
        pass
    return len(names)

def _collect_unique_columns_count(root: Any) -> int:
    """Approximate legacy ColumnsPreparer/combined summary: datasource table columns deduped by ds/table/field."""
    cols: set[tuple[str, str, str]] = set()
    try:
        for ds in root.findall('.//datasource'):
            ds_name = _text_like(ds.attrib.get('name')).strip()
            ds_name_norm = _norm(ds_name)
            # Prefer table-level columns
            for tbl in ds.findall('.//table'):
                tname_raw = _text_like(tbl.attrib.get('name') or tbl.attrib.get('table') or tbl.attrib.get('caption')).strip()
                tname_clean = _clean_qualified_name(tname_raw)
                tname_clean = _canonicalize_table_display_name(tname_clean)
                for col in tbl.findall('.//column'):
                    cname_raw = _text_like(col.attrib.get('caption') or col.attrib.get('name') or col.attrib.get('field')).strip()
                    # Skip pseudo "table" typed columns
                    dtype = _text_like(col.attrib.get('data_type') or col.attrib.get('datatype')).strip().lower()
                    if dtype == 'table':
                        continue
                    cname_clean = _clean_qualified_name(_normalize_field_name(cname_raw))
                    if not cname_clean:
                        continue
                    # avoid rows where field equals table
                    if tname_clean and cname_clean and tname_clean.lower() == cname_clean.lower():
                        continue
                    key = (ds_name_norm, tname_clean.lower(), cname_clean.lower())
                    cols.add(key)
            # Fallback: datasource-level columns not attached to tables
            for col in ds.findall('./column'):
                cname_raw = _text_like(col.attrib.get('caption') or col.attrib.get('name') or col.attrib.get('field')).strip()
                dtype = _text_like(col.attrib.get('data_type') or col.attrib.get('datatype')).strip().lower()
                if dtype == 'table':
                    continue
                cname_clean = _clean_qualified_name(_normalize_field_name(cname_raw))
                if not cname_clean:
                    continue
                key = (ds_name_norm, '', cname_clean.lower())
                cols.add(key)
    except Exception:
        pass
    return len(cols)

def _collect_unique_datasources_count(root: Any) -> int:
    ids: set[str] = set()
    # Gather referenced datasource internal names from worksheets
    ref_names = _collect_referenced_datasource_names(root)
    def add_ds(ds: Any):
        try:
            ident = _ds_identity(ds)
            # Skip 'Parameters' pseudo-datasource
            nm_raw = _text_like(getattr(ds, 'attrib', {}).get('name', '')).strip()
            cap_raw = _text_like(getattr(ds, 'attrib', {}).get('caption', '')).strip()
            if nm_raw.lower() == 'parameters' or cap_raw.lower() == 'parameters':
                return
            # connection attributes
            conn = None
            try:
                conn = ds.find('.//connection')
            except Exception:
                conn = None
            server = _norm(_text_like(getattr(conn, 'attrib', {}).get('server', '')).strip()) if conn is not None else ''
            dbname = _norm(_text_like(getattr(conn, 'attrib', {}).get('dbname', '')).strip()) if conn is not None else ''
            schema = _norm(_text_like(getattr(conn, 'attrib', {}).get('schema', '')).strip()) if conn is not None else ''
            conn_class = _norm(_text_like(getattr(conn, 'attrib', {}).get('class', getattr(conn, 'attrib', {}).get('type', ''))).strip()) if conn is not None else ''
            username = _norm(_text_like(getattr(conn, 'attrib', {}).get('username', '')).strip()) if conn is not None else ''
            # Fallback to first named-connection if missing server/db/schema
            try:
                if ds is not None and (not server or not dbname or not schema or not conn_class):
                    nc = ds.find('.//named-connection')
                    if nc is not None:
                        at = getattr(nc, 'attrib', {})
                        server = server or _norm(_text_like(at.get('server', '')).strip())
                        dbname = dbname or _norm(_text_like(at.get('dbname', '')).strip())
                        schema = schema or _norm(_text_like(at.get('schema', '')).strip())
                        username = username or _norm(_text_like(at.get('username', '')).strip())
                        conn_class = conn_class or _norm(_text_like(at.get('class', at.get('type', ''))).strip())
            except Exception:
                pass
            # Legacy dedup key: (name, server, dbname, schema)
            ds_name_key = _norm(nm_raw)  # use raw internal name to mirror legacy
            conn_key = (ds_name_key, server, dbname, schema)
            if any(conn_key):
                ids.add('|'.join(conn_key))
            elif ident:
                ids.add(ident)
        except Exception:
            return
    try:
        # Legacy: only top-level workbook datasources
        for ds in root.findall('.//datasources/datasource'):
            # If we have referenced names, include only those used by worksheets
            if ref_names:
                nm = _text_like(getattr(ds, 'attrib', {}).get('name')).strip()
                if nm and nm not in ref_names:
                    continue
            add_ds(ds)
    except Exception:
        pass
    return len(ids)

def _collect_unique_tables_from_worksheets_count(root: Any) -> int:
    """For summary we want combined unique tables; just delegate to datasource-level collector."""
    return _collect_unique_tables_count(root)

def _collect_unique_worksheets_count(root: Any) -> int:
    names: set[str] = set()
    try:
        for ws in root.findall('.//worksheet'):
            nm = _text_like(ws.attrib.get('name') or ws.attrib.get('caption')).strip()
            if nm:
                names.add(_norm(nm))
    except Exception:
        pass
    return len(names)

def _collect_unique_dashboards_count(root: Any) -> int:
    names: set[str] = set()
    try:
        for db in root.findall('.//dashboard'):
            nm = _text_like(db.attrib.get('name') or db.attrib.get('caption')).strip()
            if nm:
                names.add(_norm(nm))
    except Exception:
        pass
    return len(names)

def _collect_unique_parameters_count(root: Any) -> int:
    # Legacy-aligned: mirror workbook_metadata_extraction._extract_parameters heuristics.
    count = 0
    seen: set[str] = set()
    try:
        # Heuristic 1: worksheet <param> references (do not deduplicate within this phase).
        for ws in root.findall('.//worksheet'):
            for p in ws.findall('.//param'):
                nm = _text_like(p.attrib.get('name')).strip()
                if not nm:
                    continue
                key = nm.lower()
                # Track in seen so later heuristics do not double count.
                seen.add(key)
                count += 1

        # Heuristic 2: columns with role indicating parameters (case-insensitive, exact match).
        for col in root.findall('.//column'):
            role_low = _text_like(col.attrib.get('role')).strip().lower()
            if role_low in ('[parameters]', 'parameters', 'parameter'):
                nm = _text_like(col.attrib.get('name')).strip()
                if not nm:
                    continue
                key = nm.lower()
                if key and key not in seen:
                    seen.add(key)
                    count += 1

        # Heuristic 3: columns under a Parameters datasource.
        for ds in root.findall('.//datasource'):
            ds_name_low = _text_like(ds.attrib.get('name')).strip().lower()
            if 'parameter' not in ds_name_low:
                continue
            for col in ds.findall('.//column'):
                nm = _text_like(col.attrib.get('name')).strip()
                if not nm:
                    continue
                key = nm.lower()
                if key and key not in seen:
                    seen.add(key)
                    count += 1
    except Exception:
        pass
    return int(count)

def _collect_unique_filters_count(root: Any) -> int:
    keys: set[str] = set()
    try:
        # Worksheet-level: include sheet context
        for ws in root.findall('.//worksheet'):
            ws_name = _text_like(ws.attrib.get('name') or ws.attrib.get('caption')).strip()
            ws_key = _norm(ws_name) if ws_name else '(unknown-sheet)'
            for f in ws.findall('.//filter'):
                fld = _text_like(f.attrib.get('name') or f.attrib.get('column') or f.attrib.get('field')).strip()
                ftype = _text_like(f.attrib.get('filter-type') or f.attrib.get('type')).strip()
                if fld:
                    keys.add(ws_key + '|' + _norm(fld) + '|' + _norm(ftype))
        # Datasource-level: include datasource context
        for ds in root.findall('.//datasource'):
            ds_id = _ds_identity(ds)
            for f in ds.findall('.//filter'):
                fld = _text_like(f.attrib.get('name') or f.attrib.get('column') or f.attrib.get('field')).strip()
                ftype = _text_like(f.attrib.get('filter-type') or f.attrib.get('type')).strip()
                if fld:
                    keys.add('__ds__|' + ds_id + '|' + _norm(fld) + '|' + _norm(ftype))
    except Exception:
        pass
    return len(keys)

def _collect_unique_calculations_and_lod_counts(root: Any) -> tuple[int, int]:
    calcs: set[str] = set()
    # First prefer formulas actually used on worksheets
    ws_forms = _collect_worksheet_formulas(root)
    if ws_forms:
        calcs |= ws_forms
    # Fallback to global scan if worksheet-derived empty
    if not calcs:
        try:
            for calc in root.findall('.//calculation'):
                form = _text_like(calc.attrib.get('formula')).strip()
                if form:
                    calcs.add(_norm(form))
            for col in root.findall('.//column'):
                form = _text_like(col.attrib.get('formula')).strip()
                if form:
                    calcs.add(_norm(form))
        except Exception:
            pass
    # Legacy-aligned LOD detection: presence of FIXED/INCLUDE/EXCLUDE in formula (case-insensitive)
    lod = 0
    for f in calcs:
        up = (f or '').upper()
        if ('FIXED' in up) or ('INCLUDE' in up) or ('EXCLUDE' in up):
            lod += 1
    return len(calcs), int(lod)

def _collect_unique_groups_count(root: Any) -> int:
    keys: set[str] = set()
    try:
        for g in root.findall('.//group'):
            nm = _text_like(g.attrib.get('name') or g.attrib.get('caption')).strip()
            if nm:
                keys.add(_norm(nm))
    except Exception:
        pass
    return len(keys)

def _collect_unique_sets_count(root: Any) -> int:
    keys: set[str] = set()
    try:
        # Direct set nodes
        for s in root.findall('.//set'):
            nm = _text_like(s.attrib.get('name') or s.attrib.get('caption')).strip()
            if nm:
                keys.add(_norm(nm))
        # Fallback: scan any text/attributes for set tokens like "[x set:y]"
        if not keys:
            import re
            token = re.compile(r"\[([^\]]*?set:[^\]]+)\]", flags=re.IGNORECASE)
            seen: set[str] = set()
            def consider(s: str):
                try:
                    for m in token.finditer(s):
                        inner = m.group(1)
                        base = inner.split('set:', 1)[0].strip() or inner.strip()
                        if base:
                            seen.add(_norm(base))
                except Exception:
                    return
            for elem in root.iter():
                if elem.text:
                    consider(_text_like(elem.text))
                for v in list(getattr(elem, 'attrib', {}).values()):
                    consider(_text_like(v))
            if seen:
                keys |= seen
    except Exception:
        pass
    return len(keys)

def _normalize_field_name(v: str) -> str:
    try:
        s = _text_like(v).strip()
        if s.startswith('[') and s.endswith(']'):
            return s[1:-1]
        # Normalize common bracketed token like "[none:item:nk]" -> "item"
        if s.startswith('[') and s.endswith(']') and ':' in s:
            inner = s[1:-1]
            parts = inner.split(':')
            if len(parts) >= 2:
                return parts[1].strip()
        return s
    except Exception:
        return v

def _normalize_field_to_name(v: str) -> str:
    """Normalize a field/column label for deduplication.

    This is a lightweight version of the normalization used in the main project:
    - stringify and trim
    - strip outer brackets/quotes
    - collapse internal whitespace
    - lowercase for case-insensitive comparison
    """
    try:
        s = _text_like(v).strip()
        # Strip surrounding brackets/quotes if present
        if s.startswith('[') and s.endswith(']') and len(s) > 2:
            s = s[1:-1].strip()
        if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
            s = s[1:-1].strip()
        # Collapse whitespace
        s = re.sub(r"\s+", " ", s).strip()
        return s.lower()
    except Exception:
        return _text_like(v).strip().lower()

def _count_lod_from_root(root: Any) -> int:
    cnt = 0
    try:
        # Prefer worksheet-used formulas
        ws_forms = _collect_worksheet_formulas(root)
        if ws_forms:
            for f in ws_forms:
                up = (f or '').upper()
                if ('FIXED' in up) or ('INCLUDE' in up) or ('EXCLUDE' in up):
                    cnt += 1
        else:
            # Fallback: global scan
            for calc in root.findall('.//calculation'):
                form = _text_like(calc.attrib.get('formula'))
                up = (form or '').upper()
                if ('FIXED' in up) or ('INCLUDE' in up) or ('EXCLUDE' in up):
                    cnt += 1
            for col in root.findall('.//column'):
                form = _text_like(col.attrib.get('formula'))
                up = (form or '').upper()
                if ('FIXED' in up) or ('INCLUDE' in up) or ('EXCLUDE' in up):
                    cnt += 1
    except Exception:
        pass
    return int(cnt)

def _collect_worksheet_formulas(root: Any) -> set[str]:
    """Collect normalized formulas from columns used by worksheets."""
    forms: set[str] = set()
    try:
        for ws in root.findall('.//worksheet'):
            for col in ws.findall('.//column'):
                form = _text_like(col.attrib.get('formula')).strip()
                if form:
                    forms.add(_norm(form))
    except Exception:
        pass
    return forms

def _collect_referenced_datasource_names(root: Any) -> set[str]:
    """Return internal datasource names referenced by worksheets via datasource-dependencies."""
    refs: set[str] = set()
    try:
        for ws in root.findall('.//worksheet'):
            for nd in ws.findall('.//datasource-dependencies'):
                for d in nd.findall('.//datasource'):
                    nm = _text_like(d.attrib.get('name')).strip()
                    if nm:
                        refs.add(nm)
    except Exception:
        pass
    return refs

def _build_datasource_index(root: Any) -> dict[str, Any]:
    idx: dict[str, Any] = {}
    try:
        for ds in root.findall('.//datasources/datasource'):
            nm = _text_like(ds.attrib.get('name')).strip()
            if nm:
                idx[nm] = ds
        # Fallback: pick any other datasource nodes
        if not idx:
            for ds in root.findall('.//datasource'):
                nm = _text_like(ds.attrib.get('name')).strip()
                if nm and nm not in idx:
                    idx[nm] = ds
    except Exception:
        pass
    return idx

def _collect_tables_from_referenced_datasources_count(root: Any) -> int | None:
    try:
        refs = _collect_referenced_datasource_names(root)
        if not refs:
            return None
        idx = _build_datasource_index(root)
        seen: set[str] = set()
        for nm in refs:
            ds = idx.get(nm)
            if ds is None:
                continue
            # Tables via relation nodes
            for rel in ds.findall('.//relation'):
                t = _text_like(rel.attrib.get('type')).strip().lower()
                if t == 'table':
                    tn = _text_like(rel.attrib.get('table') or rel.attrib.get('name')).strip()
                    tn = _canonical_table_name(tn)
                    tn = _canonicalize_table_display_name(tn)
                    if tn and not _is_unnamed_table(tn):
                        seen.add(_norm(tn))
            # Table tags
            for tbl in ds.findall('.//table'):
                tn = _text_like(tbl.attrib.get('name') or tbl.attrib.get('table')).strip()
                tn = _canonical_table_name(tn)
                tn = _canonicalize_table_display_name(tn)
                if tn and not _is_unnamed_table(tn):
                    seen.add(_norm(tn))
        return len(seen)
    except Exception:
        return None

def _collect_columns_from_referenced_datasources(root: Any):
    try:
        refs = _collect_referenced_datasource_names(root)
        if not refs:
            return None
        idx = _build_datasource_index(root)
        cols: set[str] = set()
        for nm in refs:
            ds = idx.get(nm)
            if ds is None:
                continue
            for col in ds.findall('.//column'):
                name = _text_like(col.attrib.get('name') or col.attrib.get('caption') or col.attrib.get('field')).strip()
                if name:
                    cols.add(_normalize_field_to_name(_normalize_field_name(name)))
        return cols
    except Exception:
        return None

def _collect_mark_counts(root: Any) -> dict:
    """Count different types of marks used in the workbook."""
    mark_types = {
        'Automatic': 0, 'Bar': 0, 'Line': 0, 'Area': 0, 'Square': 0,
        'Circle': 0, 'Shape': 0, 'Text': 0, 'Maps': 0, 'Pie': 0,
        'Gantt Bar': 0, 'Polygon': 0, 'Density': 0
    }
    
    try:
        # Check for mark elements in worksheets
        for mark in root.findall('.//worksheet//mark'):
            mark_type = mark.get('class', '').lower()
            
            # Map mark types to our standard names
            mark_type_mapping = {
                'automatic': 'Automatic',
                'bar': 'Bar',
                'line': 'Line',
                'area': 'Area',
                'square': 'Square',
                'circle': 'Circle',
                'shape': 'Shape',
                'text': 'Text',
                'map': 'Maps',
                'pie': 'Pie',
                'gantt': 'Gantt Bar',
                'polygon': 'Polygon',
                'density': 'Density'
            }
            
            # Find the matching mark type or use 'Automatic' as default
            matched = False
            for key, value in mark_type_mapping.items():
                if key in mark_type:
                    mark_types[value] += 1
                    matched = True
                    break
            
            # If no match found, count as 'Automatic'
            if not matched and mark_type:
                mark_types['Automatic'] += 1
                
    except Exception as e:
        print(f"Error counting mark types: {e}")
    
    return mark_types

def summarize_file(file_path: str) -> Dict[str, Any] | None:
    try:
        root, ftype = _load_workbook_root(file_path)
    except Exception as e:
        print(f"Failed to parse {file_path}: {e}")
        return None
    
    # Get all the standard counts
    data_sources = _collect_unique_datasources_count(root)
    tables = _collect_unique_tables_count(root)
    custom_sql = _detect_custom_sql_from_root(root)
    initial_sql = _count_initial_sql_from_root(root)
    dashboards = _collect_unique_dashboards_count(root)
    sheets = _collect_unique_worksheets_count(root)
    total_columns = _collect_unique_columns_count(root)
    parameters = _collect_unique_parameters_count(root)
    filters = _collect_unique_filters_count(root)
    calcs, lod_calcs = _collect_unique_calculations_and_lod_counts(root)
    groups = _collect_unique_groups_count(root)
    sets = _collect_unique_sets_count(root)
    
    # Get mark type counts
    mark_counts = _collect_mark_counts(root)
    
    # Combine all data
    result = {
        'Source File': os.path.basename(file_path),
        'File Type': ftype.upper(),
        'Data sources': data_sources,
        'Tables': tables,
        'Custom SQL': custom_sql,
        'Initial SQL': initial_sql,
        'Dashboards': dashboards,
        'Sheets': sheets,
        'Total Columns': total_columns,
        'Parameters': parameters,
        'Filters': filters,
        'Calculations': calcs,
        'LOD Calculations': lod_calcs,
        'Groups': groups,
        'Sets': sets
    }
    
    # Add mark type counts to the result
    result.update(mark_counts)
    
    return result

def main():
    if len(sys.argv) > 1:
        in_dir = sys.argv[1]
    else:
        in_dir = input('Enter folder path containing .twb/.twbx files: ').strip().strip('"')
    if not in_dir:
        print('No folder provided.')
        sys.exit(1)
    if not os.path.isdir(in_dir):
        print(f'Folder not found: {in_dir}')
        sys.exit(1)
    files: List[str] = []
    for name in os.listdir(in_dir):
        low = name.lower()
        if low.endswith('.twb') or low.endswith('.twbx'):
            files.append(os.path.join(in_dir, name))
    if not files:
        print('No .twb or .twbx files found in the folder.')
        sys.exit(1)
    rows: List[Dict[str, Any]] = []
    for fp in sorted(files):
        try:
            print(f'Processing: {fp}')
            r = summarize_file(fp)
            if r:
                rows.append(r)
            else:
                print(f'Skipped (parse error): {fp}')
        except Exception as e:
            print(f'Error processing {fp}: {e}')
    if not rows:
        print('No summaries generated.')
        sys.exit(1)
    df = pd.DataFrame(rows)
    for col in SUMMARY_COLUMNS:
        if col not in df.columns:
            df[col] = 0 if col not in ('Source File', 'File Type') else 'N/A'
    df = df[[c for c in SUMMARY_COLUMNS if c in df.columns]]
    out_path = os.path.join(in_dir, 'combined_metadata_summary.xlsx')
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Summary')
    print(f'Wrote: {out_path}')

if __name__ == '__main__':
    main()
