import logging
from typing import Any, Dict, List

logger = logging.getLogger(__name__)

# Utility

def ensure_list(obj):
    if obj is None:
        return []
    if isinstance(obj, list):
        return obj
    if isinstance(obj, dict):
        return [obj]
    return list(obj) if hasattr(obj, '__iter__') else [obj]

# Sheet preparers (legacy headers)

def prepare_summary_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    try:
        src_name = (metadata[0].get('datasource_info', {}) or {}).get('name', 'N/A') if metadata else 'N/A'
        counts = {
            'datasources': len(metadata or []),
            'tables': sum([len((ds.get('tables') or {})) if isinstance(ds.get('tables'), dict) else len(ds.get('tables') or []) for ds in metadata or []]),
            'columns': sum([len(ds.get('fields') or []) for ds in metadata or []]),
        }
        rows.append({
            'Source File': src_name,
            'File Type': 'TDS',
            'Data sources': counts['datasources'],
            'Tables': counts['tables'],
            'Custom SQL': 0,
            'Initial SQL': 0,
            'Dashboards': 0,
            'Sheets': 0,
            'Total Columns': counts['columns'],
            'Parameters': 0,
            'Filters': 0,
            'Calculations': 0,
            'LOD Calculations': 0,
            'Groups': 0,
            'Sets': 0,
        })
    except Exception as e:
        logger.debug(f"prepare_summary_rows error: {e}")
    return rows


def prepare_datasource_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for ds in metadata or []:
        ds_info = ds.get('datasource_info', {})
        conn = (ds.get('connections') or [{}])[0] if ds.get('connections') else {}
        # Fallbacks: infer from normalized 'connection' or tables
        norm_conn = ds.get('connection') if isinstance(ds.get('connection'), dict) else {}
        tables = ds.get('tables') or {}
        # Choose a representative table to infer DB/Schema if connection missing
        sample_table = None
        if isinstance(tables, dict) and tables:
            # pick first table dict
            try:
                sample_table = next(iter(tables.values()))
            except Exception:
                sample_table = None
        elif isinstance(tables, list) and tables:
            sample_table = tables[0] if isinstance(tables[0], dict) else None

        def pick(*vals):
            for v in vals:
                if v not in (None, '', 'N/A'):
                    return v
            return 'N/A'

        connection_type = pick(conn.get('connection_type'), conn.get('db_class'), norm_conn.get('class'))
        server = pick(conn.get('server_address'), conn.get('server'), norm_conn.get('server'))
        port = pick(conn.get('server_port'), conn.get('port'), norm_conn.get('port'))
        database = pick(conn.get('dbname'), conn.get('database'), norm_conn.get('dbname'), norm_conn.get('database'), (sample_table or {}).get('database'))
        schema = pick(conn.get('schema'), norm_conn.get('schema'), (sample_table or {}).get('schema'))
        username = pick(conn.get('username'), norm_conn.get('username'))
        warehouse = pick(conn.get('warehouse'), norm_conn.get('warehouse'))
        service = pick(conn.get('service'), norm_conn.get('service'), norm_conn.get('sid'), norm_conn.get('service_name'))

        # If database/schema still N/A, try to parse from any table's fully-qualified string like [DB].[SCHEMA].[TABLE]
        if database == 'N/A' or schema == 'N/A':
            import re
            pattern = re.compile(r"\[(?P<db>[^\]]+)\]\.\[(?P<schema>[^\]]+)\]")
            # Search candidate strings from tables
            candidates: List[str] = []
            # consider explicit sample_table fields
            if isinstance(sample_table, dict):
                for k in ('Table Type', 'type', 'name'):
                    v = sample_table.get(k)
                    if isinstance(v, str):
                        candidates.append(v)
            # also scan all table entries quickly
            ts = tables.values() if isinstance(tables, dict) else (tables if isinstance(tables, list) else [])
            for t in ts:
                if isinstance(t, dict):
                    for k in ('Table Type', 'type', 'name'):
                        v = t.get(k)
                        if isinstance(v, str):
                            candidates.append(v)
            for c in candidates:
                m = pattern.search(c)
                if m:
                    if database == 'N/A':
                        database = m.group('db')
                    if schema == 'N/A':
                        schema = m.group('schema')
                    break

        rows.append({
            'Datasource ID': ds_info.get('id', 'N/A'),
            'Datasource Name': ds_info.get('name', 'N/A'),
            'Content URL': ds_info.get('content_url', 'N/A'),
            'Project Name': ds_info.get('project_name', 'N/A'),
            'Site Name': ds_info.get('site_name', 'N/A'),
            'Connection Type': connection_type,
            'Server': server,
            'Port': port,
            'Database': database,
            'Schema': schema,
            'Username': username,
            'Warehouse': warehouse,
            'Service': service,
            # Explicit lowercase fields requested (prefer conn -> norm_conn -> derived)
            'dbname': pick(conn.get('dbname'), conn.get('database'), norm_conn.get('dbname'), norm_conn.get('database'), database),
            'schema': pick(conn.get('schema'), norm_conn.get('schema'), schema),
            'service': pick(conn.get('service'), norm_conn.get('service'), norm_conn.get('sid'), norm_conn.get('service_name'), service),
            'username': pick(conn.get('username'), norm_conn.get('username'), username),
            'warehouse': pick(conn.get('warehouse'), norm_conn.get('warehouse'), warehouse),
            'server': pick(conn.get('server_address'), conn.get('server'), norm_conn.get('server'), server),
            'port': pick(conn.get('server_port'), conn.get('port'), norm_conn.get('port'), port),
            'Is Certified': 'Yes' if ds_info.get('is_certified', False) else 'No',
            'Certification Note': ds_info.get('certification_note', ''),
            'Created At': ds_info.get('created_at', 'N/A'),
            'Updated At': ds_info.get('updated_at', 'N/A'),
            'Tags': ', '.join(ds_info.get('tags', [])),
            'Description': ds_info.get('description', 'N/A'),
        })
    return rows


def prepare_tables_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Published datasource Tables sheet with workbook-like detection.
    - Uses XML parent-name as the table name when available
    - Preserves 'Extract' table name exactly as is
    - Deduplicates tables based on cleaned names
    - Handles both dictionary and list table formats
    """
    import re
    from typing import Optional, Set, Tuple

    def _clean_identifier(identifier: str) -> str:
        """Clean and normalize table/datasource identifiers by removing brackets and quotes."""
        if not identifier:
            return ''
        # Special case: Preserve 'Extract' exactly as is
        if identifier.strip().lower() == 'extract':
            return 'Extract'
        # Remove surrounding brackets, quotes, etc. and any remaining whitespace
        return re.sub(r'^[\[\]"\'`]*(.*?)[\]\[\"\'`]*$', r'\1', str(identifier).strip())

    def _get_table_display_name(table: Dict[str, Any]) -> str:
        """Get the most appropriate display name for a table."""
        # Special case: If the table is explicitly named 'Extract', keep it as is
        raw_name = table.get('name') or table.get('caption') or ''
        if raw_name.strip().lower() == 'extract':
            return 'Extract'
            
        # First try to get the parent-name from XML metadata if available
        parent_name = table.get('parent-name') or table.get('parent_name')
        if parent_name:
            return _clean_identifier(parent_name)
            
        # Fall back to other name fields
        name = table.get('name') or table.get('caption') or table.get('id') or ''
        name = _clean_identifier(name)
        
        # If name is still not good, try to extract from SQL or other metadata
        if not name or name.lower() in ('unnamed table', 'unnamed_table'):
            sql = table.get('sql') or table.get('custom_sql') or ''
            if sql:
                # Try to get a meaningful name from SQL
                match = re.search(r'\b(?:from|join)\s+[\[\]"\'`]*([^\]\[\"\'`\s,]+)[\]\[\"\'`]*', sql, re.IGNORECASE)
                if match:
                    name = _clean_identifier(match.group(1))
        
        return name or 'N/A'

    def _extract_sql_text(table: Dict[str, Any]) -> Optional[str]:
        """Extract SQL text from table metadata if it's a custom SQL table."""
        return table.get('sql') or table.get('custom_sql')

    rows: List[Dict[str, Any]] = []
    seen_tables: Set[Tuple[str, str]] = set()  # Track seen (datasource, table) pairs

    for ds in metadata or []:
        # Get datasource name with fallbacks
        ds_info = ds.get('datasource_info') or {}
        ds_name = _clean_identifier(
            ds_info.get('name')
            or ds.get('name')
            or ds_info.get('caption')
            or ds_info.get('content_url')
            or ds_info.get('id')
            or ds.get('id')
            or 'N/A'
        )
        
        # Process tables
        tables = ds.get('tables', {})
        if not tables:
            continue
            
        # Handle both dict and list formats for tables
        table_list = tables.values() if isinstance(tables, dict) else tables
        
        for table in table_list:
            if not isinstance(table, dict):
                continue
                
            # Get table name with proper handling
            table_name = _get_table_display_name(table)
            
            # Skip empty or invalid table names
            if not table_name or table_name == 'N/A':
                continue
                
            # Get table type, default to 'Table' if not specified
            table_type = table.get('type', 'Table')
            
            # Create a unique key for deduplication (case-insensitive)
            table_key = (ds_name.lower(), table_name.lower())
            
            # Skip if we've already seen this table
            if table_key in seen_tables:
                continue
                
            seen_tables.add(table_key)
            
            # Skip placeholder tables unless they're explicitly named 'Extract'
            if table_name.lower() == 'unnamed table' and table_name != 'Extract':
                continue
                
            rows.append({
                'Workbook Name': ds_name,
                'File Type': 'TDS',
                'Data Source Name': ds_name,
                'Table Name': table_name,
                'Table Type': table_type,
            })
    
    return rows


def prepare_columns_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for ds in metadata or []:
        ds_info = ds.get('datasource_info') or {}
        ds_name = (
            ds_info.get('name')
            or ds.get('name')
            or ds_info.get('caption')
            or ds_info.get('content_url')
            or ds_info.get('id')
            or ds.get('id')
            or 'N/A'
        )
        fields = ds.get('fields') or []
        if not fields:
            rows.append({
                'Workbook Name': ds_name,
                'File Type': 'TDS',
                'Data Source Name': ds_name,
                'From Table': 'N/A',
                'Field Name': 'N/A',
                'Field Type': 'N/A',
                'Measure/Attribute': 'N/A',
                'formula': 'N/A',
            })
            continue
        # Helper normalizers
        def _clean_name(s: Any) -> str:
            try:
                v = str(s).strip()
                # remove surrounding [ ] or quotes if present
                if v.startswith('[') and v.endswith(']'):
                    v = v[1:-1].strip()
                # strip single/double quotes
                if (v.startswith('"') and v.endswith('"')) or (v.startswith("'") and v.endswith("'")):
                    v = v[1:-1].strip()
                return v
            except Exception:
                return ''

        def _is_bad(val: Any) -> bool:
            s = str(val).strip().lower()
            return s in ('', 'n/a', 'na', 'none', 'null', 'unknown', 'unnamed table')

        # Build first-pass list then post-process
        prelim: List[Dict[str, Any]] = []
        for f in fields:
            if not isinstance(f, dict):
                continue
            # Accept table either as dict({'name': ...}) or as normalized string
            table_val = f.get('table')
            table_name = (table_val or {}).get('name') if isinstance(table_val, dict) else (table_val if isinstance(table_val, str) else None)
            role = (f.get('role') or '').lower()
            prelim.append({
                'Workbook Name': ds_name,
                'File Type': 'TDS',
                'Data Source Name': ds_name,
                'From Table': table_name or 'N/A',
                'Field Name': f.get('name', 'N/A'),
                'Field Type': f.get('data_type', 'N/A'),
                'Measure/Attribute': 'Measure' if role == 'measure' else 'Attribute',
                'formula': f.get('calculation') or f.get('formula') or 'N/A',
            })
        # Post-process: clean, filter, and deduplicate
        try:
            cleaned: List[Dict[str, Any]] = []
            seen = set()
            # detect which field has a known table to prioritize
            has_known_tbl = set()
            for r in prelim:
                ft = _clean_name(r.get('From Table'))
                fn = _clean_name(r.get('Field Name'))
                if not _is_bad(ft) and not _is_bad(fn):
                    has_known_tbl.add((ds_name.lower(), fn.lower()))
            for r in prelim:
                ft = _clean_name(r.get('From Table'))
                fn = _clean_name(r.get('Field Name'))
                if _is_bad(fn):
                    continue
                # prefer rows with a known table; if this row has no table and a known one exists for same field, skip
                if _is_bad(ft) and (ds_name.lower(), fn.lower()) in has_known_tbl:
                    continue
                # avoid rows where field equals table after cleaning
                if fn and ft and fn.lower() == ft.lower():
                    continue
                key = (ds_name.lower(), ft.lower() if not _is_bad(ft) else '__unknown__', fn.lower())
                if key in seen:
                    continue
                seen.add(key)
                r['From Table'] = ft if not _is_bad(ft) else 'N/A'
                r['Field Name'] = fn
                cleaned.append(r)
            rows.extend(cleaned)
        except Exception:
            rows.extend(prelim)
    return rows


def prepare_relationship_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    for ds in metadata or []:
        ds_info = ds.get('datasource_info') or {}
        ds_name = (
            ds_info.get('name')
            or ds.get('name')
            or ds_info.get('caption')
            or ds_info.get('content_url')
            or ds_info.get('id')
            or ds.get('id')
            or 'N/A'
        )
        rels = ds.get('relationships') or []
        if not rels:
            rows.append({
                'Source File': ds_name,
                'Workbook Name': ds_name,
                'File Type': 'TDS',
                'Relationship ID': 'N/A',
                'Relationship Name': 'No relationships found',
                'Source Table': 'N/A',
                'Target Table': 'N/A',
                'Join Type': 'N/A',
                'Cardinality': 'N/A',
                'Relationship Type': 'N/A',
            })
            continue
        for r in rels:
            if not isinstance(r, dict):
                continue
            rows.append({
                'Source File': ds_name,
                'Workbook Name': ds_name,
                'File Type': 'TDS',
                'Relationship ID': r.get('id', 'N/A'),
                'Relationship Name': r.get('name', 'N/A'),
                'Source Table': r.get('from_table') or r.get('left_table', 'N/A'),
                'Target Table': r.get('to_table') or r.get('right_table', 'N/A'),
                'Join Type': r.get('join_type', 'N/A'),
                'Cardinality': r.get('cardinality', 'N/A'),
                'Relationship Type': r.get('relationship_type', 'N/A'),
            })
    return rows


def prepare_worksheets_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return []


def prepare_sheet_filters_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    # For published datasources, worksheet-level filters are generally not available
    # via REST or .tds XML. Keep empty.
    return []


def prepare_source_filters_rows(metadata: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    try:
        for ds in metadata or []:
            if not isinstance(ds, dict):
                continue
            ds_info = ds.get('datasource_info') or {}
            ds_name = (
                ds_info.get('name')
                or ds.get('name')
                or ds_info.get('caption')
                or ds_info.get('content_url')
                or ds_info.get('id')
                or ds.get('id')
                or 'N/A'
            )
            # Prefer explicit 'source_filters' then fall back to generic 'filters'
            filt_list = ds.get('source_filters')
            if not isinstance(filt_list, list):
                filt_list = ds.get('filters') if isinstance(ds.get('filters'), list) else []
            for f in filt_list:
                if not isinstance(f, dict):
                    continue
                # Extract values compactly
                f_name = f.get('name') or f.get('id') or 'N/A'
                f_field = f.get('field') or f.get('column') or 'N/A'
                f_type = f.get('type') or f.get('filter_type') or 'N/A'
                # Value can be list, range, or scalar
                val = f.get('value')
                if isinstance(val, list):
                    f_val = ', '.join([str(v) for v in val])
                elif isinstance(val, dict):
                    # ranges or structured values
                    f_val = val.get('value') or val.get('min') or val.get('max') or 'N/A'
                else:
                    f_val = val if val not in (None, '') else 'N/A'
                rows.append({
                    'Workbook Name': ds_name,
                    'Source File': ds_name,
                    'File Type': 'TDS',
                    'Data Source Name': ds_name,
                    'Data Source': ds_name,
                    'Filter Name': f_name,
                    'Field': f_field,
                    'Filter Type': f_type,
                    'Filter Value': f_val,
                })
    except Exception as e:
        logger.debug(f"prepare_source_filters_rows error: {e}")
    return rows
