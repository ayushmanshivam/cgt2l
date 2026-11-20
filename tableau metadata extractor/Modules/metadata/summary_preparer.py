"""
Summary Preparer Module

Contains the preparer for the Summary, Calculations, and Workbooks sheets in the Excel export.
"""

from typing import Dict, List, Any, Set, Tuple, Optional
from .base_preparer import BasePreparer
import logging
from datetime import datetime

logger = logging.getLogger(__name__)

class SummaryPreparer(BasePreparer):
    """
    Preparer for the Summary, Calculations, and Workbooks sheets.
    Handles the preparation of summary data for the Excel export.
    """
    
    def __init__(self, metadata: Dict[str, Any], base_name: str, object_type: str, sheet_name: str = None):
        """Initialize the summary preparer with the sheet name."""
        super().__init__(metadata, base_name, object_type)
        self.sheet_name = sheet_name or 'Summary'  # Default to 'Summary' if not specified
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare data for the Summary, Calculations, or Workbooks sheet.
        
        Returns:
            List of dictionaries containing the prepared data
        """
        self._log_debug_info(f"Starting {self.sheet_name} data preparation")
        
        try:
            if self.sheet_name == 'Calculations':
                return self._prepare_calculations()
            elif self.sheet_name == 'Workbooks':
                return self._prepare_workbooks()
            else:  # Default to 'Summary' sheet
                return self._prepare_summary()
                
        except Exception as e:
            logger.error(f"Error preparing {self.sheet_name} data: {str(e)}", exc_info=True)
            # Return a minimal row with error information
            return [{
                'Error': f"Error preparing {self.sheet_name} data: {str(e)}"
            }]
    
    def _prepare_summary(self) -> List[Dict[str, Any]]:
        """
        Prepare the Summary sheet data for workbooks, datasources, or combined files.
        
        Returns:
            List of dictionaries containing summary metrics and values
        """
        try:
            # Initialize summary data list
            summary_data = []
            
            # Add common metadata
            summary_data.extend([
                {"Category": "File", "Metric": "Name", "Value": self.base_name_only},
                {"Category": "File", "Metric": "Type", "Value": self.object_type.upper() if self.object_type != 'combined' else 'COMBINED'},
                {"Category": "File", "Metric": "Path", "Value": self.base_name},
            ])
            
            # Handle different object types
            if self.object_type == 'workbook':
                summary_data.extend(self._prepare_workbook_summary())
            elif self.object_type == 'datasource':
                summary_data.extend(self._prepare_datasource_summary())
            else:  # combined
                summary_data.extend(self._prepare_combined_summary())
            
            self._log_debug_info(f"Summary data prepared with {len(summary_data)} metrics")
            return summary_data
            
        except Exception as e:
            error_msg = f"Error preparing summary data: {str(e)}"
            logger.error(error_msg, exc_info=True)
            return [{"Category": "Error", "Metric": "Error", "Value": error_msg}]
    
    def _prepare_workbook_summary(self) -> List[Dict[str, Any]]:
        """Prepare summary data specific to workbooks."""
        summary = []
        
        # Get workbook metadata
        workbook_info = self.metadata.get('workbook_info', {})
        
        # Content counts
        worksheets = self._get_valid_items('worksheets')
        dashboards = self._get_valid_items('dashboards')
        stories = self._get_valid_items('stories')
        parameters = self._get_valid_items('parameters')
        
        # Data source information
        datasources = self._get_unique_datasources()
        extracts = [ds for ds in datasources if ds.get('extract', {}).get('has_extract', False)]
        
        # Calculations
        calculations = self._get_calculations()
        lod_calc = sum(1 for c in calculations if c.get('calc_type') == 'LOD')
        table_calc = sum(1 for c in calculations if c.get('calc_type') == 'Table')
        
        # Other elements
        filters = self._get_valid_items('filters')
        groups = self._get_valid_items('groups')
        sets = self._get_valid_items('sets')
        # Fallback: derive sets by scanning all string values for bracketed tokens containing 'set:'
        try:
            if len(sets) == 0:
                import re
                set_token = re.compile(r"\[([^\]]*?set:[^\]]+)\]", flags=re.IGNORECASE)
                seen: set[str] = set()
                def _scan(val):
                    try:
                        if isinstance(val, str):
                            for m in set_token.finditer(val):
                                token = m.group(1)
                                base = token.split('set:', 1)[0].strip() or token.strip()
                                if base:
                                    seen.add(base.lower())
                        elif isinstance(val, dict):
                            for v in val.values():
                                _scan(v)
                        elif isinstance(val, list):
                            for v in val:
                                _scan(v)
                    except Exception:
                        return
                _scan(self.metadata)
                if seen:
                    # synthesize minimal set entries to reflect count
                    sets = [{'name': s} for s in sorted(seen)]
        except Exception:
            pass
        
        # Tables and columns analysis
        tables, columns = self._analyze_tables_columns(worksheets)
        
        # SQL queries analysis (with deduplication for Custom SQL)
        sql_queries = self.metadata.get('sql_queries', [])
        initial_sql = sum(1 for q in sql_queries if q.get('type') == 'initial_sql')
        # Include connections-level initial_sql if available (some workbooks only store this on connections)
        try:
            connections: List[Dict[str, Any]] = []
            conn_list = self.metadata.get('connections') or self.metadata.get('connection_info') or []
            if isinstance(conn_list, list):
                connections = [c for c in conn_list if isinstance(c, dict)]
            elif isinstance(conn_list, dict):
                connections = [conn_list]
            for c in connections:
                val = c.get('initial_sql')
                if isinstance(val, str) and val.strip():
                    initial_sql += 1
        except Exception:
            pass
        named_queries = sum(1 for q in sql_queries if q.get('type') == 'named_query')

        # Deduplicate Custom SQL across sql_queries and relationships
        custom_sql_signatures: Set[str] = set()

        def _norm(s: str) -> str:
            # collapse whitespace and lower for robust comparison
            return ' '.join(s.split()).lower()

        # From sql_queries list
        for q in sql_queries:
            if q.get('type') == 'custom_sql':
                sql_txt = (q.get('sql') or q.get('query') or '').strip()
                name_txt = str(q.get('name', '')).strip()
                if sql_txt:
                    custom_sql_signatures.add('sql:' + _norm(sql_txt))
                elif name_txt:
                    custom_sql_signatures.add('name:' + _norm(name_txt))

        # From relationships
        for sig in self._collect_custom_sql_signatures_from_relationships():
            custom_sql_signatures.add(sig)

        custom_sql = len(custom_sql_signatures)
        
        # Add workbook-specific metrics
        summary.extend([
            # Content
            {"Category": "Content", "Metric": "Worksheets", "Value": len(worksheets)},
            {"Category": "Content", "Metric": "Dashboards", "Value": len(dashboards)},
            {"Category": "Content", "Metric": "Stories", "Value": len(stories)},
            
            # Data
            {"Category": "Data", "Metric": "Data Sources", "Value": len(datasources)},
            {"Category": "Data", "Metric": "Extracts", "Value": len(extracts)},
            {"Category": "Data", "Metric": "Live Connections", "Value": len(datasources) - len(extracts)},
            {"Category": "Data", "Metric": "Tables", "Value": len(tables)},
            {"Category": "Data", "Metric": "Columns", "Value": len(columns)},
            
            # SQL Queries
            {"Category": "SQL Queries", "Metric": "Initial SQL", "Value": initial_sql},
            {"Category": "SQL Queries", "Metric": "Custom SQL", "Value": custom_sql},
            {"Category": "SQL Queries", "Metric": "Named Queries", "Value": named_queries},
            {"Category": "SQL Queries", "Metric": "Total SQL Queries", "Value": len(sql_queries)},
            
            # Calculations
            {"Category": "Calculations", "Metric": "Total", "Value": len(calculations)},
            {"Category": "Calculations", "Metric": "LOD", "Value": lod_calc},
            {"Category": "Calculations", "Metric": "Table Calculations", "Value": table_calc},
            
            # Other
            {"Category": "Elements", "Metric": "Parameters", "Value": len(parameters)},
            {"Category": "Elements", "Metric": "Filters", "Value": len(filters)},
            {"Category": "Elements", "Metric": "Groups", "Value": len(groups)},
            {"Category": "Elements", "Metric": "Sets", "Value": len(sets)},
            
            # Metadata
            {"Category": "Metadata", "Metric": "Created", "Value": workbook_info.get('created', 'N/A')},
            {"Category": "Metadata", "Metric": "Modified", "Value": workbook_info.get('modified', 'N/A')},
            {"Category": "Metadata", "Metric": "Author", "Value": workbook_info.get('author', 'N/A')}
        ])
        
        return summary

    def _count_custom_sql_in_relationships(self) -> int:
        """Scan relationships in metadata and count those that contain Custom SQL bodies.
        Uses heuristic similar to RelationshipsPreparer._extract_sql_query.
        """
        try:
            rels = self.metadata.get('relationships', [])
            if not isinstance(rels, list):
                return 0
            def extract_sql(rel: Dict[str, Any], rel_name: str) -> Optional[str]:
                candidates_keys = ['custom_sql', 'custom_sql_query', 'sql', 'query', 'sql_query', 'text']
                # direct keys
                for k in candidates_keys:
                    v = rel.get(k)
                    if isinstance(v, str) and v.strip():
                        return v.strip()
                    if isinstance(v, dict):
                        inner = v.get('text') or v.get('sql') or v.get('query')
                        if isinstance(inner, str) and inner.strip():
                            return inner.strip()
                # nested holders
                for node_key in ['left', 'right', 'primary', 'foreign', 'from', 'to']:
                    node = rel.get(node_key)
                    if isinstance(node, dict):
                        for k in candidates_keys:
                            v = node.get(k)
                            if isinstance(v, str) and v.strip():
                                return v.strip()
                # conditions/clauses may carry SQL-like strings
                conds = rel.get('conditions') or rel.get('clauses')
                if isinstance(conds, list):
                    for c in conds:
                        if isinstance(c, dict):
                            for side in ['left', 'right']:
                                v = c.get(side)
                                if isinstance(v, str) and ('select' in v.lower() or 'with ' in v.lower()):
                                    return v.strip()
                                if isinstance(v, dict):
                                    for k in candidates_keys:
                                        iv = v.get(k)
                                        if isinstance(iv, str) and iv.strip():
                                            return iv.strip()
                # name hint only is not enough to count
                return None
            count = 0
            for rel in rels:
                if not isinstance(rel, dict):
                    continue
                rel_name = str(rel.get('name', ''))
                sql = extract_sql(rel, rel_name)
                if sql:
                    count += 1
                    continue
                # Fallback: count relationships that clearly indicate Custom SQL even without SQL body
                rel_type = str(rel.get('type', '')).lower()
                if ('custom sql' in rel_name.lower() or 'custom_sql' in rel_name.lower() or rel_type in ('text','custom_sql','custom-sql')):
                    count += 1
            return count
        except Exception:
            return 0

    def _collect_custom_sql_signatures_from_relationships(self) -> Set[str]:
        """Collect normalized signatures for Custom SQL found in relationships to avoid duplicates.
        Returns a set of strings prefixed with 'sql:' for SQL bodies and 'name:' for fallback markers.
        """
        signatures: Set[str] = set()
        try:
            rels = self.metadata.get('relationships', [])
            if not isinstance(rels, list):
                return signatures
            def norm(s: str) -> str:
                return ' '.join(s.split()).lower()
            def extract_sql(rel: Dict[str, Any]) -> Optional[str]:
                candidates_keys = ['custom_sql', 'custom_sql_query', 'sql', 'query', 'sql_query', 'text']
                for k in candidates_keys:
                    v = rel.get(k)
                    if isinstance(v, str) and v.strip():
                        return v.strip()
                    if isinstance(v, dict):
                        inner = v.get('text') or v.get('sql') or v.get('query')
                        if isinstance(inner, str) and inner.strip():
                            return inner.strip()
                for node_key in ['left', 'right', 'primary', 'foreign', 'from', 'to']:
                    node = rel.get(node_key)
                    if isinstance(node, dict):
                        for k in candidates_keys:
                            v = node.get(k)
                            if isinstance(v, str) and v.strip():
                                return v.strip()
                conds = rel.get('conditions') or rel.get('clauses')
                if isinstance(conds, list):
                    for c in conds:
                        if isinstance(c, dict):
                            for side in ['left', 'right']:
                                v = c.get(side)
                                if isinstance(v, str) and ('select' in v.lower() or 'with ' in v.lower()):
                                    return v.strip()
                                if isinstance(v, dict):
                                    for k in candidates_keys:
                                        iv = v.get(k)
                                        if isinstance(iv, str) and iv.strip():
                                            return iv.strip()
                return None

            for rel in rels:
                if not isinstance(rel, dict):
                    continue
                sql = extract_sql(rel)
                if sql:
                    signatures.add('sql:' + norm(sql))
                else:
                    # Fallback marker based on name/type so it counts once
                    name = str(rel.get('name', '')).strip()
                    rtype = str(rel.get('type', '')).strip().lower()
                    if ('custom sql' in name.lower() or 'custom_sql' in name.lower() or rtype in ('text','custom_sql','custom-sql')):
                        signatures.add('name:' + norm(name or rtype))
            return signatures
        except Exception:
            return signatures
    
    def _prepare_datasource_summary(self) -> List[Dict[str, Any]]:
        """Prepare summary data specific to datasources."""
        summary = []
        
        # Prefer normalized single-datasource structure if available
        ds = None
        if isinstance(self.metadata.get('datasources'), list) and self.metadata['datasources']:
            first = self.metadata['datasources'][0]
            if isinstance(first, dict):
                ds = first
        
        # Datasource info and extract
        datasource_info = self.metadata.get('datasource_info', {})
        if not isinstance(datasource_info, dict):
            datasource_info = {}
        extract_info = (ds.get('extract') if ds else None) or self.metadata.get('extract', {})
        if not isinstance(extract_info, dict):
            extract_info = {}
        
        # Connection details
        connection = (ds.get('connection') if ds else None)
        if not isinstance(connection, dict):
            # fallback to root connection_info or connections list
            conn_list = self.metadata.get('connection_info') or self.metadata.get('connections') or []
            if isinstance(conn_list, list) and conn_list and isinstance(conn_list[0], dict):
                connection = conn_list[0]
            else:
                connection = {}
        conn_type = connection.get('class') or connection.get('connection_type') or 'N/A'
        conn_server = connection.get('server', 'N/A') or 'N/A'
        conn_db = connection.get('dbname', 'N/A') or 'N/A'
        
        # Tables and fields/columns
        tables = []
        if ds and isinstance(ds.get('tables'), list):
            tables = [t for t in ds.get('tables', []) if isinstance(t, dict)]
        elif isinstance(self.metadata.get('tables'), list):
            tables = [t for t in self.metadata.get('tables', []) if isinstance(t, dict)]
        
        # Collect fields/columns from various shapes
        fields = []
        # Root-level columns list
        root_cols = self.metadata.get('columns', [])
        if isinstance(root_cols, list):
            fields.extend([c for c in root_cols if isinstance(c, dict)])
        # Datasource-level columns list
        if ds and isinstance(ds.get('columns'), list):
            fields.extend([c for c in ds.get('columns', []) if isinstance(c, dict)])
        # Columns nested under tables
        for table in tables:
            t_cols = table.get('columns') or table.get('fields') or []
            if isinstance(t_cols, list):
                fields.extend([c for c in t_cols if isinstance(c, dict)])
        
        # Deduplicate fields by name/id to avoid double counting
        seen_keys = set()
        dedup_fields = []
        for f in fields:
            key = (str(f.get('id', f.get('name', ''))).lower(), str(f.get('table', '')).lower())
            if key not in seen_keys:
                seen_keys.add(key)
                dedup_fields.append(f)
        
        # Calculated fields detection
        calc_count = 0
        lod_count = 0
        for f in dedup_fields:
            try:
                is_calc = f.get('is_calculated') or (isinstance(f.get('calculation'), dict) and any(v for v in f.get('calculation', {}).values()))
                if is_calc:
                    calc_count += 1
                    # naive LOD detection from formula text if present
                    formula = ''
                    if isinstance(f.get('calculation'), dict):
                        for v in f.get('calculation', {}).values():
                            if isinstance(v, str) and v.strip():
                                formula = v
                                break
                    elif isinstance(f.get('calculation'), str):
                        formula = f.get('calculation')
                    up = str(formula).upper()
                    if any(tok in up for tok in ['FIXED', 'INCLUDE', 'EXCLUDE']):
                        lod_count += 1
            except Exception:
                continue
        
        # SQL metrics (Initial SQL and Custom SQL)
        # Gather sql_queries if present
        sql_queries = self.metadata.get('sql_queries', []) if isinstance(self.metadata.get('sql_queries'), list) else []
        # Count initial SQL from sql_queries and connections
        initial_sql = sum(1 for q in sql_queries if isinstance(q, dict) and q.get('type') == 'initial_sql')
        # Include connections-level initial_sql if available
        connections: List[Dict[str, Any]] = []
        conn_list = self.metadata.get('connections')
        if isinstance(conn_list, list):
            connections = [c for c in conn_list if isinstance(c, dict)]
        elif isinstance(connection, dict) and connection:
            connections = [connection]
        alt_conn = self.metadata.get('connection_info')
        if isinstance(alt_conn, list):
            connections.extend([c for c in alt_conn if isinstance(c, dict)])
        # Count non-empty initial_sql attributes
        for c in connections:
            try:
                if isinstance(c.get('initial_sql'), str) and c.get('initial_sql').strip():
                    initial_sql += 1
            except Exception:
                pass

        # Custom SQL dedup signatures
        def _norm(s: str) -> str:
            return ' '.join(s.split()).lower()
        custom_sql_signatures: Set[str] = set()
        # From sql_queries list
        for q in sql_queries:
            try:
                if q.get('type') == 'custom_sql':
                    sql_txt = (q.get('sql') or q.get('query') or '').strip()
                    name_txt = str(q.get('name', '')).strip()
                    if sql_txt:
                        custom_sql_signatures.add('sql:' + _norm(sql_txt))
                    elif name_txt:
                        custom_sql_signatures.add('name:' + _norm(name_txt))
            except Exception:
                continue
        # From datasource-level custom_sql
        if ds and isinstance(ds.get('custom_sql'), dict):
            cs = (ds.get('custom_sql', {}).get('sql') or '').strip()
            if cs:
                custom_sql_signatures.add('sql:' + _norm(cs))
        # From tables marked as custom sql
        for t in tables:
            try:
                is_cs = str(t.get('type', '')).lower() == 'custom sql' or bool(t.get('is_custom_sql'))
                if is_cs:
                    body = (t.get('definition') or t.get('sql_query') or t.get('sql') or t.get('query') or '').strip()
                    name = str(t.get('name', '')).strip()
                    if body:
                        custom_sql_signatures.add('sql:' + _norm(body))
                    elif name:
                        custom_sql_signatures.add('name:' + _norm(name))
            except Exception:
                continue
        # From relationships via helper
        for sig in self._collect_custom_sql_signatures_from_relationships():
            custom_sql_signatures.add(sig)
        custom_sql = len(custom_sql_signatures)
        
        # Add datasource-specific metrics
        summary.extend([
            # Connection
            {"Category": "Connection", "Metric": "Type", "Value": conn_type if conn_type else 'N/A'},
            {"Category": "Connection", "Metric": "Server", "Value": conn_server},
            {"Category": "Connection", "Metric": "Database", "Value": conn_db},
            
            # Extract
            {"Category": "Extract", "Metric": "Is Extract", "Value": 'Yes' if extract_info.get('has_extract', False) else 'No'},
            {"Category": "Extract", "Metric": "Refreshable", "Value": 'Yes' if extract_info.get('is_refreshable', False) else 'No'},
            
            # Content
            {"Category": "Data", "Metric": "Data Sources", "Value": 1},
            {"Category": "Data", "Metric": "Tables", "Value": len(tables)},
            {"Category": "Data", "Metric": "Columns", "Value": len(dedup_fields)},
            {"Category": "Calculations", "Metric": "Total", "Value": calc_count},
            {"Category": "Calculations", "Metric": "LOD Calculations", "Value": lod_count},

            # SQL Queries
            {"Category": "SQL Queries", "Metric": "Initial SQL", "Value": initial_sql},
            {"Category": "SQL Queries", "Metric": "Custom SQL", "Value": custom_sql},
            
            # Metadata
            {"Category": "Metadata", "Metric": "Created", "Value": datasource_info.get('created', 'N/A')},
            {"Category": "Metadata", "Metric": "Modified", "Value": datasource_info.get('modified', 'N/A')},
            {"Category": "Metadata", "Metric": "Owner", "Value": datasource_info.get('owner', {}).get('name', 'N/A')}
        ])
        
        return summary
    
    def _prepare_combined_summary(self) -> List[Dict[str, Any]]:
        """Prepare summary data for combined workbooks/datasources."""
        summary = []
        
        # Get combined metadata
        workbooks = self.metadata.get('workbooks', [])
        datasources = self.metadata.get('datasources', [])
        
        # Calculate totals
        total_worksheets = sum(len(wb.get('worksheets', [])) for wb in workbooks)
        total_dashboards = sum(len(wb.get('dashboards', [])) for wb in workbooks)
        
        # Data source counts
        total_datasources = len(datasources)
        total_extracts = sum(1 for ds in datasources if ds.get('extract', {}).get('has_extract', False))

        # SQL metrics across combined
        initial_sql_total = 0
        custom_sql_signatures_all: Set[str] = set()
        # Elements metrics across combined
        total_sets = 0

        def _norm(s: str) -> str:
            return ' '.join(s.split()).lower()

        # Helper to collect custom SQL signatures from relationships list
        def _collect_sigs_from_relationships(rels: Any) -> Set[str]:
            sigs: Set[str] = set()
            if not isinstance(rels, list):
                return sigs
            def extract_sql(rel: Dict[str, Any]) -> Optional[str]:
                candidates_keys = ['custom_sql', 'custom_sql_query', 'sql', 'query', 'sql_query', 'text']
                for k in candidates_keys:
                    v = rel.get(k)
                    if isinstance(v, str) and v.strip():
                        return v.strip()
                    if isinstance(v, dict):
                        inner = v.get('text') or v.get('sql') or v.get('query')
                        if isinstance(inner, str) and inner.strip():
                            return inner.strip()
                for node_key in ['left', 'right', 'primary', 'foreign', 'from', 'to']:
                    node = rel.get(node_key)
                    if isinstance(node, dict):
                        for k in candidates_keys:
                            v = node.get(k)
                            if isinstance(v, str) and v.strip():
                                return v.strip()
                conds = rel.get('conditions') or rel.get('clauses')
                if isinstance(conds, list):
                    for c in conds:
                        if isinstance(c, dict):
                            for side in ['left', 'right']:
                                v = c.get(side)
                                if isinstance(v, str) and ('select' in v.lower() or 'with ' in v.lower()):
                                    return v.strip()
                                if isinstance(v, dict):
                                    for k in ['custom_sql', 'custom_sql_query', 'sql', 'query', 'sql_query', 'text']:
                                        iv = v.get(k)
                                        if isinstance(iv, str) and iv.strip():
                                            return iv.strip()
                return None
            for rel in rels:
                if not isinstance(rel, dict):
                    continue
                sql = extract_sql(rel)
                if sql:
                    sigs.add('sql:' + _norm(sql))
                else:
                    name = str(rel.get('name', '')).strip()
                    rtype = str(rel.get('type', '')).strip().lower()
                    if ('custom sql' in name.lower() or 'custom_sql' in name.lower() or rtype in ('text','custom_sql','custom-sql')):
                        sigs.add('name:' + _norm(name or rtype))
            return sigs

        # Aggregate from workbooks
        for wb in (workbooks or []):
            if not isinstance(wb, dict):
                continue
            sql_q = wb.get('sql_queries', [])
            if isinstance(sql_q, list):
                initial_sql_total += sum(1 for q in sql_q if isinstance(q, dict) and q.get('type') == 'initial_sql')
                for q in sql_q:
                    if isinstance(q, dict) and q.get('type') == 'custom_sql':
                        sql_txt = (q.get('sql') or q.get('query') or '').strip()
                        name_txt = str(q.get('name', '')).strip()
                        if sql_txt:
                            custom_sql_signatures_all.add('sql:' + _norm(sql_txt))
                        elif name_txt:
                            custom_sql_signatures_all.add('name:' + _norm(name_txt))
            # Sets per workbook
            try:
                sets_list = wb.get('sets', [])
                if isinstance(sets_list, list):
                    total_sets += sum(1 for s in sets_list if isinstance(s, dict))
            except Exception:
                pass
            # connections initial_sql
            conns = wb.get('connections') or []
            if isinstance(conns, list):
                for c in conns:
                    if isinstance(c, dict) and isinstance(c.get('initial_sql'), str) and c.get('initial_sql').strip():
                        initial_sql_total += 1
            # relationships
            custom_sql_signatures_all |= _collect_sigs_from_relationships(wb.get('relationships'))

        # Aggregate from datasources
        for ds in (datasources or []):
            if not isinstance(ds, dict):
                continue
            sql_q = ds.get('sql_queries', [])
            if isinstance(sql_q, list):
                initial_sql_total += sum(1 for q in sql_q if isinstance(q, dict) and q.get('type') == 'initial_sql')
                for q in sql_q:
                    if isinstance(q, dict) and q.get('type') == 'custom_sql':
                        sql_txt = (q.get('sql') or q.get('query') or '').strip()
                        name_txt = str(q.get('name', '')).strip()
                        if sql_txt:
                            custom_sql_signatures_all.add('sql:' + _norm(sql_txt))
                        elif name_txt:
                            custom_sql_signatures_all.add('name:' + _norm(name_txt))
            conns = ds.get('connections') or []
            if isinstance(conns, list):
                for c in conns:
                    if isinstance(c, dict) and isinstance(c.get('initial_sql'), str) and c.get('initial_sql').strip():
                        initial_sql_total += 1
            # datasource-level custom_sql
            if isinstance(ds.get('custom_sql'), dict):
                cs = (ds.get('custom_sql', {}).get('sql') or '').strip()
                if cs:
                    custom_sql_signatures_all.add('sql:' + _norm(cs))
            # tables
            for t in ds.get('tables', []) or []:
                if not isinstance(t, dict):
                    continue
                is_cs = str(t.get('type', '')).lower() == 'custom sql' or bool(t.get('is_custom_sql'))
                if is_cs:
                    body = (t.get('definition') or t.get('sql_query') or t.get('sql') or t.get('query') or '').strip()
                    name = str(t.get('name', '')).strip()
                    if body:
                        custom_sql_signatures_all.add('sql:' + _norm(body))
                    elif name:
                        custom_sql_signatures_all.add('name:' + _norm(name))
            # relationships
            custom_sql_signatures_all |= _collect_sigs_from_relationships(ds.get('relationships'))

        custom_sql_total = len(custom_sql_signatures_all)
        
        # Add combined metrics
        summary.extend([
            # Counts
            {"Category": "Counts", "Metric": "Workbooks", "Value": len(workbooks)},
            {"Category": "Counts", "Metric": "Worksheets", "Value": total_worksheets},
            {"Category": "Counts", "Metric": "Dashboards", "Value": total_dashboards},
            
            # Data
            {"Category": "Data", "Metric": "Data Sources", "Value": total_datasources},
            {"Category": "Data", "Metric": "Extracts", "Value": total_extracts},
            {"Category": "Data", "Metric": "Live Connections", "Value": total_datasources - total_extracts},

            # SQL Queries (Totals across combined set)
            {"Category": "SQL Queries", "Metric": "Initial SQL", "Value": initial_sql_total},
            {"Category": "SQL Queries", "Metric": "Custom SQL", "Value": custom_sql_total},
            
            # Elements
            {"Category": "Elements", "Metric": "Sets", "Value": total_sets},
            
            # Analysis
            {"Category": "Analysis", "Metric": "Unique Tables", "Value": len(set(
                f"{t.get('schema', '')}.{t.get('name', '')}"
                for ds in datasources
                for t in ds.get('tables', [])
            ))},
            
            # Metadata
            {"Category": "Metadata", "Metric": "Generated", "Value": datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
        ])
        
        return summary
    
    def _get_valid_items(self, key: str) -> List[Dict]:
        """Helper to get a list of valid items from metadata."""
        items = self.metadata.get(key, [])
        return [item for item in items if isinstance(item, dict)]
    
    def _prepare_calculations(self) -> List[Dict[str, Any]]:
        """
        Prepare the Calculations sheet data.
        
        Returns:
            List of dictionaries containing calculation information
        """
        try:
            calculations = self._get_calculations()
            result = []
            
            for calc in calculations:
                if not isinstance(calc, dict):
                    continue
                    
                # Get basic calculation info
                name = self._get_safe_value(calc, 'name', 'Unnamed Calculation')
                formula = self._get_safe_value(calc, 'formula', '')
                calc_type = self._get_safe_value(calc, 'calc_type', 'Regular')
                data_type = self._get_safe_value(calc, 'data_type', 'Unknown')
                
                # Get aggregation with fallback
                aggregation = self._get_safe_value(calc, 'aggregation', 'None')
                if aggregation == 'None' and 'AGG(' in formula.upper():
                    # Try to extract aggregation from formula if not explicitly set
                    agg_match = re.search(r'AGG\s*\(\s*([\w\s]+?)\s*[,\)]', formula, re.IGNORECASE)
                    if agg_match:
                        aggregation = agg_match.group(1).strip()
                
                # Get used in information
                used_in = calc.get('used_in', [])
                if not isinstance(used_in, list):
                    used_in = [str(used_in)] if used_in else []
                used_in = [str(item) for item in used_in if item]
                
                # Get additional metadata
                is_table_calc = calc.get('is_table_calc', calc_type == 'Table')
                is_aggregate = calc.get('is_aggregate', aggregation != 'None')
                
                # Create calculation data dictionary
                calc_data = {
                    'Name': name,
                    'Formula': formula,
                    'Type': calc_type,
                    'Data Type': data_type,
                    'Aggregation': aggregation,
                    'Is Table Calculation': 'Yes' if is_table_calc else 'No',
                    'Is Aggregate': 'Yes' if is_aggregate else 'No',
                    'Used In': ', '.join(used_in) if used_in else 'Not Used',
                    'Used In Count': len(used_in),
                    'Description': self._get_safe_value(calc, 'description', ''),
                    'Created': self._get_safe_value(calc, 'created', 'N/A'),
                    'Last Modified': self._get_safe_value(calc, 'modified', 'N/A')
                }
                
                # Add any additional fields that might be present
                for key, value in calc.items():
                    if key not in calc_data and key not in ['name', 'formula', 'calc_type', 
                                                          'data_type', 'aggregation', 'used_in', 
                                                          'description', 'created', 'modified']:
                        calc_data[key] = value
                
                result.append(calc_data)
            
            # Sort by calculation type and then by name
            result.sort(key=lambda x: (x['Type'], x['Name'].lower()))
            
            self._log_debug_info(f"Prepared {len(result)} calculations")
            return result
            
        except Exception as e:
            error_msg = f"Error preparing calculations: {str(e)}"
            logger.error(error_msg, exc_info=True)
            return [{
                'Name': 'Error',
                'Formula': error_msg,
                'Type': 'Error',
                'Data Type': 'String',
                'Aggregation': 'None',
                'Is Table Calculation': 'No',
                'Is Aggregate': 'No',
                'Used In': '',
                'Used In Count': 0,
                'Description': 'Error occurred while preparing calculations',
                'Created': 'N/A',
                'Last Modified': 'N/A'
            }]
    
    def _prepare_workbooks(self) -> List[Dict[str, Any]]:
        """
        Prepare the Workbooks sheet data (for combined view).
        
        Returns:
            List of dictionaries containing workbook information
        """
        try:
            if self.object_type.lower() != 'combined':
                return [{"Category": "Info", "Message": "Workbook list is only available in combined view."}]
                
            workbooks = self.metadata.get('workbooks', [])
            if not isinstance(workbooks, list):
                return [{"Category": "Error", "Message": "No workbooks found in combined metadata."}]
            
            result = []
            for wb in workbooks:
                if not isinstance(wb, dict):
                    continue
                    
                wb_info = wb.get('workbook_info', {})
                if not isinstance(wb_info, dict):
                    wb_info = {}
                
                # Extract worksheets, dashboards, stories
                worksheets = [ws for ws in wb.get('worksheets', []) if isinstance(ws, dict)]
                dashboards = [db for db in wb.get('dashboards', []) if isinstance(db, dict)]
                stories = [s for s in wb.get('stories', []) if isinstance(s, dict)]
                
                # Get unique datasources and their types
                datasources = self._get_unique_datasources(wb.get('datasources', []))
                
                # Get extract information
                extracts = [ds for ds in datasources if ds.get('extract', {}).get('has_extract', False)]
                
                # Get calculations
                calculations = []
                for calc in wb.get('calculations', []):
                    if isinstance(calc, dict) and any(v not in (None, "") for v in calc.values()):
                        calculations.append(calc)
                
                # Create workbook data dictionary
                wb_data = {
                    'Workbook Name': wb_info.get('name', 'Unnamed Workbook'),
                    'File Path': wb_info.get('path', 'N/A'),
                    'Type': wb_info.get('type', 'Workbook'),
                    'Worksheets': len(worksheets),
                    'Dashboards': len(dashboards),
                    'Stories': len(stories),
                    'Data Sources': len(datasources),
                    'Extract Data Sources': len(extracts),
                    'Live Data Sources': len(datasources) - len(extracts),
                    'Calculations': len(calculations),
                    'Parameters': len([p for p in wb.get('parameters', []) if isinstance(p, dict)]),
                    'Size (KB)': wb_info.get('size_kb', 'N/A'),
                    'Created': wb_info.get('created', 'N/A'),
                    'Last Modified': wb_info.get('modified', 'N/A'),
                    'Author': wb_info.get('author', 'N/A'),
                    'Description': wb_info.get('description', ''),
                    'Version': wb_info.get('version', 'N/A')
                }
                
                # Add any additional fields from workbook info
                for key, value in wb_info.items():
                    if key not in wb_data and key not in ['name', 'path', 'type', 'size_kb', 
                                                         'created', 'modified', 'author', 
                                                         'description', 'version']:
                        wb_data[key] = value
                
                result.append(wb_data)
            
            # Sort by workbook name
            result.sort(key=lambda x: x['Workbook Name'].lower())
            
            self._log_debug_info(f"Prepared information for {len(result)} workbooks")
            return result
            
        except Exception as e:
            error_msg = f"Error preparing workbooks data: {str(e)}"
            logger.error(error_msg, exc_info=True)
            return [{
                'Workbook Name': 'Error',
                'File Path': 'N/A',
                'Type': 'Error',
                'Error': error_msg
            }]
    
    def _get_calculations(self) -> List[Dict[str, Any]]:
        """Extract and process calculations from metadata."""
        calculations = []
        seen_calculations = set()  # Track unique calculations
        
        for calc in self.metadata.get('calculations', []):
            if not isinstance(calc, dict):
                continue
            
            # Skip empty calculations
            if not any(v not in (None, "", []) for v in calc.values()):
                continue
                
            # Get formula and normalize it for comparison
            formula = str(calc.get('formula', '')).strip().upper()
            if not formula:
                continue
                
            # Skip if we've seen this formula before
            if formula in seen_calculations:
                continue
            seen_calculations.add(formula)
            
            # Add calculation type based on formula content
            calc_type = 'LOD' if any(kw in formula for kw in ['FIXED', 'INCLUDE', 'EXCLUDE']) else 'Regular'
            calc['calc_type'] = calc_type
            calculations.append(calc)
            
        return calculations
    
    def _get_unique_datasources(self, datasources=None) -> List[Dict[str, Any]]:
        """Extract unique datasources from metadata."""
        if datasources is None:
            datasources = self.metadata.get('datasources', [])
            
        unique_datasources = []
        unique_keys = set()
        
        for ds in datasources:
            if not isinstance(ds, dict):
                continue
                
            # Skip empty datasources
            if not any(v not in (None, "", []) for v in ds.values()):
                continue
                
            # Get connection details with proper defaults
            conn = ds.get('connection', {})
            if not isinstance(conn, dict):
                conn = {}
            
            # Normalize the connection key components
            name = str(ds.get('name', '')).strip().lower()
            server = str(conn.get('server', '')).strip().lower()
            dbname = str(conn.get('dbname', '')).strip().lower()
            schema = str(conn.get('schema', '')).strip().lower()
            
            # Create a unique key for this datasource
            conn_key = (name, server, dbname, schema)
            
            # Only process if we have enough information to identify the datasource
            if any(conn_key) and conn_key not in unique_keys:
                unique_keys.add(conn_key)
                # Add connection type information
                ds['connection_type'] = conn.get('class', 'Unknown')
                unique_datasources.append(ds)
        
        return unique_datasources
    
    def _analyze_tables_columns(self, worksheets: List[Dict[str, Any]]) -> Tuple[Set[str], Set[str]]:
        """Analyze tables and columns across worksheets."""
        tables = set()
        columns = set()
        
        for ws in worksheets:
            # Analyze tables
            if 'tables' in ws and isinstance(ws['tables'], list):
                for table in ws['tables']:
                    if isinstance(table, dict) and 'name' in table:
                        tables.add(table['name'])
            
            # Analyze columns
            # Prefer 'used_columns' (our extractor populates this), but fall back to 'columns'
            col_list = None
            if isinstance(ws.get('used_columns'), list):
                col_list = ws.get('used_columns')
            elif isinstance(ws.get('columns'), list):
                col_list = ws.get('columns')
            if col_list:
                for col in col_list:
                    if isinstance(col, dict):
                        name = col.get('name') or col.get('caption')
                        if name:
                            columns.add(name)
        
        return tables, columns
