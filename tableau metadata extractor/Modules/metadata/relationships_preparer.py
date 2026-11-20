"""
Relationships Preparer Module

Contains the preparer for the Relationships sheet in the Excel export.
"""

from typing import Dict, List, Any, Optional, Set, Tuple
from .base_preparer import BasePreparer
import logging
import re

logger = logging.getLogger(__name__)

# Module-level helpers for consistent sanitization and operator handling
def _sanitize_col(val: Any) -> str:
     """Return a cleaned column name or 'N/A' when the token is an operator/boolean connector or empty."""
     try:
         s = '' if val is None else str(val).strip().strip('[]')
         if not s:
             return 'N/A'
         token = s.upper()
         if token in {'=', '==', '!=', '<>', '>', '<', '>=', '<=', 'AND', 'OR', '&&', '||'}:
             return 'N/A'
         return s
     except Exception:
         return 'N/A'

def _op_is_boolean(op: Any) -> bool:
     """Detect boolean connectors that join conditions rather than compare fields."""
     try:
         return str(op).strip().upper() in {'AND', 'OR', '&&', '||'}
     except Exception:
         return False

def _looks_like_sql(val: Any) -> bool:
    """Heuristic to detect if a string contains SQL text (SELECT/WITH).
    Returns True if it looks like SQL, else False.
    """
    try:
        s = '' if val is None else str(val).strip().lower()
        if not s:
            return False
        # common starters within Tableau custom SQL
        if 'select ' in s:
            return True
        if s.startswith('with ') or '\nwith ' in s or '\nselect ' in s:
            return True
        return False
    except Exception:
        return False

class RelationshipsPreparer(BasePreparer):
    """
    Preparer for the Relationships sheet.
    Handles the preparation of relationship information for the Excel export.
    """
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare relationship information for the Excel export.
        
        Returns:
            List of dictionaries containing relationship information
        """
        self._log_debug_info("Starting relationships data preparation")
        try:
            raw_rels = self.metadata.get('relationships', []) if isinstance(self.metadata, dict) else []
            in_count = len(raw_rels) if isinstance(raw_rels, list) else 0
            logger.info(f"RelationshipsPreparer: incoming relationships={in_count}")
        except Exception:
            pass
        
        try:
            result = []
            
            # Get relationships from metadata
            relationships = self.metadata.get('relationships', [])
            if not isinstance(relationships, list):
                # Normalize invalid type to empty list so we still produce a placeholder row
                self._log_debug_info("Relationships field not a list; normalizing to empty list for placeholder")
                relationships = []
                
            # Track processed relationships to avoid duplicates
            processed_relationships = set()
            relationship_count = 0
            
            # Debug: Log the raw relationships data
            self._log_debug_info(f"Raw relationships data: {relationships}")
            
            for rel_idx, rel in enumerate(relationships):
                if not isinstance(rel, dict):
                    continue
                    
                # Get basic relationship info
                rel_id = self._get_safe_value(rel, 'id', f'rel_{rel_idx}')
                rel_name = self._get_safe_value(rel, 'name', f'Relationship_{rel_idx}')
                rel_type = self._get_safe_value(rel, 'type', 'relationship').lower()
                
                # Get the worksheet context if available
                worksheet_name = 'N/A'
                if 'worksheet' in rel and isinstance(rel['worksheet'], dict):
                    worksheet_name = self._get_safe_value(rel['worksheet'], 'name', 'N/A')
                
                # Process the relationship based on its type
                # Treat any type that contains 'join' (e.g., 'inner_join', 'left_join') as a join
                is_join_like = (
                    rel_type == 'join' or ('join' in rel_type) or
                    (isinstance(rel.get('clauses'), list) and rel.get('clauses')) or
                    (isinstance(rel.get('join_conditions'), list) and rel.get('join_conditions'))
                )
                if is_join_like:
                    self._process_join_relationship(rel, rel_id, rel_name, worksheet_name, result, processed_relationships, relationship_count)
                elif rel_type == 'relationship':
                    self._process_relationship(rel, rel_id, rel_name, worksheet_name, result, processed_relationships, relationship_count)
                else:
                    # Try to handle unknown types as relationships
                    self._process_relationship(rel, rel_id, rel_name, worksheet_name, result, processed_relationships, relationship_count)
                
                relationship_count += 1
                
                # Log progress for large numbers of relationships
                if (relationship_count % 20) == 0:
                    self._log_debug_info(f"Processed {relationship_count} relationships so far...")
            
            self._log_debug_info(f"Completed processing {relationship_count} relationships")
            
            # If no relationships were found, try to emit rows for any Custom SQL found in metadata
            if not result:
                try:
                    sql_list = self._collect_all_custom_sql()
                except Exception:
                    sql_list = []
                if sql_list:
                    self._log_debug_info(f"No relationships found, but found {len(sql_list)} Custom SQL entries; emitting SQL-only rows")
                    for sql_text in sql_list:
                        # Relationships sheet schema with Custom SQL filled and other fields empty
                        result.append({
                            'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                            'File Type': self.file_type,
                            'Relationship ID': '',
                            'Relationship Name': '',
                            'Source Table': '',
                            'Target Table': '',
                            'Cardinality': '',
                            'Source column': '',
                            'Target column': '',
                            'Operation': '',
                            '_Custom SQL Query': sql_text,
                        })
                else:
                    # Maintain previous placeholder behavior if absolutely nothing is available
                    self._log_debug_info("No valid relationships or Custom SQL found, adding placeholder")
                    result.append({
                        'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                        'File Type': self.file_type,
                        'Relationship ID': 'N/A',
                        'Relationship Name': 'No relationships found',
                        'Source Table': 'N/A',
                        'Target Table': 'N/A',
                        'Cardinality': 'N/A',
                        'Source column': 'N/A',
                        'Target column': 'N/A',
                        'Operation': 'N/A'
                    })
            # Ensure any remaining Custom SQL in metadata is represented as SQL-only rows
            try:
                all_sqls = set()
                try:
                    for row in result:
                        for k in ('_Custom SQL Query','Custom SQL'):
                            v = row.get(k)
                            if isinstance(v, str) and v.strip():
                                all_sqls.add(v.strip())
                except Exception:
                    pass
                extra_sqls = []
                try:
                    sql_list2 = self._collect_all_custom_sql()
                except Exception:
                    sql_list2 = []
                for s in sql_list2:
                    if isinstance(s, str) and s.strip() and s.strip() not in all_sqls:
                        extra_sqls.append(s.strip())
                if extra_sqls:
                    for sql_text in extra_sqls:
                        result.append({
                            'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                            'File Type': self.file_type,
                            'Relationship ID': '',
                            'Relationship Name': '',
                            'Source Table': '',
                            'Target Table': '',
                            'Cardinality': '',
                            'Source column': '',
                            'Target column': '',
                            'Operation': '',
                            '_Custom SQL Query': sql_text,
                        })
            except Exception:
                pass
            try:
                # Filter out rows where 'Relationship Name' is 'Table Connection'
                filtered_result = [row for row in result if row.get('Relationship Name') != 'Table Connection']
                logger.info(f"RelationshipsPreparer: prepared rows={len(result)}, after filtering 'Table Connection': {len(filtered_result)}")
                return filtered_result
            except Exception as e:
                logger.error(f"Error filtering relationships: {str(e)}")
                return result
            
        except Exception as e:
            logger.error(f"Error preparing relationships data: {str(e)}", exc_info=True)
            # Return a minimal relationship row with error information
            return [{
                'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                'File Type': self.file_type,
                'Relationship ID': 'ERROR',
                'Relationship Name': f'Error: {str(e)[:100]}',
                'Source Table': 'N/A',
                'Target Table': 'N/A',
                'Cardinality': 'N/A',
                'Source column': 'N/A',
                'Target column': 'N/A',
                'Operation': 'N/A'
            }]
    
    def _process_join_relationship(self, rel: Dict, rel_id: str, rel_name: str, worksheet_name: str, 
                                 result: List[Dict], processed_relationships: Set, relationship_count: int) -> None:
        """Process a join relationship."""
        # Get join information
        join_type = self._get_safe_value(rel, 'join_type', None)
        join_type_detected = False
        if not join_type:
            join_type = 'Detected'
            join_type_detected = True
        else:
            join_type = str(join_type).title()
        join_operator = self._get_safe_value(rel, 'operator', 'N/A')
        # Local helpers
        def _sanitize_col(val: Any) -> str:
            try:
                s = '' if val is None else str(val).strip().strip('[]')
                if not s:
                    return 'N/A'
                token = s.upper()
                if token in {'=', '==', '!=', '<>', '>', '<', '>=', '<=', 'AND', 'OR', '&&', '||'}:
                    return 'N/A'
                return s
            except Exception:
                return 'N/A'
        def _op_is_boolean(op: Any) -> bool:
            try:
                return str(op).strip().upper() in {'AND', 'OR', '&&', '||'}
            except Exception:
                return False
        # Cardinality, if provided on the join object
        join_cardinality_raw = self._get_safe_value(rel, 'cardinality', None)
        join_cardinality = self._normalize_cardinality(join_cardinality_raw) if join_cardinality_raw else 'N/A'
        if join_cardinality == 'N/A':
            # Fallback to left/right cardinality hints if present
            left_c = rel.get('left_cardinality') or rel.get('from_cardinality')
            right_c = rel.get('right_cardinality') or rel.get('to_cardinality')
            if left_c or right_c:
                join_cardinality = self._normalize_cardinality({'left': left_c, 'right': right_c})
        
        # Process join clauses
        clauses = rel.get('clauses', [])
        if not isinstance(clauses, list):
            clauses = []

        # Also support alternative shape: 'join_conditions' with left/right table+column
        join_conditions = rel.get('join_conditions', [])
        if not isinstance(join_conditions, list):
            join_conditions = []

        # Fallback: if no explicit clauses AND no join_conditions, attempt to use primary/foreign tables and columns
        if not clauses and not join_conditions:
            # Read primary/foreign tables and columns
            p_table = self._get_safe_value(rel, 'primary_table', None) or self._get_safe_value(rel, 'from_table', None)
            f_table = self._get_safe_value(rel, 'foreign_table', None) or self._get_safe_value(rel, 'to_table', None)
            p_cols = rel.get('primary_columns', [])
            if not isinstance(p_cols, list):
                p_cols = [p_cols] if p_cols else []
            f_cols = rel.get('foreign_columns', [])
            if not isinstance(f_cols, list):
                f_cols = [f_cols] if f_cols else []

            # If still missing, try generic left/right keys
            if not p_table:
                p_table = self._get_nested_value(rel, ['left', 'table'], None) or 'Detected'
            if not f_table:
                f_table = self._get_nested_value(rel, ['right', 'table'], None) or 'Detected'

            # Determine columns
            p_col = p_cols[0] if p_cols else self._get_nested_value(rel, ['left', 'column'], '') or ''
            f_col = f_cols[0] if f_cols else self._get_nested_value(rel, ['right', 'column'], '') or ''
            try:
                logger.debug(f"[RelationshipsPreparer] Join fallback cols: raw p_col='{p_col}', f_col='{f_col}'")
            except Exception:
                pass

            # Choose operation from first available condition or fallback to top-level
            op_symbol = None
            try:
                conds = rel.get('conditions')
                if isinstance(conds, list) and conds:
                    c0 = conds[0] if isinstance(conds[0], dict) else None
                    if c0:
                        op_symbol = c0.get('operator')
            except Exception:
                pass
            if not op_symbol or str(op_symbol).strip() == '':
                op_symbol = join_operator if join_operator and join_operator != 'N/A' else '='
            # Ignore boolean connectors; they combine conditions, not the comparison op
            if _op_is_boolean(op_symbol):
                op_symbol = '='
            try:
                logger.debug(f"[RelationshipsPreparer] Join fallback operator resolved to '{op_symbol}' (raw join_operator='{join_operator}')")
            except Exception:
                pass
            operation_map = {
                '=': 'Equal to', '<>': 'Not equal to', '>': 'Greater than', '<': 'Less than', '>=': 'Greater than or equal to',
                '<=': 'Less than or equal to', '==': 'Equal to', '!=': 'Not equal to', 'LIKE': 'Like', 'NOT LIKE': 'Not like',
                'IN': 'In', 'NOT IN': 'Not in', 'IS NULL': 'Is null', 'IS NOT NULL': 'Is not null'
            }
            operation_text = operation_map.get(op_symbol, 'Equal to' if op_symbol == '=' else (op_symbol or 'N/A'))

            # Extract Custom SQL if present, but do not overwrite table names here.
            # We preserve resolved table names and attach SQL in the output rows so the Excel generator
            # can display it in a dedicated column and only backfill tables when necessary.
            custom_sql_query = self._extract_sql_query(rel, rel_name)
            # Fallback: if extraction produced no SQL body or only a placeholder, try to resolve from tables
            if not _looks_like_sql(custom_sql_query):
                try:
                    resolved_sql = self._resolve_sql_from_tables(p_table, f_table)
                    if _looks_like_sql(resolved_sql):
                        custom_sql_query = resolved_sql
                except Exception:
                    pass
            # If still not real SQL, do not attach a placeholder string
            if not _looks_like_sql(custom_sql_query):
                custom_sql_query = None

            # Deduplication key
            join_key = (
                str(rel_id).lower().strip(),
                str(p_table).lower().strip(),
                str(p_col or '').lower().strip(),
                str(f_table).lower().strip(),
                str(f_col or '').lower().strip(),
                str(op_symbol).lower().strip(),
            )
            if join_key not in processed_relationships:
                processed_relationships.add(join_key)
                # Clean table names to remove proxy IDs, GUID suffixes, or ordinal tails
                p_table_clean = self._clean_table_name(p_table)
                f_table_clean = self._clean_table_name(f_table)
                # Log sanitization differences for columns
                try:
                    sc = _sanitize_col(p_col)
                    tc = _sanitize_col(f_col)
                    if sc == 'N/A' or tc == 'N/A' or sc != (p_col or '') or tc != (f_col or ''):
                        logger.debug(f"[RelationshipsPreparer] Join sanitized cols: p_col_raw='{p_col}' -> '{sc}', f_col_raw='{f_col}' -> '{tc}'")
                except Exception:
                    pass
                join_data = {
                    'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                    'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                    'Relationship ID': rel_id,
                    'Relationship Name': rel_name,
                    'Source Table': p_table_clean if p_table_clean else 'N/A',
                    'Target Table': f_table_clean if f_table_clean else 'N/A',
                    'Cardinality': join_cardinality,
                    'Source column': _sanitize_col(p_col),
                    'Target column': _sanitize_col(f_col),
                    'Operation': operation_text,
                }
                # Preserve Custom SQL for Excel generator to prefer for Source/Target Table
                if custom_sql_query:
                    join_data['_Custom SQL Query'] = custom_sql_query
                    # If Custom SQL is present, leave other fields empty when unknown
                    for _k in ('Source Table','Target Table','Cardinality','Source column','Target column','Operation'):
                        try:
                            if str(join_data.get(_k, '')).strip().upper() in ('N/A','DETECTED'):
                                join_data[_k] = ''
                        except Exception:
                            pass
                join_data['_join_type'] = join_type
                join_data['_worksheet'] = worksheet_name
                join_data['_is_detected'] = any([
                    (str(p_table).strip().lower() == 'detected'),
                    (str(f_table).strip().lower() == 'detected'),
                    join_type_detected,
                ])
                result.append(join_data)

        # If we have explicit join_conditions, emit rows for each
        if join_conditions:
            for jc in join_conditions:
                if not isinstance(jc, dict):
                    continue
                ltab = jc.get('left_table') or jc.get('left') or ''
                lcol = jc.get('left_column') or jc.get('left_field') or jc.get('left') or ''
                rtab = jc.get('right_table') or jc.get('right') or ''
                rcol = jc.get('right_column') or jc.get('right_field') or jc.get('right') or ''
                op = jc.get('operator') or join_operator or '='
                if _op_is_boolean(op):
                    op = '='
                try:
                    logger.debug(f"[RelationshipsPreparer] join_conditions entry: ltab='{ltab}', lcol='{lcol}', rtab='{rtab}', rcol='{rcol}', op='{op}'")
                except Exception:
                    pass
                # Extract Custom SQL if present for this relationship
                custom_sql_query = self._extract_sql_query(rel, rel_name)
                # Fallback from tables if needed
                if not _looks_like_sql(custom_sql_query):
                    try:
                        resolved_sql = self._resolve_sql_from_tables(ltab, rtab)
                        if _looks_like_sql(resolved_sql):
                            custom_sql_query = resolved_sql
                    except Exception:
                        pass
                if not _looks_like_sql(custom_sql_query):
                    custom_sql_query = None
                # Dedup key includes operator
                join_key = (
                    str(rel_id).lower().strip(),
                    str(ltab).lower().strip(),
                    str(lcol or '').lower().strip(),
                    str(rtab).lower().strip(),
                    str(rcol or '').lower().strip(),
                    str(op).lower().strip(),
                )
                if join_key in processed_relationships:
                    continue
                processed_relationships.add(join_key)
                # Operator mapping with normalization
                operation_map = {
                    '=': 'Equal to', '<>': 'Not equal to', '>': 'Greater than', '<': 'Less than', '>=': 'Greater than or equal to',
                    '<=': 'Less than or equal to', '==': 'Equal to', '!=': 'Not equal to', 'LIKE': 'Like', 'NOT LIKE': 'Not like',
                    'IN': 'In', 'NOT IN': 'Not in', 'IS NULL': 'Is null', 'IS NOT NULL': 'Is not null'
                }
                key = str(op).strip()
                key_norm = key.upper() if any(c.isalpha() for c in key) else key
                operation_text = operation_map.get(key_norm, 'Equal to' if key == '=' else (key or 'N/A'))
                # Clean table names
                ltab_clean = self._clean_table_name(ltab)
                rtab_clean = self._clean_table_name(rtab)
                # Log sanitization differences
                try:
                    sc = _sanitize_col(lcol)
                    tc = _sanitize_col(rcol)
                    if sc == 'N/A' or tc == 'N/A' or sc != (lcol or '') or tc != (rcol or ''):
                        logger.debug(f"[RelationshipsPreparer] join_conditions sanitized cols: lcol_raw='{lcol}' -> '{sc}', rcol_raw='{rcol}' -> '{tc}'")
                except Exception:
                    pass
                join_data = {
                    'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                    'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                    'Relationship ID': rel_id,
                    'Relationship Name': rel_name,
                    'Source Table': ltab_clean if ltab_clean else (ltab or 'N/A'),
                    'Target Table': rtab_clean if rtab_clean else (rtab or 'N/A'),
                    'Cardinality': join_cardinality,
                    'Source column': _sanitize_col(lcol),
                    'Target column': _sanitize_col(rcol),
                    'Operation': operation_text,
                }
                if custom_sql_query:
                    join_data['_Custom SQL Query'] = custom_sql_query
                    for _k in ('Source Table','Target Table','Cardinality','Source column','Target column','Operation'):
                        try:
                            if str(join_data.get(_k, '')).strip().upper() in ('N/A','DETECTED'):
                                join_data[_k] = ''
                        except Exception:
                            pass
                join_data['_join_type'] = join_type
                join_data['_worksheet'] = worksheet_name
                join_data['_is_detected'] = any([
                    (str(ltab).strip().lower() == 'detected'),
                    (str(rtab).strip().lower() == 'detected'),
                    join_type_detected,
                ])
                result.append(join_data)

        for clause_idx, clause in enumerate(clauses):
            if not isinstance(clause, dict):
                continue
                
            # Get left and right sides of the join clause
            left = clause.get('left', {})
            right = clause.get('right', {})
            
            # Create a unique key for this join clause
            join_key = (
                str(rel_id).lower().strip(),
                str(left.get('table', '')).lower().strip(),
                str(left.get('column', '')).lower().strip(),
                str(right.get('table', '')).lower().strip(),
                str(right.get('column', '')).lower().strip()
            )
            
            # Skip if we've already processed this join clause
            if join_key in processed_relationships:
                continue
                
            processed_relationships.add(join_key)
            
            # Create the join data dictionary with requested columns
            source_table = self._get_safe_value(left, 'table', getattr(self, 'base_name', 'N/A'))
            target_table = self._get_safe_value(right, 'table', None)
            source_column = self._get_safe_value(left, 'column', '')
            target_column = self._get_safe_value(right, 'column', '')
            try:
                logger.debug(f"[RelationshipsPreparer] clause[{clause_idx}] raw columns: source_column='{source_column}', target_column='{target_column}'")
            except Exception:
                pass
            
            # Extract Custom SQL if present, but do not overwrite Source/Target tables here.
            custom_sql_query = self._extract_sql_query(rel, rel_name)
            # Fallback from tables if needed
            if not _looks_like_sql(custom_sql_query):
                try:
                    resolved_sql = self._resolve_sql_from_tables(source_table, target_table)
                    if _looks_like_sql(resolved_sql):
                        custom_sql_query = resolved_sql
                except Exception:
                    pass
            if not _looks_like_sql(custom_sql_query):
                custom_sql_query = None
            
            # Detection logic for missing fields
            if not source_table:
                source_table = 'Detected'
            if not target_table:
                target_table = 'Detected'
                
            # Extract source column, target column, and operation from expressions
            source_col = 'N/A'
            target_col = 'N/A'
            operation = 'N/A'
            
            # Try to extract from expression structure
            if 'expression' in rel and isinstance(rel['expression'], dict):
                expr = rel['expression']
                # Handle nested expression structure
                if 'expression' in expr and isinstance(expr['expression'], list):
                    for sub_expr in expr['expression']:
                        if isinstance(sub_expr, dict) and 'op' in sub_expr:
                            op = sub_expr.get('op', '')
                            if op in ['=', '<>', '>', '<', '>=', '<=', '==', '!=', 'LIKE', 'NOT LIKE']:
                                operation = op
                                # Look for source and target columns in sub-expressions
                                if 'expression' in sub_expr and isinstance(sub_expr['expression'], list):
                                    cols = []
                                    for e in sub_expr['expression']:
                                        if isinstance(e, dict) and 'op' in e and e['op'].startswith('[') and e['op'].endswith(']'):
                                            cols.append(e['op'][1:-1])  # Remove brackets
                                    if len(cols) >= 2:
                                        source_col = cols[0]
                                        target_col = cols[1]
                                        try:
                                            logger.debug(f"[RelationshipsPreparer] expression-derived: source_col='{source_col}', target_col='{target_col}', operation='{operation}'")
                                        except Exception:
                                            pass
                                        break
            
            # If not found in expression, try to get from left/right columns
            if source_col == 'N/A' and source_column:
                source_col = source_column
            if target_col == 'N/A' and target_column:
                target_col = target_column
                
            # Determine operator for this clause
            clause_operator = clause.get('operator', None)
            if not clause_operator or str(clause_operator).strip() == '':
                clause_operator = join_operator if join_operator and join_operator != 'N/A' else '='
            if _op_is_boolean(clause_operator):
                clause_operator = '='
            # Map the operator to a more readable format
            try:
                logger.debug(f"[RelationshipsPreparer] clause[{clause_idx}] operator resolved to '{clause_operator}'")
            except Exception:
                pass
            operation_map = {
                '=': 'Equal to',
                '<>': 'Not equal to',
                '>': 'Greater than',
                '<': 'Less than',
                '>=': 'Greater than or equal to',
                '<=': 'Less than or equal to',
                '==': 'Equal to',
                '!=': 'Not equal to',
                'LIKE': 'Like',
                'NOT LIKE': 'Not like',
                'IN': 'In',
                'NOT IN': 'Not in',
                'IS NULL': 'Is null',
                'IS NOT NULL': 'Is not null'
            }
            # Normalize for case-insensitive keyword ops
            key = str(clause_operator).strip()
            key_norm = key.upper() if any(c.isalpha() for c in key) else key
            operation_text = operation_map.get(key_norm, 'Equal to' if key == '=' else (key or 'N/A'))

            # Clean table names to remove proxy IDs, GUID suffixes, or ordinal tails
            source_table_clean = self._clean_table_name(source_table)
            target_table_clean = self._clean_table_name(target_table)

            # Build the join data row matching the Relationships sheet schema
            join_data = {
                'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                'Relationship ID': rel_id,
                'Relationship Name': rel_name,
                'Source Table': source_table_clean if source_table_clean else (source_table or 'N/A'),
                'Target Table': target_table_clean if target_table_clean else (target_table or 'N/A'),
                'Cardinality': join_cardinality,
                'Source column': _sanitize_col(source_col if source_col != 'N/A' else (source_column or 'N/A')),
                'Target column': _sanitize_col(target_col if target_col != 'N/A' else (target_column or 'N/A')),
                'Operation': operation_text
            }
            if custom_sql_query:
                join_data['_Custom SQL Query'] = custom_sql_query
                for _k in ('Source Table','Target Table','Cardinality','Source column','Target column','Operation'):
                    try:
                        if str(join_data.get(_k, '')).strip().upper() in ('N/A','DETECTED'):
                            join_data[_k] = ''
                    except Exception:
                        pass
            try:
                sc = join_data['Source column']
                tc = join_data['Target column']
                if sc == 'N/A' or tc == 'N/A' or sc != (source_col if source_col != 'N/A' else (source_column or '')) or tc != (target_col if target_col != 'N/A' else (target_column or '')):
                    logger.debug(f"[RelationshipsPreparer] clause[{clause_idx}] sanitized cols: src_raw='{source_col or source_column}', tgt_raw='{target_col or target_column}' -> src='{sc}', tgt='{tc}'")
            except Exception:
                pass

            # Add debug fields for traceability
            join_data['_join_type'] = join_type
            join_data['_worksheet'] = worksheet_name
            join_data['_is_detected'] = any([
                (str(source_table).strip().lower() == 'detected'),
                (str(target_table).strip().lower() == 'detected'),
                join_type_detected,
            ])

            result.append(join_data)
    
    def _process_relationship(self, rel: Dict, rel_id: str, rel_name: str, worksheet_name: str, 
                            result: List[Dict], processed_relationships: Set, relationship_count: int) -> None:
        """Process a Tableau relationship."""
        try:
            self._log_debug_info(f"Processing relationship: {rel_name} (ID: {rel_id})")
            
            # Get relationship information with fallbacks
            join_type = self._get_safe_value(rel, 'join_type', None)
            join_type_detected = False
            if not join_type:
                join_type = self._get_safe_value(rel, 'type', None)
                if not join_type:
                    join_type = 'Detected'
                    join_type_detected = True
                else:
                    join_type = str(join_type).title()
            else:
                join_type = str(join_type).title()
                
            # Determine cardinality: prefer explicit field, fallback to heuristic
            cardinality = None
            for k in ['cardinality', 'cardinality_type', 'relationship_cardinality']:
                raw = rel.get(k)
                if raw:
                    cardinality = self._normalize_cardinality(raw)
                    break
            # Fallback to left/right hints if still not found
            if not cardinality or cardinality == 'N/A':
                left_c = rel.get('left_cardinality') or rel.get('from_cardinality')
                right_c = rel.get('right_cardinality') or rel.get('to_cardinality')
                if left_c or right_c:
                    cardinality = self._normalize_cardinality({'left': left_c, 'right': right_c})
            if not cardinality or cardinality == 'N/A':
                # Heuristic based on presence of unique keys
                cardinality = 'Many to Many'  # default
                rel_str = str(rel).lower()
                if 'primary_key' in rel_str or 'unique_key' in rel_str:
                    cardinality = 'One to Many'
                    left_str = str(rel.get('left', '')).lower()
                    right_str = str(rel.get('right', '')).lower()
                    if ('primary_key' in left_str or 'unique_key' in left_str) and ('primary_key' in right_str or 'unique_key' in right_str):
                        cardinality = 'One to One'
            
            # Initialize source and target columns and operation
            source_col = 'N/A'
            target_col = 'N/A'
            operation = 'N/A'
            
            # Extract from expression structure if available
            if 'expression' in rel and isinstance(rel['expression'], dict):
                expr = rel['expression']
                # Handle nested expression structure
                if 'expression' in expr and isinstance(expr['expression'], list):
                    for sub_expr in expr['expression']:
                        if isinstance(sub_expr, dict) and 'op' in sub_expr:
                            op = sub_expr.get('op', '')
                            if op in ['=', '<>', '>', '<', '>=', '<=', '==', '!=', 'LIKE', 'NOT LIKE']:
                                operation = op
                                # Look for source and target columns in sub-expressions
                                if 'expression' in sub_expr and isinstance(sub_expr['expression'], list):
                                    cols = []
                                    for e in sub_expr['expression']:
                                        if isinstance(e, dict) and 'op' in e and e['op'].startswith('[') and e['op'].endswith(']'):
                                            cols.append(e['op'][1:-1])  # Remove brackets
                                    if len(cols) >= 2:
                                        source_col = cols[0]
                                        target_col = cols[1]
                                        break
            
            # If not found in expression, try to get from left/right columns
            if source_col == 'N/A' and 'left_column' in rel:
                source_col = rel['left_column']
            if target_col == 'N/A' and 'right_column' in rel:
                target_col = rel['right_column']
            try:
                logger.debug(f"[RelationshipsPreparer] post direct cols: source_col='{source_col}', target_col='{target_col}'")
            except Exception:
                pass
                
            # Determine operator for this relationship
            if not operation or operation == 'N/A':
                try:
                    conds = rel.get('conditions')
                    if isinstance(conds, list) and conds:
                        c0 = conds[0] if isinstance(conds[0], dict) else None
                        if c0:
                            operation = c0.get('operator') or operation
                except Exception:
                    pass
            if not operation or str(operation).strip() == '':
                top_level_op = rel.get('operator') or rel.get('join_operator')
                if _op_is_boolean(top_level_op):
                    operation = '='
                else:
                    operation = top_level_op if top_level_op else '='
            try:
                logger.debug(f"[RelationshipsPreparer] operation resolved to '{operation}'")
            except Exception:
                pass
            
            # Ensure boolean connectors never surface as the comparison operation
            if _op_is_boolean(operation):
                operation = '='
            
            # Try to extract relationship data from different possible structures
            primary_table = self._get_safe_value(rel, 'primary_table', None)
            foreign_table = self._get_safe_value(rel, 'foreign_table', None)
            source_table_detected = False
            target_table_detected = False
            if not primary_table:
                primary_table = self._get_safe_value(rel, 'from_table', None)
                if not primary_table:
                    # Additional resolution attempts for source table
                    candidates = []
                    # Common nested structures
                    candidates.append(self._get_nested_value(rel, ['left', 'table'], None))
                    candidates.append(self._get_nested_value(rel, ['primary', 'table'], None))
                    candidates.append(self._get_nested_value(rel, ['from', 'table'], None))
                    # Table mappings structures
                    if isinstance(rel.get('table_mappings'), list):
                        for m in rel.get('table_mappings', []):
                            if not isinstance(m, dict):
                                continue
                            role = str(m.get('role', m.get('side', ''))).lower()
                            if role in ('primary', 'left', 'from', 'source'):
                                candidates.append(m.get('table'))
                    # First non-empty candidate
                    primary_table = next((c for c in candidates if c), None)
                    if not primary_table:
                        primary_table = 'Detected'
                        source_table_detected = True
            if not foreign_table:
                foreign_table = self._get_safe_value(rel, 'to_table', None)
                if not foreign_table:
                    # Additional resolution attempts for target table
                    candidates = []
                    candidates.append(self._get_nested_value(rel, ['right', 'table'], None))
                    candidates.append(self._get_nested_value(rel, ['foreign', 'table'], None))
                    candidates.append(self._get_nested_value(rel, ['to', 'table'], None))
                    if isinstance(rel.get('table_mappings'), list):
                        for m in rel.get('table_mappings', []):
                            if not isinstance(m, dict):
                                continue
                            role = str(m.get('role', m.get('side', ''))).lower()
                            if role in ('foreign', 'right', 'to', 'target'):
                                candidates.append(m.get('table'))
                    foreign_table = next((c for c in candidates if c), None)
                    if not foreign_table:
                        foreign_table = 'Detected'
                        target_table_detected = True

            # If still detected, try using rel['tables'] list (first -> source, second -> target)
            if (source_table_detected or primary_table in (None, 'Detected')) or (target_table_detected or foreign_table in (None, 'Detected')):
                tbls = rel.get('tables', [])
                if isinstance(tbls, list) and tbls:
                    # Normalize to names
                    names = []
                    for t in tbls:
                        if isinstance(t, dict):
                            name = t.get('name') or t.get('caption') or t.get('table') or t.get('tablename')
                            if name:
                                names.append(name)
                        elif isinstance(t, str):
                            names.append(t)
                    if names:
                        if (primary_table in (None, 'Detected')) and len(names) >= 1:
                            primary_table = names[0]
                            source_table_detected = False
                        if (foreign_table in (None, 'Detected')) and len(names) >= 2:
                            foreign_table = names[1]
                            target_table_detected = False

            # If still detected, attempt to derive table names from join 'conditions' strings
            if (primary_table in (None, 'Detected')) or (foreign_table in (None, 'Detected')):
                conditions = rel.get('conditions', [])
                def _extract_table_from_ref(ref: Any) -> Optional[str]:
                    try:
                        if not isinstance(ref, str) or not ref:
                            return None
                        s = ref.strip()
                        # Handle bracketed form: [schema].[table].[column] or [table].[column]
                        if '[' in s and ']' in s:
                            parts = [p.strip('[] ') for p in s.split('.') if p]
                            # choose table as second last if schema present; else first
                            if len(parts) >= 2:
                                # If 3 parts (schema.table.column), table is parts[-2]
                                return parts[-2] if len(parts) >= 3 else parts[0]
                        # Fallback: dot-separated without brackets
                        if '.' in s:
                            parts = [p for p in s.split('.') if p]
                            return parts[-2] if len(parts) >= 2 else parts[0]
                        return None
                    except Exception:
                        return None
                def _extract_col_from_ref(ref: Any) -> Optional[str]:
                    try:
                        if not isinstance(ref, str) or not ref:
                            return None
                        s = ref.strip()
                        # Bracketed form: [schema].[table].[column] or [table].[column]
                        if '[' in s and ']' in s:
                            parts = [p.strip('[] ') for p in s.split('.') if p]
                            if len(parts) >= 1:
                                return parts[-1]
                        # Dot form: schema.table.column or table.column
                        if '.' in s:
                            parts = [p for p in s.split('.') if p]
                            if parts:
                                return parts[-1]
                        return None
                    except Exception:
                        return None
                if isinstance(conditions, list):
                    for cond in conditions:
                        if not isinstance(cond, dict):
                            continue
                        lref = cond.get('left')
                        rref = cond.get('right')
                        if (primary_table in (None, 'Detected')):
                            cand = _extract_table_from_ref(lref)
                            if cand:
                                primary_table = cand
                                source_table_detected = False
                        if (foreign_table in (None, 'Detected')):
                            cand = _extract_table_from_ref(rref)
                            if cand:
                                foreign_table = cand
                                target_table_detected = False
                        # Derive columns if missing
                        if (source_col in ('N/A', None, '')):
                            c = _extract_col_from_ref(lref)
                            if c:
                                source_col = c
                        if (target_col in ('N/A', None, '')):
                            c = _extract_col_from_ref(rref)
                            if c:
                                target_col = c

                # Also parse top-level left/right string refs if present
                if (primary_table in (None, 'Detected')) or (foreign_table in (None, 'Detected')):
                    for key_pair in [('left', 'right'), ('Left', 'Right')]:
                        lref = rel.get(key_pair[0])
                        rref = rel.get(key_pair[1])
                        if (primary_table in (None, 'Detected')) and isinstance(lref, str):
                            cand = _extract_table_from_ref(lref)
                            if cand:
                                primary_table = cand
                                source_table_detected = False
                        if (foreign_table in (None, 'Detected')) and isinstance(rref, str):
                            cand = _extract_table_from_ref(rref)
                            if cand:
                                foreign_table = cand
                                target_table_detected = False
                        # Derive columns if still missing
                        if isinstance(lref, str) and (source_col in ('N/A', None, '')):
                            c = _extract_col_from_ref(lref)
                            if c:
                                source_col = c
                        if isinstance(rref, str) and (target_col in ('N/A', None, '')):
                            c = _extract_col_from_ref(rref)
                            if c:
                                target_col = c
            
            # Handle primary_columns as both list and single value
            primary_columns = rel.get('primary_columns', [])
            if not isinstance(primary_columns, list):
                primary_columns = [primary_columns] if primary_columns else []
                
            # Handle foreign_columns as both list and single value
            foreign_columns = rel.get('foreign_columns', [])
            if not isinstance(foreign_columns, list):
                foreign_columns = [foreign_columns] if foreign_columns else []
            
            # If no columns found, try to get from 'from_column' and 'to_column'
            if not primary_columns and 'from_column' in rel:
                primary_columns = [rel['from_column']] if isinstance(rel['from_column'], str) else rel['from_column']
                if not isinstance(primary_columns, list):
                    primary_columns = [primary_columns]
                    
            if not foreign_columns and 'to_column' in rel:
                foreign_columns = [rel['to_column']] if isinstance(rel['to_column'], str) else rel['to_column']
                if not isinstance(foreign_columns, list):
                    foreign_columns = [foreign_columns]
            
            self._log_debug_info(f"Relationship columns - Primary: {primary_columns}, Foreign: {foreign_columns}")
            
            # Extract Custom SQL if present, but do not overwrite tables with the SQL text.
            custom_sql_query = self._extract_sql_query(rel, rel_name)
            if not custom_sql_query:
                # Try to resolve SQL from referenced tables
                custom_sql_query = self._resolve_sql_from_tables(primary_table, foreign_table)
            # Keep primary/foreign table names as resolved; SQL will be attached to the row for display/backfill.

            # If we have explicit join_conditions here (unknown type carrying join-like payload), emit rows and return early
            join_conditions = rel.get('join_conditions', [])
            if isinstance(join_conditions, list) and join_conditions:
                for jc in join_conditions:
                    if not isinstance(jc, dict):
                        continue
                    ltab = jc.get('left_table') or jc.get('left') or primary_table or 'Detected'
                    rtab = jc.get('right_table') or jc.get('right') or foreign_table or 'Detected'
                    lcol = jc.get('left_column') or jc.get('left_field') or jc.get('left') or 'N/A'
                    rcol = jc.get('right_column') or jc.get('right_field') or jc.get('right') or 'N/A'
                    op = jc.get('operator') or operation or '='
                    if _op_is_boolean(op):
                        op = '='
                    rel_key = (
                        str(rel_id).lower().strip(),
                        str(ltab).lower().strip(),
                        str(lcol).lower().strip(),
                        str(rtab).lower().strip(),
                        str(rcol).lower().strip(),
                        str(op).lower().strip(),
                    )
                    if rel_key in processed_relationships:
                        continue
                    processed_relationships.add(rel_key)
                    # Normalize operator mapping
                    operation_map = {
                        '=': 'Equal to',
                        '<>': 'Not equal to',
                        '>': 'Greater than',
                        '<': 'Less than',
                        '>=': 'Greater than or equal to',
                        '<=': 'Less than or equal to',
                        '==': 'Equal to',
                        '!=': 'Not equal to',
                        'LIKE': 'Like',
                        'NOT LIKE': 'Not like',
                        'IN': 'In',
                        'NOT IN': 'Not in',
                        'IS NULL': 'Is null',
                        'IS NOT NULL': 'Is not null'
                    }
                    key = str(op).strip()
                    key_norm = key.upper() if any(c.isalpha() for c in key) else key
                    operation_text = operation_map.get(key_norm, 'Equal to' if key == '=' else (key or 'N/A'))
                    # Clean table names
                    ltab_clean = self._clean_table_name(ltab)
                    rtab_clean = self._clean_table_name(rtab)
                    rel_data = {
                        'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                        'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                        'Relationship ID': rel_id,
                        'Relationship Name': rel_name,
                        'Source Table': ltab_clean if ltab_clean else (ltab or 'N/A'),
                        'Target Table': rtab_clean if rtab_clean else (rtab or 'N/A'),
                        'Cardinality': cardinality,
                        'Source column': _sanitize_col(lcol),
                        'Target column': _sanitize_col(rcol),
                        'Operation': operation_text
                    }
                    if custom_sql_query:
                        rel_data['_Custom SQL Query'] = custom_sql_query
                    rel_data['_join_type'] = join_type
                    rel_data['_worksheet'] = worksheet_name
                    rel_data['_is_detected'] = any([source_table_detected, target_table_detected, join_type_detected])
                    result.append(rel_data)
                return

            # If we have multiple columns, create a separate row for each
            max_columns = max(len(primary_columns), len(foreign_columns), 1)  # At least one row
            
            for i in range(max_columns):
                primary_column = primary_columns[i] if i < len(primary_columns) else 'N/A'
                foreign_column = foreign_columns[i] if i < len(foreign_columns) else 'N/A'
                
                # If we don't have source/target from columns, try to get from expressions
                if source_col == 'N/A' and primary_column != 'N/A':
                    source_col = primary_column
                if target_col == 'N/A' and foreign_column != 'N/A':
                    target_col = foreign_column
                
                # Create a unique key for this relationship
                rel_key = (
                    str(rel_id).lower().strip(),
                    str(primary_table).lower().strip(),
                    str(source_col).lower().strip(),
                    str(foreign_table).lower().strip(),
                    str(target_col).lower().strip(),
                    str(operation).lower().strip()
                )
                
                # Skip if we've already processed this relationship
                if rel_key in processed_relationships:
                    self._log_debug_info(f"Skipping duplicate relationship: {rel_key}")
                    continue
                    
                processed_relationships.add(rel_key)
                
                # Map the operator to a more readable format with normalization
                operation_map = {
                    '=': 'Equal to',
                    '<>': 'Not equal to',
                    '>': 'Greater than',
                    '<': 'Less than',
                    '>=': 'Greater than or equal to',
                    '<=': 'Less than or equal to',
                    '==': 'Equal to',
                    '!=': 'Not equal to',
                    'LIKE': 'Like',
                    'NOT LIKE': 'Not like',
                    'IN': 'In',
                    'NOT IN': 'Not in',
                    'IS NULL': 'Is null',
                    'IS NOT NULL': 'Is not null'
                }
                key = str(operation).strip()
                key_norm = key.upper() if any(c.isalpha() for c in key) else key
                # Get the operation text, default to 'Equal to' for joins if not specified
                operation_text = operation_map.get(key_norm, 'Equal to' if key == '=' else (key or 'N/A'))
                
                # Clean table names to remove proxy IDs, GUID suffixes, or ordinal tails
                primary_table_clean = self._clean_table_name(primary_table)
                foreign_table_clean = self._clean_table_name(foreign_table)

                # Create the relationship data with the required columns in the correct order
                rel_data = {
                    'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                    'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                    'Relationship ID': rel_id,
                    'Relationship Name': rel_name,
                    'Source Table': primary_table_clean if primary_table_clean else (primary_table or 'N/A'),
                    'Target Table': foreign_table_clean if foreign_table_clean else (foreign_table or 'N/A'),
                    'Cardinality': cardinality,
                    'Source column': _sanitize_col(source_col if source_col != 'N/A' else primary_column),
                    'Target column': _sanitize_col(target_col if target_col != 'N/A' else foreign_column),
                    'Operation': operation_text
                }
                if custom_sql_query:
                    rel_data['_Custom SQL Query'] = custom_sql_query
                    for _k in ('Source Table','Target Table','Cardinality','Source column','Target column','Operation'):
                        try:
                            if str(rel_data.get(_k, '')).strip().upper() in ('N/A','DETECTED'):
                                rel_data[_k] = ''
                        except Exception:
                            pass
                
                # Add additional debug info as hidden columns
                rel_data['_join_type'] = join_type
                rel_data['_worksheet'] = worksheet_name
                rel_data['_is_detected'] = any([source_table_detected, target_table_detected, join_type_detected])
                
                result.append(rel_data)
        
        except Exception as e:
            self._log_debug_info(f"Error processing relationship {rel_name}: {str(e)}")
            logger.error(f"Error processing relationship {rel_name}: {str(e)}", exc_info=True)
            
            # Add error row with required columns
            result.append({
                'Source File': getattr(self, 'base_name', 'N/A') or 'N/A',
                'File Type': getattr(self, 'file_type', 'N/A') or 'N/A',
                'Relationship ID': rel_id,
                'Relationship Name': f'Error: {str(e)[:100]}',
                'Source Table': '',
                'Target Table': '',
                'Cardinality': '',
                'Source column': '',
                'Target column': '',
                'Operation': ''
            })

    def _collect_all_custom_sql(self) -> List[str]:
        """Collect all Custom SQL strings available in self.metadata, regardless of relationship join info."""
        sqls: List[str] = []
        try:
            def looks_sql(s: Any) -> bool:
                try:
                    sv = str(s).strip().lower()
                    return bool(sv) and ('select ' in sv or sv.startswith('with ') or '\nselect ' in sv or '\nwith ' in sv)
                except Exception:
                    return False
            md = self.metadata if isinstance(self.metadata, dict) else {}
            # Workbook-level extracted sql_queries list
            try:
                sq_list = md.get('sql_queries')
                if isinstance(sq_list, list):
                    for q in sq_list:
                        if isinstance(q, dict):
                            v = q.get('sql') or q.get('query') or q.get('text')
                            if isinstance(v, str) and looks_sql(v):
                                sqls.append(v.strip())
            except Exception:
                pass
            # Top-level custom_sql dicts: { name: {sql|query|text} }
            for key in ('custom_sql', 'custom_sql_queries', 'queries'):
                d = md.get(key)
                if isinstance(d, dict):
                    for qdef in d.values():
                        if isinstance(qdef, dict):
                            for k in ('sql','query','text'):
                                v = qdef.get(k)
                                if isinstance(v, str) and looks_sql(v):
                                    sqls.append(v.strip())
                                    break
            # Tables arrays where table.type == custom_sql
            for arr_key in ('tables',):
                arr = md.get(arr_key)
                if isinstance(arr, list):
                    for t in arr:
                        if not isinstance(t, dict):
                            continue
                        t_type = str(t.get('type','')).replace('-','_').lower()
                        if t_type in ('custom_sql','customsql','sql'):
                            for k in ('sql','query','text'):
                                v = t.get(k)
                                if isinstance(v, str) and looks_sql(v):
                                    sqls.append(v.strip())
                                    break
            # Datasources connections
            dss = md.get('datasources')
            if isinstance(dss, list):
                for ds in dss:
                    if not isinstance(ds, dict):
                        continue
                    # SQL present on each datasource's tables
                    try:
                        ds_tables = ds.get('tables')
                        if isinstance(ds_tables, list):
                            for t in ds_tables:
                                if isinstance(t, dict):
                                    v = t.get('sql') or t.get('query') or t.get('text')
                                    if isinstance(v, str) and looks_sql(v):
                                        sqls.append(v.strip())
                    except Exception:
                        pass
                    for conn_key in ('connection','connections'):
                        conn = ds.get(conn_key)
                        if isinstance(conn, dict):
                            q = conn.get('query') or conn.get('sql') or conn.get('text')
                            if isinstance(q, str) and looks_sql(q):
                                sqls.append(q.strip())
                            for prop_key in ('properties','attributes','metadata'):
                                props = conn.get(prop_key)
                                if isinstance(props, dict):
                                    for v in props.values():
                                        if isinstance(v, str) and looks_sql(v):
                                            sqls.append(v.strip())
                        elif isinstance(conn, list):
                            for c in conn:
                                if not isinstance(c, dict):
                                    continue
                                q = c.get('query') or c.get('sql') or c.get('text')
                                if isinstance(q, str) and looks_sql(q):
                                    sqls.append(q.strip())
                                for prop_key in ('properties','attributes','metadata'):
                                    props = c.get(prop_key)
                                    if isinstance(props, dict):
                                        for v in props.values():
                                            if isinstance(v, str) and looks_sql(v):
                                                sqls.append(v.strip())
        except Exception:
            pass
        # Deduplicate while preserving order
        seen = set()
        uniq = []
        for s in sqls:
            if s not in seen:
                seen.add(s)
                uniq.append(s)
        return uniq

    def _clean_table_name(self, name: Any) -> str:
        """Clean Tableau table names by removing proxy/ordinal suffixes and GUID-like tails.
        Examples:
        - "Orders/5" -> "Orders"
        - "Orders:4417DDFBA330420A75E7ED3F99F1A0D" -> "Orders"
        - "People_1B096432A3F845026486BD44ED4F157F" -> "People"
        - "[schema].[Orders]" -> "Orders"
        """
        try:
            if name is None:
                return ''
            s = str(name).strip()
            if not s:
                return ''
            # Leave Custom SQL intact
            sl = s.lower()
            if ('select ' in sl and ' from ' in sl) or '\n' in s:
                return s
            # Extract caption from XML-like strings if present
            if '<' in s and 'caption' in sl:
                try:
                    m = re.search(r"caption\s*=\s*\"([^\"]+)\"", s, flags=re.IGNORECASE) or \
                        re.search(r"caption\s*=\s*'([^']+)'", s, flags=re.IGNORECASE)
                    if m:
                        s = m.group(1).strip()
                except Exception:
                    pass
            # Strip quotes/brackets
            s = s.strip("[]\"'")
            # If bracketed dot path like [schema].[table] or schema.table, keep last segment
            if '[' in s and ']' in s and '.' in s:
                parts = [p.strip('[] ') for p in s.split('.') if p]
                if parts:
                    s = parts[-1]
            # Remove trailing "/digits" ordinal
            s = re.sub(r"/\d+$", "", s)
            # Remove long hash/GUID suffix after colon/underscore/dash
            s = re.sub(r"[:_\-][0-9A-F]{10,}$", "", s, flags=re.IGNORECASE)
            # If colon splits into a short word and a long hash, keep the short word
            if ':' in s:
                left, right = s.split(':', 1)
                if len(right.strip()) >= 10 and re.fullmatch(r"[0-9A-F]{10,}", right.strip(), flags=re.IGNORECASE):
                    s = left.strip()
            # Normalize Unnamed Table variants to empty (will be handled downstream)
            if s.lower().replace(' ', '').startswith('unnamedtable'):
                return ''
            return s
        except Exception:
            return str(name) if name is not None else ''
            
    def _extract_sql_query(self, rel: Dict[str, Any], rel_name: str) -> Optional[str]:
        """Attempt to extract a Custom SQL query string from a relationship structure.
        Returns the SQL text if found, else None.
        """
        logger.debug(f"[SQL EXTRACTION] Starting SQL extraction for relationship: {rel_name}")
        try:
            # 1) Direct keys on the relationship object
            for key in ('sql', 'query', 'text'):
                try:
                    v = rel.get(key)
                    if isinstance(v, str) and v.strip():
                        vl = v.strip().lower()
                        if 'select ' in vl or ' with ' in vl or '\nselect ' in vl or '\nwith ' in vl:
                            return v.strip()
                except Exception:
                    pass

            # 2) Nested common containers on the relationship object
            nested_paths = [
                ['metadata', 'query'], ['metadata', 'sql'], ['metadata', 'text'],
                ['definition', 'query'], ['definition', 'sql'], ['definition', 'text'],
                ['properties', 'query'], ['properties', 'sql'], ['properties', 'text'],
                ['attributes', 'query'], ['attributes', 'sql'], ['attributes', 'text'],
            ]
            for path in nested_paths:
                try:
                    node: Any = rel
                    for key in path:
                        node = node.get(key) if isinstance(node, dict) else None
                        if node is None:
                            break
                    if isinstance(node, str) and node.strip():
                        nl = node.strip().lower()
                        if 'select ' in nl or ' with ' in nl or '\nselect ' in nl or '\nwith ' in nl:
                            return node.strip()
                except Exception:
                    continue

            # 3) Scan conditions/clauses recursively for embedded SQL text
            def _extract_sql_from_conditions(conditions: Any) -> Optional[str]:
                if not isinstance(conditions, (list, dict)):
                    return None
                if isinstance(conditions, dict):
                    iterable = [conditions]
                else:
                    iterable = conditions
                for cond in iterable:
                    if not isinstance(cond, dict):
                        continue
                    # Any string value that looks like SQL
                    for val in cond.values():
                        if isinstance(val, str):
                            vl = val.strip().lower()
                            if 'select ' in vl or ' with ' in vl or '\nselect ' in vl or '\nwith ' in vl:
                                return val.strip()
                    # Nested structures
                    for k in ('conditions', 'clauses', 'and', 'or', 'not'):
                        nested = cond.get(k)
                        found = _extract_sql_from_conditions(nested)
                        if found:
                            return found
                return None

            found_in_conds = _extract_sql_from_conditions(rel.get('conditions')) or _extract_sql_from_conditions(rel.get('clauses'))
            if found_in_conds:
                return found_in_conds

            # 4) Check any nested table definitions carried with the relationship
            # Some payloads embed tables with type: custom_sql and a query/text field
            tables = rel.get('tables')
            if isinstance(tables, list):
                for t in tables:
                    if not isinstance(t, dict):
                        continue
                    t_type = str(t.get('type', '')).replace('-', '_').lower()
                    if t_type in ('custom_sql', 'customsql', 'sql'):
                        for key in ('sql', 'query', 'text'):
                            v = t.get(key)
                            if isinstance(v, str) and v.strip():
                                vl = v.strip().lower()
                                if 'select ' in vl or ' with ' in vl or '\nselect ' in vl or '\nwith ' in vl:
                                    return v.strip()

            # 5) Nothing found
            return None

        except Exception as e:
            logger.debug(f"Error extracting SQL from relationship {rel_name}: {str(e)}", exc_info=True)
            return None

    def _normalize_cardinality(self, raw: Any) -> str:
        """Normalize various cardinality representations to a standard label.
        Supported inputs:
        - String forms like "1:1", "1:n", "one-to-many", "many_to_many" etc.
        - Dict with left/right indicators, e.g., {"left": "one", "right": "many"}
        Returns title-cased labels: "One to One", "One to Many", "Many to One", "Many to Many" or 'N/A'.
        """
        try:
            if raw is None:
                return 'N/A'
            # Handle dict with left/right
            if isinstance(raw, dict):
                left = str(raw.get('left', '') or raw.get('from', '')).strip().lower()
                right = str(raw.get('right', '') or raw.get('to', '')).strip().lower()
                def norm_side(x: str) -> str:
                    if x in ('1', 'one', 'single', 'unique'):
                        return 'one'
                    if x in ('n', 'm', 'many', 'multiple'):
                        return 'many'
                    return ''
                l = norm_side(left)
                r = norm_side(right)
                if l and r:
                    if l == 'one' and r == 'one':
                        return 'One to One'
                    if l == 'one' and r == 'many':
                        return 'One to Many'
                    if l == 'many' and r == 'one':
                        return 'Many to One'
                    if l == 'many' and r == 'many':
                        return 'Many to Many'
            # Handle string
            s = str(raw).strip().lower()
            if not s:
                return 'N/A'
            # Replace delimiters
            s = s.replace('_', ' ').replace('-', ' ').replace('to', ':')
            s = s.replace('one', '1').replace('many', 'n')
            s = re.sub(r"\s+", '', s)
            # Now forms like '1:1', '1:n', 'n:1', 'n:n'
            if s in {'1:1', '1to1'}:
                return 'One to One'
            if s in {'1:n', '1:m', '1toN', '1toM'.lower()}:
                return 'One to Many'
            if s in {'n:1', 'm:1', 'Nto1'.lower()}:
                return 'Many to One'
            if s in {'n:n', 'm:n', 'n:m', 'm:m', 'NtoN'.lower()}:
                return 'Many to Many'
            # Try direct friendly labels
            friendly = str(raw).strip().title()
            if friendly in {'One To One', 'One To Many', 'Many To One', 'Many To Many'}:
                return friendly.replace(' To ', ' to ')
            return 'N/A'
        except Exception:
            return 'N/A'

    def _resolve_sql_from_tables(self, left_table: Optional[str], right_table: Optional[str]) -> Optional[str]:
        """Look up SQL text from metadata['tables'] for either referenced table if marked as Custom SQL.
        Returns the SQL text if found.
        """
        logger.debug(f"[SQL RESOLUTION] Starting SQL resolution for tables: left='{left_table}', right='{right_table}'")
        
        def normalize(x: Optional[str]) -> Optional[str]:
            if not x:
                logger.debug("[SQL RESOLUTION] Normalize: Empty input")
                return None
            try:
                # Remove any schema/database prefixes and brackets
                x = str(x).split('.')[-1].strip('[]"\'')
                # Remove any GUID/hash suffixes
                x = re.sub(r'[:_\-][0-9A-F]{8,}$', '', x, flags=re.IGNORECASE)
                result = x.lower()
                logger.debug(f"[SQL RESOLUTION] Normalized '{x}' to '{result}'")
                return result
            except Exception as e:
                logger.debug(f"[SQL RESOLUTION] Error normalizing '{x}': {str(e)}")
                return x.lower() if x else None
        
        try:
            # Try to find tables in metadata
            tables = []
            
            # 1. Check top-level tables
            top_level_tables = self.metadata.get('tables', [])
            if isinstance(top_level_tables, list):
                logger.debug(f"[SQL RESOLUTION] Found {len(top_level_tables)} top-level tables")
                tables.extend(t for t in top_level_tables if isinstance(t, dict))
            
            # 2. Check tables within datasources
            datasources = self.metadata.get('datasources', [])
            logger.debug(f"[SQL RESOLUTION] Found {len(datasources)} datasources")
            
            if isinstance(datasources, list):
                for ds_idx, ds in enumerate(datasources):
                    if not isinstance(ds, dict):
                        continue
                        
                    ds_name = ds.get('name', f'datasource_{ds_idx}')
                    logger.debug(f"[SQL RESOLUTION] Processing datasource: {ds_name}")
                    
                    # Check for tables directly in datasource
                    ds_tables = ds.get('tables', [])
                    if isinstance(ds_tables, list):
                        logger.debug(f"[SQL RESOLUTION] Found {len(ds_tables)} tables in datasource {ds_name}")
                        tables.extend(t for t in ds_tables if isinstance(t, dict))
                    
                    # Check for connections that might contain SQL
                    for conn_key in ['connection', 'connections']:
                        conn = ds.get(conn_key)
                        if not conn:
                            continue
                            
                        if isinstance(conn, dict):
                            if 'query' in conn:
                                query = conn.get('query')
                                if isinstance(query, str) and query.strip():
                                    logger.debug(f"[SQL RESOLUTION] Found SQL query in datasource {ds_name} connection")
                                    logger.debug(f"[SQL RESOLUTION] Query preview: {query[:200]}..." if len(query) > 200 else f"[SQL RESOLUTION] Query: {query}")
                                    return query.strip()
                            
                            # Also check for nested SQL in connection properties
                            for prop_key in ['properties', 'attributes', 'metadata']:
                                props = conn.get(prop_key, {})
                                if not isinstance(props, dict):
                                    continue
                                for k, v in props.items():
                                    if isinstance(v, str) and ('select ' in v.lower() or 'from ' in v.lower()):
                                        logger.debug(f"[SQL RESOLUTION] Found SQL in connection property '{k}' of datasource {ds_name}")
                                        return v.strip()
            
            # 3. Check for custom SQL in the metadata
            for sql_key in ['custom_sql', 'custom_sql_queries', 'queries']:
                sql_queries = self.metadata.get(sql_key, {})
                if not isinstance(sql_queries, dict):
                    continue
                for query_name, query_def in sql_queries.items():
                    if not isinstance(query_def, dict):
                        continue
                    # Check if this query matches either table name
                    query_name_norm = normalize(query_name)
                    if (left_table and query_name_norm == normalize(left_table)) or \
                       (right_table and query_name_norm == normalize(right_table)):
                        sql = query_def.get('sql') or query_def.get('query') or query_def.get('text')
                        if isinstance(sql, str) and sql.strip():
                            return sql.strip()
            
            # 4. Search through tables for matching names and SQL
            target_tables = []
            if left_table:
                target_tables.append(left_table)
            if right_table:
                target_tables.append(right_table)
                
            for table in tables:
                if not isinstance(table, dict):
                    continue
                    
                # Check if table name matches
                table_name = table.get('name')
                if not table_name:
                    continue
                    
                table_name_norm = normalize(table_name)
                if not any(normalize(t) == table_name_norm for t in target_tables):
                    continue
                
                # Check for SQL in various locations
                for sql_key in ['sql', 'query', 'custom_sql', 'definition', 'command']:
                    sql = table.get(sql_key)
                    if isinstance(sql, str) and sql.strip():
                        if 'select ' in sql.lower() or 'from ' in sql.lower() or 'with ' in sql.lower():
                            return sql.strip()
                
                # Check in columns for calculated fields
                columns = table.get('columns', [])
                if isinstance(columns, list):
                    for col in columns:
                        if not isinstance(col, dict):
                            continue
                        for calc_key in ['calculation', 'formula', 'expression']:
                            calc = col.get(calc_key)
                            if isinstance(calc, str) and calc.strip():
                                calc_lower = calc.lower()
                                if 'select ' in calc_lower or 'from ' in calc_lower or 'with ' in calc_lower:
                                    return calc.strip()
            
            return None
            
        except Exception as e:
            logger.debug(f"Error resolving SQL from tables: {str(e)}", exc_info=True)
            return None
