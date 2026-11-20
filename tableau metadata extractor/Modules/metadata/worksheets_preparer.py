"""
Worksheets Preparer Module

Contains the preparer for the Worksheets sheet in the Excel export.
Handles the preparation of worksheet data including dashboards and stories.
"""

from typing import Dict, List, Any, Set, Tuple, Optional
from datetime import datetime
import re
from .base_preparer import BasePreparer
import logging

logger = logging.getLogger(__name__)

class WorksheetsPreparer(BasePreparer):
    """
    Preparer for the Worksheets sheet.
    Handles the preparation of worksheet data for the Excel export.
    """
    
    def prepare(self) -> List[Dict[str, Any]]:
        """
        Prepare worksheet data for the Excel export.
        Handles both regular worksheets and dashboards/stories if present.
        
        Returns:
            List of dictionaries containing worksheet data
        """
        self._log_debug_info("Starting worksheet data preparation")
        
        try:
            result = []
            
            # Process regular worksheets
            worksheets = self.metadata.get('worksheets', [])
            if isinstance(worksheets, list):
                self._log_debug_info(f"Found {len(worksheets)} worksheets to process")
                result.extend(self._process_worksheets(worksheets))
            
            # Process dashboards if available
            dashboards = self.metadata.get('dashboards', [])
            if isinstance(dashboards, list):
                self._log_debug_info(f"Found {len(dashboards)} dashboards to process")
                result.extend(self._process_dashboards(dashboards))
            
            # Process stories if available
            stories = self.metadata.get('stories', [])
            if isinstance(stories, list):
                self._log_debug_info(f"Found {len(stories)} stories to process")
                result.extend(self._process_stories(stories))
            
            self._log_debug_info(f"Completed processing {len(result)} worksheets/dashboards/stories")
            return result
            
        except Exception as e:
            error_msg = f"Error preparing worksheet data: {str(e)}"
            logger.error(error_msg, exc_info=True)
            return [{
                'Workbook Name': self.base_name_only,
                'File Type': self.file_type,
                'Error': error_msg
            }]
    
    def _process_worksheets(self, worksheets: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Process regular worksheets and return their data."""
        result = []
        
        for ws_idx, ws in enumerate(worksheets):
            if not isinstance(ws, dict):
                continue
                
            try:
                # Get basic worksheet info
                ws_name = self._get_safe_value(ws, 'name', f'Unnamed_Worksheet_{ws_idx}')
                ws_id = self._get_safe_value(ws, 'id', f'ws_{ws_idx}')
                
                # Get data sources and their types
                data_sources = ws.get('datasources', [])
                if not isinstance(data_sources, list):
                    data_sources = []
                
                # Count various elements in the worksheet
                filter_count = len(ws.get('filters', [])) if isinstance(ws.get('filters'), list) else 0
                parameter_count = len(ws.get('parameters', [])) if isinstance(ws.get('parameters'), list) else 0
                mark_count = len(ws.get('marks', [])) if isinstance(ws.get('marks'), list) else 0
                view_count = len(ws.get('views', [])) if isinstance(ws.get('views'), list) else 0
                
                # Get worksheet size and position if available
                size = ws.get('size', {})
                position = ws.get('position', {})
                
                # Get calculation and LOD counts
                calc_count, lod_count = self._count_calculations(ws)
                
                # Get data source information
                data_source_info = self._get_data_source_info(data_sources)
                
                # Build list of used column names
                used_cols = []
                ulist = ws.get('used_columns', [])
                if isinstance(ulist, list):
                    for uc in ulist:
                        if isinstance(uc, dict):
                            n = str(uc.get('caption') or uc.get('name') or '').strip()
                            if n:
                                used_cols.append(n)
                used_cols_str = ', '.join(sorted(set(used_cols))) if used_cols else 'N/A'

                # Create the worksheet data dictionary
                ws_data = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type.upper(),
                    'ID': ws_id,
                    'Name': ws_name,
                    'Type': 'Worksheet',
                    'Is Dashboard': False,
                    'Is Story': False,
                    'Data Source Count': len(data_sources),
                    'Data Source Types': ', '.join(data_source_info['types']) if data_source_info['types'] else 'N/A',
                    'Primary Data Source': data_source_info['primary'] or 'N/A',
                    'Filter Count': filter_count,
                    'Parameter Count': parameter_count,
                    'Mark Count': mark_count,
                    'View Count': view_count,
                    'Calculation Count': calc_count,
                    'LOD Calculation Count': lod_count,
                    'Width': size.get('width', 'N/A') if isinstance(size, dict) else 'N/A',
                    'Height': size.get('height', 'N/A') if isinstance(size, dict) else 'N/A',
                    'X Position': position.get('x', 'N/A') if isinstance(position, dict) else 'N/A',
                    'Y Position': position.get('y', 'N/A') if isinstance(position, dict) else 'N/A',
                    'Created': self._format_date(ws.get('created')),
                    'Last Modified': self._format_date(ws.get('modified')),
                    'Description': self._get_safe_value(ws, 'description', ''),
                    'Used Column': used_cols_str
                }
                
                # Add any additional fields
                self._add_custom_fields(ws, ws_data, ['name', 'id', 'datasources', 'filters', 'parameters', 
                                                    'marks', 'views', 'size', 'position', 'created', 'modified', 
                                                    'description'])
                
                result.append(ws_data)
                
                # Log progress for large workbooks
                if (ws_idx + 1) % 10 == 0:
                    self._log_debug_info(f"Processed {ws_idx + 1} worksheets")
                    
            except Exception as e:
                logger.error(f"Error processing worksheet {ws.get('name', f'index_{ws_idx}')}: {str(e)}", exc_info=True)
                continue
                
        return result
    
    def _process_dashboards(self, dashboards: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Process dashboards and return their data."""
        result = []
        
        for db_idx, db in enumerate(dashboards):
            if not isinstance(db, dict):
                continue
                
            try:
                # Get basic dashboard info
                db_name = self._get_safe_value(db, 'name', f'Unnamed_Dashboard_{db_idx}')
                db_id = self._get_safe_value(db, 'id', f'db_{db_idx}')
                
                # Get worksheet and data source counts
                worksheets = db.get('worksheets', [])
                if not isinstance(worksheets, list):
                    worksheets = []
                
                # Count various elements in the dashboard
                filter_count = len(db.get('filters', [])) if isinstance(db.get('filters'), list) else 0
                parameter_count = len(db.get('parameters', [])) if isinstance(db.get('parameters'), list) else 0
                
                # Get data source information from all worksheets
                all_data_sources = []
                for ws in worksheets:
                    if isinstance(ws, dict):
                        all_data_sources.extend(ws.get('datasources', []))
                
                data_source_info = self._get_data_source_info(all_data_sources)

                # Aggregate used columns from child worksheets
                db_used_cols = []
                for ws in worksheets:
                    if isinstance(ws, dict):
                        for uc in ws.get('used_columns', []) or []:
                            if isinstance(uc, dict):
                                n = str(uc.get('caption') or uc.get('name') or '').strip()
                                if n:
                                    db_used_cols.append(n)
                db_used_cols_str = ', '.join(sorted(set(db_used_cols))) if db_used_cols else 'N/A'
                
                # Create the dashboard data dictionary
                db_data = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type.upper(),
                    'ID': db_id,
                    'Name': db_name,
                    'Type': 'Dashboard',
                    'Is Dashboard': True,
                    'Is Story': False,
                    'Worksheet Count': len(worksheets),
                    'Data Source Count': len(data_source_info['sources']),
                    'Data Source Types': ', '.join(data_source_info['types']) if data_source_info['types'] else 'N/A',
                    'Primary Data Source': data_source_info['primary'] or 'N/A',
                    'Filter Count': filter_count,
                    'Parameter Count': parameter_count,
                    'Created': self._format_date(db.get('created')),
                    'Last Modified': self._format_date(db.get('modified')),
                    'Description': self._get_safe_value(db, 'description', ''),
                    'Used Column': db_used_cols_str
                }
                
                # Add any additional fields
                self._add_custom_fields(db, db_data, ['name', 'id', 'worksheets', 'filters', 'parameters', 
                                                    'created', 'modified', 'description'])
                
                result.append(db_data)
                
            except Exception as e:
                logger.error(f"Error processing dashboard {db.get('name', f'index_{db_idx}')}: {str(e)}", exc_info=True)
                continue
                
        return result
    
    def _process_stories(self, stories: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Process stories and return their data."""
        result = []
        
        for story_idx, story in enumerate(stories):
            if not isinstance(story, dict):
                continue
                
            try:
                # Get basic story info
                story_name = self._get_safe_value(story, 'name', f'Unnamed_Story_{story_idx}')
                story_id = self._get_safe_value(story, 'id', f'story_{story_idx}')
                
                # Get story points and their worksheets
                story_points = story.get('story_points', [])
                if not isinstance(story_points, list):
                    story_points = []
                
                # Count various elements in the story
                worksheet_count = 0
                data_sources = set()
                
                for point in story_points:
                    if not isinstance(point, dict):
                        continue
                    worksheets = point.get('worksheets', [])
                    if isinstance(worksheets, list):
                        worksheet_count += len(worksheets)
                        for ws in worksheets:
                            if isinstance(ws, dict):
                                ds_list = ws.get('datasources', [])
                                if isinstance(ds_list, list):
                                    data_sources.update(ds_list)
                
                data_source_info = self._get_data_source_info(list(data_sources))
                
                # Create the story data dictionary
                story_data = {
                    'Workbook Name': self.base_name_only,
                    'File Type': self.file_type.upper(),
                    'ID': story_id,
                    'Name': story_name,
                    'Type': 'Story',
                    'Is Dashboard': False,
                    'Is Story': True,
                    'Story Point Count': len(story_points),
                    'Worksheet Count': worksheet_count,
                    'Data Source Count': len(data_sources),
                    'Data Source Types': ', '.join(data_source_info['types']) if data_source_info['types'] else 'N/A',
                    'Primary Data Source': data_source_info['primary'] or 'N/A',
                    'Created': self._format_date(story.get('created')),
                    'Last Modified': self._format_date(story.get('modified')),
                    'Description': self._get_safe_value(story, 'description', '')
                }
                
                # Add any additional fields
                self._add_custom_fields(story, story_data, ['name', 'id', 'story_points', 'created', 
                                                          'modified', 'description'])
                
                result.append(story_data)
                
            except Exception as e:
                logger.error(f"Error processing story {story.get('name', f'index_{story_idx}')}: {str(e)}", exc_info=True)
                continue
                
        return result
    
    def _count_calculations(self, worksheet: Dict[str, Any]) -> Tuple[int, int]:
        """Count total and LOD calculations in a worksheet."""
        if not isinstance(worksheet, dict):
            return 0, 0
            
        calculations = worksheet.get('calculations', [])
        if not isinstance(calculations, list):
            return 0, 0
            
        total = 0
        lod_count = 0
        
        for calc in calculations:
            if not isinstance(calc, dict):
                continue
                
            total += 1
            formula = str(calc.get('formula', '')).upper()
            if any(kw in formula for kw in ['FIXED', 'INCLUDE', 'EXCLUDE']):
                lod_count += 1
                
        return total, lod_count
    
    def _get_data_source_info(self, data_sources: List[Any]) -> Dict[str, Any]:
        """Extract data source information from a list of data sources."""
        if not isinstance(data_sources, list):
            return {'types': set(), 'sources': set(), 'primary': ''}
            
        types = set()
        sources = set()
        primary_source = ''
        
        for ds in data_sources:
            if not isinstance(ds, dict):
                continue
                
            # Get connection type
            conn = ds.get('connection', {})
            if isinstance(conn, dict):
                conn_type = conn.get('type', 'Unknown')
                if conn_type:
                    types.add(conn_type)
            
            # Get data source name
            ds_name = ds.get('name', '')
            if ds_name:
                sources.add(ds_name)
                if not primary_source and 'primary' in ds.get('tags', []):
                    primary_source = ds_name
        
        # If no primary source found, use the first one if available
        if not primary_source and sources:
            primary_source = next(iter(sources), '')
            
        return {
            'types': sorted(types),
            'sources': sources,
            'primary': primary_source
        }
    
    def _format_date(self, date_str: Optional[str]) -> str:
        """Format a date string for consistent display."""
        if not date_str:
            return 'N/A'
            
        try:
            # Try to parse ISO format
            dt = datetime.fromisoformat(date_str.replace('Z', '+00:00'))
            return dt.strftime('%Y-%m-%d %H:%M:%S')
        except (ValueError, AttributeError):
            # Return as-is if parsing fails
            return str(date_str)
    
    def _add_custom_fields(self, source: Dict[str, Any], target: Dict[str, Any], 
                          exclude_fields: List[str]) -> None:
        """Add any additional fields from source to target, excluding specified fields."""
        if not isinstance(source, dict) or not isinstance(target, dict) or not isinstance(exclude_fields, list):
            return
            
        for key, value in source.items():
            if key not in exclude_fields and key not in target:
                # Skip complex objects that can't be easily serialized
                if isinstance(value, (str, int, float, bool)) or value is None:
                    target[key] = value
                elif isinstance(value, (list, dict, set, tuple)) and not value:
                    # Add empty collections as their string representation
                    target[key] = str(value)
