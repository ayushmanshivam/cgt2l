"""
Metadata Preparer Module

This module provides a unified interface for preparing Tableau metadata for Excel export.
It uses a modular architecture with separate preparer classes for each sheet type.
"""

import os
import logging
from typing import Dict, List, Any

# Import the factory function
from .metadata import get_preparer

# Configure logging
logger = logging.getLogger(__name__)

# Define the legacy 8-sheet structure and order expected by the old UI
# We continue to use the modern preparers under the hood, but we only output these sheets
SHEET_NAMES = [
    'Summary',
    'Data Source',           # legacy singular naming
    'Tables',
    'Columns',
    'Relationships',
    'Worksheets',
    'Sheet Level Filters',
    'Data source level filters',
]

def prepare_metadata(metadata: dict, base_name: str, object_type: str) -> Dict[str, List[Dict]]:
    """
    Prepare all metadata for Excel export using the modular preparer classes.
    
    Args:
        metadata: Dictionary containing the metadata to prepare
        base_name: Base name of the file being processed
        object_type: Type of object ('workbook', 'datasource', 'combined')
        
    Returns:
        Dictionary mapping sheet names to their respective data
    """
    logger.info(f"Preparing metadata for {object_type}: {base_name}")
    try:
        rels_raw = metadata.get('relationships', []) if isinstance(metadata, dict) else []
        rels_count = len(rels_raw) if isinstance(rels_raw, list) else 0
        logger.info(f"prepare_metadata: incoming relationships count={rels_count}")
    except Exception:
        pass
    
    # Dictionary to hold the prepared data for each sheet
    prepared_data = {}
    
    try:
        # Normalize flat datasource metadata to unified structure expected by preparers
        if object_type == 'datasource' and isinstance(metadata, dict) and 'datasources' not in metadata:
            try:
                ds_info = metadata.get('datasource_info', {}) if isinstance(metadata.get('datasource_info', {}), dict) else {}
                conn_list = metadata.get('connection_info', [])
                connection = conn_list[0] if isinstance(conn_list, list) and conn_list else {}
                tables = metadata.get('tables', []) if isinstance(metadata.get('tables', []), list) else []
                columns = metadata.get('columns', []) if isinstance(metadata.get('columns', []), list) else []
                # Group columns by resolved table name; normalize column['table'] to string
                cols_by_table: dict[str, list] = {}
                normalized_columns: list = []
                for col in columns:
                    if not isinstance(col, dict):
                        continue
                    tbl_ref = col.get('table') or col.get('Table') or ''
                    tbl_name = ''
                    if isinstance(tbl_ref, dict):
                        tbl_name = str(tbl_ref.get('name') or tbl_ref.get('table') or tbl_ref.get('caption') or '').strip()
                    elif isinstance(tbl_ref, str):
                        tbl_name = tbl_ref.strip()
                    # persist normalized table back on the column for downstream preparers
                    col = dict(col)
                    col['table'] = tbl_name if tbl_name else None
                    normalized_columns.append(col)
                    key = tbl_name or 'No Table'
                    cols_by_table.setdefault(key, []).append(col)
                # Attach columns to tables where names match
                normalized_tables = []
                for t in tables:
                    if not isinstance(t, dict):
                        continue
                    t_copy = dict(t)
                    t_name = t_copy.get('name') or t_copy.get('table') or t_copy.get('caption') or 'Unnamed Table'
                    if 'columns' not in t_copy:
                        t_copy['columns'] = cols_by_table.get(t_name, [])
                    normalized_tables.append(t_copy)
                # Build a single datasource entry
                normalized_ds = {
                    'name': ds_info.get('name', base_name),
                    'id': ds_info.get('id', ''),
                    'connection': connection,
                    'tables': normalized_tables,
                    # Keep raw columns as well for preparers that look at datasource-level columns
                    'columns': normalized_columns,
                    'extract': ds_info.get('extract', {}),
                    'description': ds_info.get('description', ''),
                }
                metadata = dict(metadata)  # shallow copy to avoid mutating caller's dict
                metadata['datasources'] = [normalized_ds]
            except Exception as _norm_e:
                logger.debug(f"Datasource normalization skipped due to error: {_norm_e}")
        
        # Process each sheet using the appropriate preparer
        for sheet_name in SHEET_NAMES:
            try:
                # Get the appropriate preparer for this sheet
                preparer = get_preparer(sheet_name, metadata, base_name, object_type)
                
                # Prepare the data for this sheet
                sheet_data = preparer.prepare()
                
                # Add the prepared data to our results
                prepared_data[sheet_name] = sheet_data
                
                logger.debug(f"Prepared {len(sheet_data)} rows for sheet: {sheet_name}")
                if sheet_name == 'Relationships':
                    try:
                        logger.info(f"prepare_metadata: prepared Relationships rows={len(sheet_data)}")
                    except Exception:
                        pass
                
            except Exception as e:
                error_msg = f"Error preparing data for sheet '{sheet_name}': {str(e)}"
                logger.error(error_msg, exc_info=True)
                
                # Add an error row to the sheet data
                prepared_data[sheet_name] = [{
                    'Workbook Name': os.path.splitext(os.path.basename(base_name))[0],
                    'File Type': 'twb' if object_type == 'workbook' else 'tds' if object_type == 'datasource' else 'combined',
                    'Error': error_msg
                }]
        
        return prepared_data
        
    except Exception as e:
        error_msg = f"Unexpected error preparing metadata: {str(e)}"
        logger.error(error_msg, exc_info=True)
        
        # Return error information for all sheets
        error_data = {
            'Workbook Name': os.path.splitext(os.path.basename(base_name))[0],
            'File Type': 'twb' if object_type == 'workbook' else 'tds' if object_type == 'datasource' else 'combined',
            'Error': error_msg
        }
        
        return {sheet_name: [error_data] for sheet_name in SHEET_NAMES}

# All preparation is now handled by the modular preparer classes in the metadata package
