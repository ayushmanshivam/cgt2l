"""
Tableau Metadata Extractor

This module provides functionality to extract metadata from Tableau files (.twb, .twbx, .tds, .tdsx)
and export it to structured Excel files. It's designed to be more maintainable and extensible than
the legacy enhanced_metadata_extraction.py module.

Key Features:
- Extracts metadata from both workbook and data source files
- Handles both packaged (.twbx, .tdsx) and unpackaged (.twb, .tds) Tableau files
- Preserves data relationships and hierarchies in the output
- Provides detailed logging and error handling
- Supports batch processing of multiple files

Example Usage:
    extractor = TableauMetadataExtractor("output_directory")
    # Process a single file
    extractor.process_file("workbook.twbx")
    # Process all files in a directory
    extractor.process_directory("input_directory", recursive=True)
"""

import os
import sys
import argparse
from typing import List, Dict, Any, Optional

# Import our modules
from .metadata_preparer import prepare_metadata
from .metadata_excel_generator import save_metadata_to_excel
from .workbook_metadata_extraction import process_workbook_file
from .published_datasource_extraction import process_datasource_file
from .file_operations import FileOperations
from .error_handling import (
    handle_errors, handle_file_operation, 
    FileProcessingError, log_info, log_error, log_debug
)

class TableauMetadataExtractor:
    """
    Main class for extracting and exporting Tableau metadata to Excel.
    
    This class provides methods to process individual Tableau files or entire directories,
    extracting metadata and exporting it to structured Excel files with consistent formatting.
    
    Attributes:
        output_dir (str): Directory where output Excel files will be saved
        file_ops (FileOperations): Helper class for file system operations
    """
    
    def __init__(self, output_dir: str = None):
        """
        Initialize the TableauMetadataExtractor with an optional output directory.
        
        Args:
            output_dir (str, optional): Directory where output Excel files will be saved.
                                      If not provided, defaults to 'output' in the package directory.
        """
        self.output_dir = output_dir or os.path.join(os.path.dirname(os.path.dirname(__file__)), 'output')
        self.file_ops = FileOperations()
        self.file_ops.ensure_directory_exists(self.output_dir)
        
    @handle_errors
    @handle_file_operation
    def process_file(self, file_path: str, output_path: str = None) -> Optional[str]:
        """
        Process a single Tableau file and export its metadata to an Excel file.
        
        This method handles the complete workflow of extracting metadata from a Tableau file:
        1. Validates the input file path and extension
        2. Extracts the base name and determines the file type
        3. Parses the Tableau XML content
        4. Processes the extracted metadata into structured data
        5. Exports the data to a formatted Excel file
        
        Args:
            file_path: Path to the Tableau file. Must have one of these extensions:
                      [.twb, .twbx, .tds, .tdsx]
            output_path: Optional custom output path for the Excel file. If not provided,
                       a default path will be generated in the output directory.
                       
        Returns:
            str: Path to the generated Excel file if successful
            None: If processing fails and errors are handled internally
            
        Raises:
            FileNotFoundError: If the specified file does not exist
            ValueError: If the file has an unsupported extension
            FileProcessingError: For any errors during file processing or export
            
        Example:
            >>> extractor = TableauMetadataExtractor()
            >>> excel_path = extractor.process_file("workbook.twbx")
            >>> print(f"Metadata saved to: {excel_path}")
        """
        log_info(f"Processing file: {file_path}")
        
        # Validate input file
        if not self.file_ops.is_valid_file(file_path):
            error_msg = f"File not found or inaccessible: {file_path}"
            log_error(error_msg, file_path=file_path)
            raise FileProcessingError(error_msg, file_path=file_path)
        
        log_debug(f"File exists and is accessible: {file_path}", file_path=file_path)
        
        try:
            # Determine file type and base name
            file_ext = self.file_ops.get_file_extension(file_path).lower()
            base_name = os.path.basename(file_path)
            
            log_debug(f"File details: name={base_name}, extension={file_ext}")
            
            # Handle .twbx and .tdsx files (extract the .twb/.tds first)
            temp_dir = None
            if file_ext in ['twbx', 'tdsx']:
                log_info(f"Extracting .{file_ext} file contents...")
                temp_dir = self.file_ops.create_temp_directory()
                log_debug(f"Created temporary directory: {temp_dir}")
                
                extract_func = self.file_ops.extract_twbx if file_ext == 'twbx' else self.file_ops.extract_tdsx
                extracted_path = extract_func(file_path, temp_dir)
                
                if not extracted_path or not os.path.exists(extracted_path):
                    error_msg = f"Failed to extract .{file_ext} from {file_path}"
                    log_error(error_msg)
                    raise FileProcessingError(error_msg, {"file_path": file_path, "temp_dir": temp_dir})
                
                log_info(f"Successfully extracted to: {extracted_path}")
                file_path = extracted_path
                file_ext = 'twb' if file_ext == 'twbx' else 'tds'
            
            # Determine object type
            object_type = 'workbook' if file_ext in ['twb', 'twbx'] else 'datasource'
            log_info(f"Processing as: {object_type}", file_type=file_ext, object_type=object_type)
            
            # Parse the file
            log_info("Parsing file...", file_path=file_path)
            try:
                # Use the dedicated processors for workbook and datasource files
                if object_type == 'workbook':
                    metadata = process_workbook_file(file_path)
                else:
                    metadata = process_datasource_file(file_path)
                if not metadata:
                    error_msg = f"Failed to parse {file_path} - no metadata returned"
                    log_error(error_msg)
                    raise FileProcessingError(error_msg, {"file_path": file_path, "object_type": object_type})
                
                log_info("Successfully parsed metadata", keys=list(metadata.keys()))
                
                # Process the metadata
                log_info("Processing metadata...")
                try:
                    # Prepare data for Excel sheets using the modular preparers
                    processed_data = prepare_metadata(metadata, base_name, object_type)
                    log_info(f"Processed data sheets: {list(processed_data.keys())}")
                    
                    # Log sample data from each sheet for debugging
                    for sheet_name, data in processed_data.items():
                        log_debug(f"Sheet '{sheet_name}' sample data (first 3 rows): {data[:3] if data else 'No data'}")
                    
                except Exception as e:
                    error_msg = f"Error processing metadata: {str(e)}"
                    log_error(error_msg, exc_info=True)
                    raise FileProcessingError(
                        f"Failed to process metadata: {str(e)}",
                        {"file_path": file_path, "object_type": object_type, "error": str(e)}
                    ) from e
                    
            except FileProcessingError:
                raise  # Re-raise our custom errors
                
            except Exception as e:
                error_msg = f"Unexpected error parsing file {file_path}: {str(e)}"
                log_error(error_msg, exc_info=True)
                raise FileProcessingError(
                    f"Failed to parse file: {str(e)}",
                    {"file_path": file_path, "error": str(e), "object_type": object_type}
                ) from e
            
            # Generate output path if not provided
            if not output_path:
                try:
                    output_path = self.file_ops.get_output_path(
                        base_name, 
                        self.output_dir,
                        suffix='metadata',
                        extension='.xlsx'
                    )
                    log_debug(f"Generated output path: {output_path}")
                except Exception as e:
                    error_msg = f"Error generating output path: {str(e)}"
                    log_error(error_msg, exc_info=True)
                    raise FileProcessingError(error_msg, {"base_name": base_name, "error": str(e)})

            # Ensure overwrite semantics and clean up legacy duplicates before saving
            try:
                target_dir = os.path.dirname(os.path.abspath(output_path))
                os.makedirs(target_dir, exist_ok=True)
                stem = os.path.splitext(os.path.basename(base_name))[0]
                candidates = [
                    os.path.join(target_dir, f"{stem}_metadata.xlsx"),
                    os.path.join(target_dir, f"{stem}_metadata_metadata.xlsx"),  # legacy duplicate-suffix variant
                ]
                for p in candidates:
                    try:
                        if os.path.exists(p):
                            os.remove(p)
                            log_debug(f"Removed existing file to overwrite: {p}")
                    except Exception as _rm_err:
                        log_debug(f"Could not remove existing file {p}: {_rm_err}")
            except Exception as _prep_err:
                log_debug(f"Pre-save cleanup encountered an issue: {_prep_err}")

            # Unified Excel export via global schema
            try:
                output_dir = os.path.dirname(os.path.abspath(output_path))
                os.makedirs(output_dir, exist_ok=True)
                result_path = save_metadata_to_excel(processed_data, output_path=output_path)
                return result_path
            except Exception as e:
                error_msg = f"Failed unified Excel export: {str(e)}"
                log_error(error_msg, exc_info=True)
                raise FileProcessingError(error_msg, {"output_path": output_path, "error": str(e)})

            log_info(f"Saving metadata to Excel: {output_path}")
            
            try:
                # Ensure the output directory exists
                output_dir = os.path.dirname(os.path.abspath(output_path))
                log_debug(f"Ensuring output directory exists: {output_dir}")
                os.makedirs(output_dir, exist_ok=True)
                
                # Import Excel-related modules
                from openpyxl import Workbook
                from openpyxl.styles import Font, PatternFill
                
                # Create a new workbook and remove the default sheet
                log_debug("Creating new Excel workbook")
                wb = Workbook()
                if wb.sheetnames:  # Remove default sheet if it exists
                    wb.remove(wb.active)
                
                # Define styles
                header_fill = PatternFill(start_color='DDDDDD', end_color='DDDDDD', fill_type='solid')
                header_font = Font(bold=True)
                
                # Process sheets in legacy order and names
                legacy_order = [
                    'Summary',
                    'Data Source',
                    'Tables',
                    'Columns',
                    'Relationships',
                    'Worksheets',
                    'Sheet Level Filters',
                    'Data source level filters',
                ]
                # Legacy column schemas (from previous implementation)
                legacy_columns = {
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
                        'Relationships ID', 'Relationship Name', 'Source Table', 'Target Table',
                        'Join Type', 'Cardinality', 'Relationship Type'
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
                        'Field', 'Filter Type', 'Filter Value'
                    ],
                }
                # Source->Legacy key renames to populate values under legacy headers
                legacy_renames_by_sheet = {
                    'Data Source': {
                        'Workbook Name': 'Source File',
                        'Data Source Name': 'Data Source Caption',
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
                        # common variants
                        'server': 'server',
                        'host': 'server',
                        'hostname': 'server',
                        'database': 'dbname',
                        'schema': 'schema',
                        'username': 'username',
                        'user': 'username',
                        'User': 'username',
                        'port': 'port',
                        'tcp port': 'port',
                        'service': 'service',
                        'sid': 'service',
                        'service_name': 'service',
                        'warehouse': 'warehouse',
                        'DB Name': 'dbname',
                        'DB': 'dbname',
                        'Catalogue': 'dbname',
                        'Catalog': 'dbname',
                        'User Name': 'username',
                        'Login': 'username',
                        'WH': 'warehouse',
                    },
                    'Tables': {
                        'Workbook Name': 'Source File',
                        # preparer -> legacy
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
                        'Selection': 'Selection',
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
                        # Map preparer/legacy keys to the 7-column schema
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
                    },
                }
                # Alias lists to help map common variations to legacy headers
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
                        'Selection': ['Selected', 'Selection State'],
                        'Filter Value': ['Values', 'Value'],
                    },
                    'Source Level Filters': {
                        'Data Source': ['Data Source Name', 'Datasource'],
                        'Filter Name': ['Filter'],
                        'Field': ['Field Name'],
                        'Filter Value': ['Values', 'Value'],
                    },
                }
                log_info(f"Processing legacy sheets: {legacy_order}")
                # Build case-insensitive access map for processed_data keys
                processed_ci = { (k.strip().lower() if isinstance(k, str) else k): v for k, v in processed_data.items() }
                # Helper: fallback population for key sheets when empty or missing critical fields
                def _fallback_rows(sheet_name: str, base_rows: list) -> list:
                    try:
                        # Only apply for datasource objects
                        if object_type != 'datasource':
                            return base_rows
                        # Determine if base_rows are missing critical columns per sheet
                        def _missing_critical(_sheet: str, rows: list) -> bool:
                            if not rows:
                                return True
                            if _sheet == 'Tables':
                                needed = {'Data Source Name', 'Table Name'}
                                # Accept alternative headers, but require that at least one of each group exists
                                alt_map = {
                                    'Data Source Name': {'Data Source', 'Datasource', 'Data Source Caption'},
                                    'Table Name': {'From Table', 'Table'},
                                }
                                for r in rows:
                                    keys = set(r.keys()) if isinstance(r, dict) else set()
                                    has_ds = ('Data Source Name' in keys) or bool(alt_map['Data Source Name'] & keys)
                                    has_tbl = ('Table Name' in keys) or bool(alt_map['Table Name'] & keys)
                                    if not (has_ds and has_tbl):
                                        return True
                                return False
                            if _sheet == 'Columns':
                                alt_map = {
                                    'Data Source Name': {'Data Source', 'Datasource', 'Data Source Caption'},
                                    'From Table': {'Table', 'Table Name'},
                                    'Field Name': {'Field', 'Column Name'},
                                }
                                for r in rows:
                                    keys = set(r.keys()) if isinstance(r, dict) else set()
                                    has_ds = ('Data Source Name' in keys) or bool(alt_map['Data Source Name'] & keys)
                                    has_from = ('From Table' in keys) or bool(alt_map['From Table'] & keys)
                                    has_field = ('Field Name' in keys) or bool(alt_map['Field Name'] & keys)
                                    if not (has_ds and has_from and has_field):
                                        return True
                                return False
                            # For other sheets, rely on emptiness only
                            return False
                        # Import fallback builders lazily
                        from .published_ds_excel import (
                            prepare_datasource_rows as _prep_ds,
                            prepare_tables_rows as _prep_tbl,
                            prepare_columns_rows as _prep_col,
                            prepare_source_filters_rows as _prep_src_filters,
                        )
                        # Build a proper list of datasource dicts for fallback builders
                        if isinstance(metadata, dict):
                            if isinstance(metadata.get('datasources'), list):
                                raw_meta_list = metadata.get('datasources') or []
                            elif any(k in metadata for k in ('datasource_info', 'connections', 'tables', 'fields')):
                                raw_meta_list = [metadata]
                            else:
                                raw_meta_list = []
                        elif isinstance(metadata, list):
                            raw_meta_list = metadata
                        else:
                            raw_meta_list = []
                        if sheet_name == 'Data Source' and not base_rows:
                            rows = _prep_ds(raw_meta_list) or []
                            mapped = []
                            for r in rows:
                                ds_name_val = (
                                    r.get('Datasource Name') or r.get('Data Source Name') or r.get('Data Source') or r.get('Datasource') or r.get('Data Source Caption')
                                )
                                mapped.append({
                                    'Source File': ds_name_val or os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Caption': r.get('Datasource Name') or r.get('Data Source Name') or r.get('Caption') or 'N/A',
                                    'Connection Type': r.get('Connection Type') or r.get('connection_type') or 'N/A',
                                    'dbname': r.get('Database') or r.get('dbname') or 'N/A',
                                    'schema': r.get('Schema') or r.get('schema') or 'N/A',
                                    'service': r.get('Service') or r.get('service') or 'N/A',
                                    'username': r.get('Username') or r.get('username') or 'N/A',
                                    'warehouse': r.get('Warehouse') or r.get('warehouse') or 'N/A',
                                    'server': r.get('Server') or r.get('server') or 'N/A',
                                    'port': r.get('Port') or r.get('port') or 'N/A',
                                })
                            if not mapped:
                                mapped = [{
                                    'Source File': os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Caption': 'N/A', 'Connection Type': 'N/A',
                                    'dbname': 'N/A', 'schema': 'N/A', 'service': 'N/A', 'username': 'N/A',
                                    'warehouse': 'N/A', 'server': 'N/A', 'port': 'N/A',
                                }]
                            return mapped
                        if sheet_name == 'Source Level Filters' and not base_rows:
                            rows = _prep_src_filters(raw_meta_list) or []
                            # Rows already use modern keys; legacy mapping will remap 'Workbook Name'->'Source File'
                            return rows
                        if sheet_name == 'Tables' and (not base_rows or _missing_critical('Tables', base_rows)):
                            rows = _prep_tbl(raw_meta_list) or []
                            mapped = []
                            for r in rows:
                                ds_name_val = (
                                    r.get('Data Source Name') or r.get('Data Source') or r.get('Datasource') or r.get('Data Source Caption')
                                )
                                mapped.append({
                                    'Source File': ds_name_val or os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Name': r.get('Data Source Name') or r.get('Data Source') or r.get('Datasource') or r.get('Data Source Caption') or 'N/A',
                                    'Table Name': r.get('Table Name') or r.get('From Table') or r.get('Table') or 'N/A',
                                    'Table Type': r.get('Table Type') or r.get('Type') or 'N/A',
                                })
                            if not mapped:
                                mapped = [{
                                    'Source File': os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Name': 'N/A', 'Table Name': 'N/A', 'Table Type': 'N/A',
                                }]
                            return mapped
                        if sheet_name == 'Columns' and (not base_rows or _missing_critical('Columns', base_rows)):
                            rows = _prep_col(raw_meta_list) or []
                            mapped = []
                            for r in rows:
                                ds_name_val = (
                                    r.get('Data Source Name') or r.get('Data Source') or r.get('Datasource') or r.get('Data Source Caption')
                                )
                                mapped.append({
                                    'Source File': ds_name_val or os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Name': r.get('Data Source Name') or r.get('Data Source') or r.get('Datasource') or r.get('Data Source Caption') or 'N/A',
                                    'From Table': r.get('From Table') or r.get('Table') or r.get('Table Name') or 'N/A',
                                    'Field Name': r.get('Field Name') or r.get('Field') or r.get('Column Name') or 'N/A',
                                    'Field Type': r.get('Field Type') or r.get('Data Type') or 'N/A',
                                    'Measure/Attribute': r.get('Measure/Attribute') or r.get('Role') or 'N/A',
                                    'formula': r.get('formula') or r.get('Formula') or r.get('Calculation') or r.get('Calculated Field') or '',
                                })
                            if not mapped:
                                mapped = [{
                                    'Source File': os.path.splitext(os.path.basename(base_name))[0],
                                    'File Type': 'Published Datasource',
                                    'Data Source Name': 'N/A', 'From Table': 'N/A', 'Field Name': 'N/A', 'Field Type': 'N/A', 'Measure/Attribute': 'N/A', 'formula': 'N/A',
                                }]
                            return mapped
                    except Exception as _e:
                        log_error(f"Fallback population failed for {sheet_name}: {_e}", exc_info=True)
                    return base_rows

                # Optionally collect after-fallback debug
                _after_fallback_debug = {}
                for legacy_name in legacy_order:
                    if legacy_name == 'Data Source':
                        # Prefer singular, but fall back to plural if needed
                        if 'Data Source' in processed_data:
                            source_key = 'Data Source'
                        elif 'Data Sources' in processed_data:
                            source_key = 'Data Sources'
                        elif 'data source' in processed_ci:
                            source_key = next(k for k in processed_data.keys() if k.lower() == 'data source')
                        elif 'data sources' in processed_ci:
                            source_key = next(k for k in processed_data.keys() if k.lower() == 'data sources')
                        else:
                            source_key = 'Data Source'
                    else:
                        # Try exact then case-insensitive fallback
                        if legacy_name in processed_data:
                            source_key = legacy_name
                        elif legacy_name.strip().lower() in processed_ci:
                            source_key = next(k for k in processed_data.keys() if k.lower() == legacy_name.strip().lower())
                        else:
                            source_key = legacy_name
                    data = processed_data.get(source_key, [])
                    if isinstance(data, dict):
                        data = [data]
                    if not isinstance(data, list):
                        data = []
                    # Apply fallback population for key sheets always; the helper will decide if rebuild is needed
                    if legacy_name in ('Data Source', 'Tables', 'Columns'):
                        data = _fallback_rows(legacy_name, data)
                    log_info(f"Sheet '{legacy_name}': {len(data)} rows (from key '{source_key}')")

                    # Track for after-fallback debug
                    try:
                        _after_fallback_debug[legacy_name] = (data[:25] if isinstance(data, list) else data)
                    except Exception:
                        pass

                    # Create a new sheet with truncated name if necessary
                    sheet_title = legacy_name[:31]
                    ws = wb.create_sheet(title=sheet_title)

                    # Determine headers: enforce legacy schema
                    headers = legacy_columns.get(legacy_name, (list(data[0].keys()) if data else []))
                    if headers:
                        log_debug(f"Writing headers: {headers}")
                        ws.append(headers)

                        # Apply header styles
                        for cell in ws[1]:
                            cell.font = header_font
                            cell.fill = header_fill

                        # Write data rows with progress logging using legacy columns
                        if data:
                            # Special handling for Summary: convert Category/Metric/Value rows to single legacy row
                            if legacy_name == 'Summary':
                                try:
                                    # Build a lookup for metrics
                                    metric_map = {}
                                    for r in data:
                                        if isinstance(r, dict):
                                            key = str(r.get('Metric', '')).strip()
                                            val = r.get('Value', 'N/A')
                                            if key:
                                                metric_map[key] = val
                                    # Compose the single legacy row
                                    legacy_row = [
                                        metric_map.get('Name', processed_data.get('Summary', [{}])[0].get('Value', 'N/A')),
                                        metric_map.get('Type', 'WORKBOOK'),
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
                                    log_debug("Wrote legacy Summary row")
                                    # Skip generic row writing for Summary
                                    continue
                                except Exception as e:
                                    log_error(f"Error transforming Summary sheet to legacy schema: {str(e)}", exc_info=True)
                                    # Fall back to generic row writing below
                            # Prepare renaming map for this sheet
                            rename_map = legacy_renames_by_sheet.get(legacy_name, {})
                            log_interval = max(1, len(data) // 10)  # Log progress every 10%
                            for i, row in enumerate(data):
                                try:
                                    # Build cells honoring legacy headers, applying source->legacy mapping
                                    row_ci = { (k.strip().lower() if isinstance(k, str) else k): v for k, v in row.items() }
                                    cells = []
                                    for header in headers:
                                        if header in row:
                                            cells.append(row.get(header))
                                            continue
                                        # try case-insensitive direct match
                                        h_key = header.strip().lower()
                                        if h_key in row_ci:
                                            cells.append(row_ci[h_key])
                                            continue
                                        # try mapped synonym: find any source key that maps to this legacy header
                                        value = None
                                        # try sheet-specific aliases
                                        alias_map = legacy_aliases_by_sheet.get(legacy_name, {})
                                        for alias in alias_map.get(header, []):
                                            # exact
                                            if alias in row:
                                                value = row[alias]
                                                break
                                            # ci
                                            ak = alias.strip().lower()
                                            if ak in row_ci:
                                                value = row_ci[ak]
                                                break
                                        for src_key, legacy_key in legacy_renames_by_sheet.get(legacy_name, {}).items():
                                            if legacy_key == header:
                                                # try exact first
                                                if src_key in row:
                                                    value = row[src_key]
                                                    break
                                                # try case-insensitive
                                                sk = src_key.strip().lower()
                                                if sk in row_ci:
                                                    value = row_ci[sk]
                                                    break
                                        # Extra fallback logic for Relationships critical columns
                                        if legacy_name == 'Relationships':
                                            hk = header.strip().lower()
                                            if hk == 'source table' and (value is None or str(value).strip() in ('', 'N/A', 'Detected')):
                                                for k in ['primary_table', 'From Table', 'Table Name', 'Table']:
                                                    kv = row.get(k) or row_ci.get(k.lower())
                                                    if kv:
                                                        value = kv
                                                        break
                                                # Parse from conditions if still empty
                                                if (value is None or str(value).strip() in ('', 'N/A', 'Detected')):
                                                    conds = row.get('conditions') or row.get('Conditions')
                                                    if isinstance(conds, list) and conds:
                                                        left = conds[0].get('left') or conds[0].get('Left')
                                                        if isinstance(left, str):
                                                            # Extract token before '.' or inside []
                                                            import re
                                                            m = re.search(r"\[([^\]]+)\]", left)
                                                            value = m.group(1) if m else left.split('.')[0]
                                            if hk == 'target table' and (value is None or str(value).strip() in ('', 'N/A', 'Detected')):
                                                for k in ['foreign_table', 'To Table']:
                                                    kv = row.get(k) or row_ci.get(k.lower())
                                                    if kv:
                                                        value = kv
                                                        break
                                                if (value is None or str(value).strip() in ('', 'N/A', 'Detected')):
                                                    conds = row.get('conditions') or row.get('Conditions')
                                                    if isinstance(conds, list) and conds:
                                                        right = conds[0].get('right') or conds[0].get('Right')
                                                        if isinstance(right, str):
                                                            import re
                                                            m = re.search(r"\[([^\]]+)\]", right)
                                                            value = m.group(1) if m else right.split('.')[0]
                                            if hk == 'join type' and (value is None or str(value).strip() == ''):
                                                value = row.get('join_type') or row_ci.get('join_type') or row.get('Join Type')
                                            if hk == 'cardinality' and (value is None or str(value).strip() == ''):
                                                value = row.get('cardinality') or row_ci.get('cardinality')

                                        # Extra fallback logic for Data Source sheet from nested 'connection'
                                        if legacy_name == 'Data Source':
                                            hk = header.strip().lower()
                                            conn = row.get('connection') if isinstance(row.get('connection'), dict) else {}
                                            if (value is None or str(value).strip() in ('', 'N/A')) and isinstance(conn, dict):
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
                                            # Derive Data Source Caption from available name fields
                                            if (value is None or str(value).strip() in ('', 'N/A')) and header == 'Data Source Caption':
                                                value = row.get('Datasource Name') or row.get('Data Source Name') or row.get('name')

                                        # Extra fallback logic for Tables/Columns: derive table/name
                                        if legacy_name in ('Tables', 'Columns'):
                                            hk = header.strip().lower()
                                            if hk in ('table name', 'from table') and (value is None or str(value).strip() in ('', 'N/A')):
                                                t = row.get('Table') or row.get('table')
                                                if isinstance(t, dict):
                                                    value = t.get('name') or t.get('caption')
                                                if value in (None, '', 'N/A'):
                                                    value = row.get('Table Name') or row.get('From Table') or row.get('name')

                                        # Extra fallback logic for Sheet Level Filters: backfill critical fields
                                        if legacy_name == 'Sheet Level Filters':
                                            def _is_blank(v) -> bool:
                                                try:
                                                    s = str(v).strip().lower()
                                                    return s in ('', 'n/a', 'na', 'none', 'null', 'nan')
                                                except Exception:
                                                    return False
                                            hk = header.strip().lower()
                                            if hk == 'worksheet name':
                                                if value is None or _is_blank(value):
                                                    value = (
                                                        row.get('Worksheet Name') or row_ci.get('worksheet name') or
                                                        row.get('Worksheet') or row_ci.get('worksheet') or
                                                        row.get('Sheet') or row_ci.get('sheet') or
                                                        row.get('Name') or row_ci.get('name')
                                                    )
                                            if hk == 'field name':
                                                if value is None or _is_blank(value):
                                                    value = (
                                                        row.get('Field Name') or row_ci.get('field name') or
                                                        row.get('Field') or row_ci.get('field') or
                                                        row.get('Column Name') or row_ci.get('column name')
                                                    )
                                            if hk == 'selection':
                                                if value is None or _is_blank(value):
                                                    value = (
                                                        row.get('Selection') or row_ci.get('selection') or
                                                        row.get('Filter Value') or row_ci.get('filter value') or row_ci.get('filtervalue') or
                                                        row.get('Values') or row_ci.get('values') or
                                                        row.get('Value') or row_ci.get('value')
                                                    )
                                            if hk == 'filter value':
                                                if value is None or _is_blank(value):
                                                    value = (
                                                        row.get('Filter Value') or row_ci.get('filter value') or row_ci.get('filtervalue') or
                                                        row.get('Values') or row_ci.get('values') or
                                                        row.get('Value') or row_ci.get('value') or
                                                        row.get('Selection') or row_ci.get('selection')
                                                    )

                                        cells.append('N/A' if value is None else value)

                                    ws.append(cells)
                                    if (i + 1) % log_interval == 0 or i == len(data) - 1:
                                        log_debug(f"Processed {i+1}/{len(data)} rows in sheet '{legacy_name}'")
                                except Exception as e:
                                    log_error(f"Error writing row {i+1} to sheet '{legacy_name}': {str(e)}", exc_info=True)
                                    continue
                    
                    try:
                        # Auto-adjust column widths with logging
                        log_debug(f"Adjusting column widths for sheet: {legacy_name}")
                        for column in ws.columns:
                            max_length = 0
                            column_letter = column[0].column_letter
                            for cell in column:
                                try:
                                    cell_value = str(cell.value) if cell.value is not None else ""
                                    if len(cell_value) > max_length:
                                        max_length = len(cell_value)
                                except Exception as e:
                                    log_debug(f"Error measuring cell width: {str(e)}", exc_info=True)
                                    
                            adjusted_width = (max_length + 2) * 1.2
                            # Constrain width between 10 and 50 characters
                            adjusted_width = max(10, min(adjusted_width, 50))
                            ws.column_dimensions[column_letter].width = adjusted_width
                    
                    except Exception as e:
                        log_error(f"Error adjusting column widths: {str(e)}", exc_info=True)
                        # Continue with the export even if column width adjustment fails
                
                # Removed writing of any debug JSON files by request; Excel export remains unchanged

                # Save the workbook with error handling
                try:
                    log_info(f"Saving workbook to: {output_path}")
                    wb.save(output_path)
                    log_info(f"Successfully saved metadata to: {output_path}")
                    
                    # Clean up temporary directory if it exists
                    if temp_dir and os.path.exists(temp_dir):
                        log_debug(f"Cleaning up temporary directory: {temp_dir}")
                        import shutil
                        shutil.rmtree(temp_dir, ignore_errors=True)
                    
                    return output_path
                    
                except PermissionError as e:
                    error_msg = f"Permission denied when saving to {output_path}. Make sure the file is not open in another program."
                    log_error(error_msg, exc_info=True)
                    raise FileProcessingError(
                        error_msg,
                        {"output_path": output_path, "error": str(e)}
                    ) from e
                    
                except Exception as e:
                    error_msg = f"Error saving to Excel: {str(e)}"
                    log_error(error_msg, exc_info=True)
                    raise FileProcessingError(
                        error_msg,
                        {"output_path": output_path, "error": str(e)}
                    ) from e
                    
                finally:
                    # Ensure temporary directory is cleaned up even if an error occurs
                    if temp_dir and os.path.exists(temp_dir):
                        try:
                            log_debug(f"Cleaning up temporary directory after error: {temp_dir}")
                            import shutil
                            shutil.rmtree(temp_dir, ignore_errors=True)
                        except Exception as cleanup_error:
                            log_error(f"Error cleaning up temporary directory: {str(cleanup_error)}", exc_info=True)
                    
            except Exception as e:
                error_msg = f"Error processing {file_path}: {str(e)}"
                log_error(error_msg, exc_info=True)
                raise FileProcessingError(
                    error_msg,
                    {"file_path": file_path, "error": str(e)}
                ) from e
                error_msg = f"Error saving to Excel: {str(e)}"
                print(error_msg)
                import traceback
                traceback.print_exc()
                return None
            
        except Exception as e:
            print(f"Error processing {file_path}: {str(e)}")
            import traceback
            traceback.print_exc()
            return None
            
        finally:
            # Clean up temporary directory if created
            if temp_dir and os.path.exists(temp_dir):
                self.file_ops.cleanup_temp_directory(temp_dir)
    
    @handle_errors
    @handle_file_operation
    def process_directory(self, directory: str, recursive: bool = False) -> List[str]:
        """
        Process all Tableau files in a directory.
        
        Args:
            directory: Directory containing Tableau files
            recursive: Whether to search subdirectories
            
        Returns:
            List of paths to generated Excel files
            
        Raises:
            FileProcessingError: If there's an error processing the directory or files
        """
        log_info(f"Processing directory: {directory}", recursive=recursive)
        
        if not os.path.isdir(directory):
            error_msg = f"Directory not found: {directory}"
            log_error(error_msg)
            raise FileNotFoundError(error_msg)
            
        output_files = []
        processed_count = 0
        error_count = 0
        
        # Define file extensions to search for (without dot)
        extensions = ['twb', 'twbx', 'tds', 'tdsx']
        
        try:
            log_info(f"Searching for Tableau files in: {directory}" + (" (recursively)" if recursive else ""))
            
            # Gather matching files
            if recursive:
                file_paths = list(self.file_ops.find_files(directory, extensions))
            else:
                # Shallow scan only
                file_paths = []
                try:
                    for name in os.listdir(directory):
                        full_path = os.path.join(directory, name)
                        if os.path.isfile(full_path) and self.file_ops.get_file_extension(full_path) in extensions:
                            file_paths.append(full_path)
                except Exception as e:
                    error_msg = f"Error listing directory {directory}: {str(e)}"
                    log_error(error_msg, exc_info=True)
                    raise
            
            log_info(f"Found {len(file_paths)} files to process")
            
            for i, file_path in enumerate(file_paths, 1):
                try:
                    log_info(f"Processing file {i}/{len(file_paths)}: {file_path}")
                    output_file = self.process_file(file_path)
                    if output_file:
                        output_files.append(output_file)
                        processed_count += 1
                        log_info(f"Successfully processed: {file_path}")
                
                except FileProcessingError:
                    error_count += 1
                    log_error(f"Skipping file due to error: {file_path}", exc_info=True)
                    continue
                except Exception:
                    error_count += 1
                    log_error(f"Unexpected error processing file: {file_path}", exc_info=True)
                    continue
            
            # Log summary of processing
            log_info(f"Processing complete. Successfully processed {processed_count} files with {error_count} errors.")
            
            if error_count > 0:
                log_warning(f"Encountered {error_count} errors during processing. Check the logs for details.")
            
            return output_files
            
        except Exception as e:
            error_msg = f"Error processing directory {directory}: {str(e)}"
            log_error(error_msg, exc_info=True)
            raise FileProcessingError(
                error_msg,
                {"directory": directory, "error": str(e), "processed_count": processed_count, "error_count": error_count}
            ) from e
        
        return output_files

def main():
    """Command-line interface for the Tableau Metadata Extractor."""
    parser = argparse.ArgumentParser(description='Extract metadata from Tableau files.')
    
    # Add arguments
    parser.add_argument('path', help='Path to a Tableau file or directory')
    parser.add_argument('-o', '--output', help='Output directory for Excel files')
    parser.add_argument('-r', '--recursive', action='store_true', 
                       help='Process files in subdirectories')
    
    # Parse arguments
    args = parser.parse_args()
    
    # Create extractor
    extractor = TableauMetadataExtractor(output_dir=args.output)
    
    # Process based on path type
    if os.path.isfile(args.path):
        extractor.process_file(args.path)
    elif os.path.isdir(args.path):
        extractor.process_directory(args.path, recursive=args.recursive)
    else:
        print(f"Error: Path not found: {args.path}")
        sys.exit(1)

if __name__ == "__main__":
    main()
