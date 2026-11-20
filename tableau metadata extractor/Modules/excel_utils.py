import os
import logging
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
import streamlit as st
from typing import List, Dict, Any, Optional

# Import the MetadataExcelGenerator from metadata_excel_generator
from Modules.metadata_excel_generator import save_metadata_to_excel

def save_to_excel(
    data_sources: List[Dict[str, Any]] = None,
    worksheets: List[Dict[str, Any]] = None,
    tables: List[Dict[str, Any]] = None,
    joins: List[Dict[str, Any]] = None,
    relationships: List[Dict[str, Any]] = None,
    columns: List[Dict[str, Any]] = None,
    source_filters: List[Dict[str, Any]] = None,
    sheet_filters: List[Dict[str, Any]] = None,
    dashboard_names: List[Dict[str, Any]] = None,
    worksheet_names: List[Dict[str, Any]] = None,
    base_name: str = None,
    downloads_dir: str = None,
    **kwargs  # Accept additional keyword arguments for future compatibility
) -> str:
    """
    Save metadata to Excel using the MetadataExcelGenerator with consistent multi-sheet output.
    
    Args:
        data_sources: List of data source metadata dictionaries
        worksheets: List of worksheet metadata dictionaries
        tables: List of table metadata dictionaries
        joins: List of join metadata dictionaries
        relationships: List of relationship metadata dictionaries
        columns: List of column metadata dictionaries
        source_filters: List of source filter metadata dictionaries
        sheet_filters: List of sheet filter metadata dictionaries
        dashboard_names: List of dashboard name metadata dictionaries
        worksheet_names: List of worksheet name metadata dictionaries
        base_name: Base name for the output file (without extension or timestamp)
        downloads_dir: Directory where the Excel file should be saved
        **kwargs: Additional keyword arguments for future compatibility
        
    Returns:
        str: Path to the created Excel file, or empty string if an error occurred
    """
    try:
        import streamlit as st
        from datetime import datetime
        
        # Check if we have any data to save
        has_data = any([data_sources, worksheets, tables, joins, relationships, columns, 
                       source_filters, sheet_filters, dashboard_names, worksheet_names])
        
        if not has_data:
            st.warning("No data provided to save. Skipping Excel export.")
            return ""
        
        # Set default values
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = (base_name or f"tableau_metadata_{timestamp}").strip()
        
        # Clean up base_name to remove any invalid characters
        import re
        base_name = re.sub(r'[\\/*?[\]\":|<>]', '_', base_name)
        
        # Set default downloads directory if not provided
        if not downloads_dir:
            try:
                # Prefer the shared combined directory defined by tableau_api
                from Modules.tableau_api import combined_metadata_dir
                downloads_dir = combined_metadata_dir
            except Exception:
                # Fallback to a local Extracted/combined beside the package
                base_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'Extracted')
                downloads_dir = os.path.join(base_dir, 'combined')
        os.makedirs(downloads_dir, exist_ok=True)

        # Build metadata dict using only supported sheets with unified casing
        metadata: Dict[str, List[Dict[str, Any]]] = {}
        if data_sources:
            metadata['Data Source'] = data_sources
        if worksheets:
            metadata['Worksheets'] = worksheets
        if tables:
            metadata['Tables'] = tables
        if relationships:
            metadata['Relationships'] = relationships
        if columns:
            metadata['Columns'] = columns
        if source_filters:
            metadata['Source Level Filters'] = source_filters
        if sheet_filters:
            metadata['Sheet Level Filters'] = sheet_filters

        if not metadata:
            st.error("No valid data was added to the Excel file.")
            return ""

        # Compose output full path and delegate to unified saver
        output_path = os.path.join(downloads_dir, f"{base_name}.xlsx")
        result_path = save_metadata_to_excel(metadata, output_path=output_path)

        if not result_path or not os.path.exists(result_path):
            raise Exception(f"Failed to create Excel file at {output_path}")

        file_size = os.path.getsize(result_path) / (1024 * 1024)
        logging.info(f"Successfully saved metadata to {result_path} ({file_size:.2f} MB)")
        if st is not None:
            st.success(f"Successfully saved metadata to {os.path.basename(result_path)} ({file_size:.2f} MB)")
        return result_path
        
    except Exception as e:
        error_msg = f"Error in save_to_excel: {str(e)}"
        logging.error(error_msg)
        if st is not None:
            st.error(error_msg)
        
        # Log full traceback for debugging
        import traceback
        logging.error(traceback.format_exc())
        
        return ""

def save_to_excel_enhanced(df, file_path, sheet_name='Metadata', multi_sheet_data=None):
    """
    Enhanced save function that uses save_metadata_to_excel for consistent Excel generation.
    Args:
        df: DataFrame containing the data to save (for backward compatibility)
        file_path: Full path where the Excel file should be saved
        sheet_name: Name of the sheet to save the data to (default: 'Metadata')
        multi_sheet_data: Dictionary of {sheet_name: DataFrame} for multi-sheet output
    Returns:
        str: Path to the created Excel file, or None if an error occurred
    """
    import pandas as pd
    import os
    # Prepare data for export
    excel_data = {}
    if multi_sheet_data:
        for k, v in multi_sheet_data.items():
            if isinstance(v, pd.DataFrame):
                excel_data[k] = v.to_dict(orient='records')
            else:
                excel_data[k] = v
    elif df is not None:
        if isinstance(df, pd.DataFrame):
            excel_data[sheet_name] = df.to_dict(orient='records')
        else:
            excel_data[sheet_name] = df
    else:
        return None
    return save_metadata_to_excel(excel_data, output_path=file_path)

    """
    Enhanced save function that uses MetadataExcelGenerator for consistent Excel generation.
    
    Args:
        df: DataFrame containing the data to save (for backward compatibility)
        file_path: Full path where the Excel file should be saved
        sheet_name: Name of the sheet to save the data to (default: 'Metadata')
        multi_sheet_data: Dictionary of {sheet_name: DataFrame} for multi-sheet output
        
    Returns:
        str: Path to the created Excel file, or None if an error occurred
    """
    try:
        import traceback
        from datetime import datetime
        import streamlit as st
        
        # Ensure we have data to save
        if df is None and not multi_sheet_data:
            st.warning("No data to save. Skipping Excel export.")
            return None
            
        # Ensure output directory exists
        output_dir = os.path.dirname(file_path)
        if output_dir and not os.path.exists(output_dir):
            os.makedirs(output_dir, exist_ok=True)
        
        # Generate a unique filename with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        base_name = os.path.splitext(os.path.basename(file_path))[0]
        if not base_name.endswith(timestamp):  # Avoid duplicate timestamps
            base_name = f"{base_name}_{timestamp}"
        
        # Create Excel generator
        excel_generator = MetadataExcelGenerator(output_dir=output_dir)
        success = True
        
        # Handle multi-sheet data if provided
        if multi_sheet_data and isinstance(multi_sheet_data, dict):
            for sheet, sheet_df in multi_sheet_data.items():
                if sheet_df is not None and not sheet_df.empty:
                    data = sheet_df.to_dict('records')
                    if not excel_generator.add_data(sheet, data):
                        st.warning(f"Warning: Failed to add data to sheet: {sheet}")
        # Handle single-sheet data (backward compatibility)
        elif df is not None and not df.empty:
            data = df.to_dict('records')
            if not excel_generator.add_data(sheet_name, data):
                st.error(f"Failed to add data to sheet: {sheet_name}")
                success = False
        
        # Only save if we successfully added data
        if success and excel_generator.has_data():
            result_path = excel_generator.save(base_name)
            
            if not os.path.exists(result_path):
                st.error(f"Failed to create Excel file at {result_path}")
                return None
                
            file_size = os.path.getsize(result_path) / (1024 * 1024)  # Convert to MB
            st.success(f"Successfully saved to Excel: {os.path.basename(result_path)} "
                     f"({file_size:.2f} MB, {len(excel_generator.get_sheets())} sheets)")
            
            return result_path
        else:
            st.error("No valid data to save to Excel")
            return None
            
    except Exception as e:
        error_msg = f"Error in save_to_excel_enhanced: {str(e)}"
        st.error(error_msg)
        st.text(traceback.format_exc())
        return None

def format_excel(file_path):
    """Format Excel file with proper styling"""
    try:
        import traceback
        
        if not os.path.exists(file_path):
            st.error(f"File not found for formatting: {file_path}")
            return False
            
        st.info(f"Starting to format Excel file: {file_path}")
        
        try:
            wb = load_workbook(file_path)
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                               top=Side(style='thin'), bottom=Side(style='thin'))
            header_font = Font(bold=True)
            fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            alignment = Alignment(horizontal="center", vertical="center")

            for sheet in wb.sheetnames:
                try:
                    ws = wb[sheet]
                    st.info(f"Formatting sheet: {sheet}")
                    
                    # Format header row
                    if ws.max_row > 0:  # Check if there are any rows
                        for cell in ws[1]:
                            cell.font = header_font
                            cell.border = thin_border
                            cell.fill = fill
                            cell.alignment = alignment
                    
                    # Format data rows if they exist
                    if ws.max_row > 1:
                        for row in ws.iter_rows(min_row=2):
                            for cell in row:
                                cell.border = thin_border
                                cell.alignment = Alignment(horizontal="left", vertical="center")
                    
                    # Auto-adjust column widths
                    for column in ws.columns:
                        if not column:  # Skip empty columns
                            continue
                            
                        max_length = 0
                        column_letter = column[0].column_letter
                        
                        for cell in column:
                            try:
                                if cell.value and len(str(cell.value)) > max_length:
                                    max_length = len(str(cell.value))
                            except Exception as e:
                                st.warning(f"Error processing cell value: {e}")
                                continue
                                
                        if max_length > 0:  # Only adjust if we have content
                            adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
                            ws.column_dimensions[column_letter].width = adjusted_width
                    
                except Exception as sheet_error:
                    st.error(f"Error formatting sheet '{sheet}': {str(sheet_error)}")
                    st.text(traceback.format_exc())
                    continue  # Continue with next sheet even if one fails

            # Save the formatted file
            temp_path = file_path + ".tmp"
            wb.save(temp_path)
            
            # Replace original file with the formatted one
            if os.path.exists(temp_path):
                if os.path.exists(file_path):
                    os.remove(file_path)
                os.rename(temp_path, file_path)
                st.success(f"Successfully formatted Excel file: {file_path}")
                return True
            else:
                st.error(f"Failed to save formatted file: {temp_path}")
                return False
                
        except Exception as e:
            st.error(f"Error in format_excel: {str(e)}")
            st.text(traceback.format_exc())
            return False
            
    except Exception as e:
        st.error(f"Unexpected error in format_excel: {str(e)}")
        st.text(traceback.format_exc())
        return False
