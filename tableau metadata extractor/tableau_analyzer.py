import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

def extract_twbx(twbx_path, extract_to):
    """Extract twbx file (which is a zip) to a temporary directory"""
    with zipfile.ZipFile(twbx_path, 'r') as zip_ref:
        zip_ref.extractall(extract_to)
    
    # Find the .twb file in the extracted contents
    for file in os.listdir(extract_to):
        if file.endswith('.twb'):
            return os.path.join(extract_to, file)
    return None
def count_datasources(root):
    """Count all data sources, including nested ones"""
    # Find all datasource elements that are not extracts
    datasources = []
    for ds in root.findall('.//datasource'):
        # Skip extract-only data sources
        if ds.get('inline', '').lower() != 'true' and not ds.get('name', '').startswith('Parameters'):
            datasources.append(ds)
    return len(datasources)

def count_tables(datasources):
    """Count unique tables across all data sources"""
    tables = set()
    for ds in datasources:
        # Check for named-connections first (Tableau 10.0+)
        connections = ds.findall('.//named-connections/named-connection/connection')
        if not connections:
            # Fallback to direct connection (older Tableau versions)
            connections = ds.findall('.//connection')
        
        for conn in connections:
            # Get table name from relation or other relevant elements
            table_name = conn.get('table', '') or conn.get('dbname', '')
            if table_name and table_name not in ['[No tables]', '[none]', '']:
                tables.add(table_name)
    return len(tables)

def count_columns(datasources):
    """Count all unique columns across all data sources"""
    columns = set()
    for ds in datasources:
        # Get all columns from this data source
        for col in ds.findall('.//column'):
            col_name = col.get('name', '')
            if col_name and not col_name.startswith(('[Calculation', '[Parameters.')):
                columns.add(col_name)
    return len(columns)

def analyze_tableau_file(file_path):
    """Analyze a Tableau workbook file (.twb or .twbx)"""
    temp_dir = None
    
    try:
        if file_path.lower().endswith('.twbx'):
            temp_dir = os.path.join(os.path.dirname(file_path), 'temp_extract')
            os.makedirs(temp_dir, exist_ok=True)
            twb_path = extract_twbx(file_path, temp_dir)
            if not twb_path:
                print(f"No .twb file found in {file_path}")
                return None
        else:
            twb_path = file_path
            
        # Parse the XML with error handling
        try:
            tree = ET.parse(twb_path)
            root = tree.getroot()
        except ET.ParseError as e:
            print(f"XML parsing error in {file_path}: {str(e)}")
            return None
        except Exception as e:
            print(f"Error parsing {file_path}: {str(e)}")
            return None

        # Initialize counts with default values
        result = {
            'Name of workbook': os.path.basename(file_path),
            'File Type': 'twbx' if file_path.lower().endswith('.twbx') else 'twb',
        }

        # Get all datasources first
        datasources = [ds for ds in root.findall('.//datasource') 
                      if ds.get('inline', '').lower() != 'true' 
                      and not ds.get('name', '').startswith('Parameters')]
        
        # Set counts
        result['Data Source count'] = count_datasources(root)
        result['Table count'] = count_tables(datasources)
        result['Total columns count'] = count_columns(datasources)
        
        # Rest of your existing code for other counts...
        # [Previous code for other counts remains the same]
        
        return result
        
    except Exception as e:
        print(f"Error analyzing {file_path}: {str(e)}")
        return None
    finally:
        # Clean up temporary directory if created
        if temp_dir and os.path.exists(temp_dir):
            import shutil
            shutil.rmtree(temp_dir, ignore_errors=True)
            
def count_mark_types(datasources):
    """Count different types of marks used in the workbook"""
    mark_types = defaultdict(int)
    
    for ds in datasources:
        for worksheet in ds.findall('.//worksheet'):
            for marks in worksheet.findall('.//marks'):
                mark_type = marks.get('mark-type', '').lower()
                if mark_type:
                    mark_types[mark_type] += 1
    
    return mark_types

def count_custom_sql(datasources):
    """Count custom SQL queries in data sources"""
    count = 0
    for ds in datasources:
        for connection in ds.findall('.//connection'):
            if connection.get('dbname') == 'Custom SQL Query':
                count += 1
    return count

def count_initial_sql(datasources):
    """Count initial SQL statements in data sources"""
    count = 0
    for ds in datasources:
        for connection in ds.findall('.//connection'):
            if connection.find('.//relation/connection/relation/connection') is not None:
                if 'Initial SQL' in ET.tostring(connection, encoding='unicode'):
                    count += 1
    return count

def analyze_tableau_file(file_path):
    """Analyze a Tableau workbook file (.twb or .twbx)"""
    temp_dir = None
    
    try:
        if file_path.lower().endswith('.twbx'):
            temp_dir = os.path.join(os.path.dirname(file_path), 'temp_extract')
            os.makedirs(temp_dir, exist_ok=True)
            twb_path = extract_twbx(file_path, temp_dir)
            if not twb_path:
                print(f"No .twb file found in {file_path}")
                return None
        else:
            twb_path = file_path
            
        # Parse the XML with error handling
        try:
            tree = ET.parse(twb_path)
            root = tree.getroot()
        except ET.ParseError as e:
            print(f"XML parsing error in {file_path}: {str(e)}")
            return None
        except Exception as e:
            print(f"Error parsing {file_path}: {str(e)}")
            return None

        # Initialize counts with default values
        result = {
            'Name of workbook': os.path.basename(file_path),
            'File Type': 'twbx' if file_path.lower().endswith('.twbx') else 'twb',
            'Data Source count': 0,
            'Table count': 0,
            'Initial SQL count': 0,
            'Custom SQL count': 0,
            'Dashboards count': 0,
            'Sheets count': 0,
            'Total columns count': 0,
            'Parameters count': 0,
            'Filter count': 0,
            'Calculation count': 0,
            'LOD Calculation count': 0,
            'Groups count': 0,
            'sets count': 0,
            'Automatic count': 0,
            'Bar count': 0,
            'Line count': 0,
            'Area count': 0,
            'Square count': 0,
            'Circle count': 0,
            'Shape count': 0,
            'Text count': 0,
            'Maps count': 0,
            'Pie count': 0,
            'Gantt bar count': 0,
            'Polygon count': 0,
            'Density count': 0
        }

        # Safely get elements with error handling
        def safe_find_all(element, path, default=None):
            try:
                return element.findall(path)
            except Exception:
                return default or []

        # Get all datasources
        datasources = safe_find_all(root, './/datasource', [])
        result['Data Source count'] = len(datasources)

        # Count tables (unique by name)
        tables = set()
        for ds in datasources:
            for table in safe_find_all(ds, './/table', []):
                table_name = table.get('name', '')
                if table_name and table_name != '[No tables]':
                    tables.add(table_name)
        result['Table count'] = len(tables)

        # Count SQL types
        result['Custom SQL count'] = count_custom_sql(datasources)
        result['Initial SQL count'] = count_initial_sql(datasources)

        # Count dashboards and worksheets
        result['Dashboards count'] = len(safe_find_all(root, './/dashboard', []))
        result['Sheets count'] = len(safe_find_all(root, './/worksheet', []))

        # Count columns (from all tables)
        columns = set()
        for ds in datasources:
            for col in safe_find_all(ds, './/column', []):
                col_name = col.get('name', '')
                if col_name and not col_name.startswith('[Calculation_'):
                    columns.add(col_name)
        result['Total columns count'] = len(columns)

        # Count parameters, filters, calculations, etc.
        result['Parameters count'] = len(safe_find_all(root, './/column[@param="true"]', []))
        result['Filter count'] = len(safe_find_all(root, './/filter', []))
        result['Calculation count'] = len(safe_find_all(root, './/column[@caption]', []))
        
        # Count LOD calculations
        lod_count = 0
        for col in safe_find_all(root, './/column', []):
            formula = col.get('formula', '')
            if formula and '{' in formula and '}' in formula:
                lod_count += 1
        result['LOD Calculation count'] = lod_count

        result['Groups count'] = len(safe_find_all(root, './/group', []))
        result['sets count'] = len(safe_find_all(root, './/set', []))

        # Count mark types
        mark_types = count_mark_types(datasources)
        for mark_type, count in mark_types.items():
            mark_key = f"{mark_type.capitalize()} count"
            if mark_key in result:
                result[mark_key] = count

        return result
        
    except Exception as e:
        print(f"Error analyzing {file_path}: {str(e)}")
        return None
    finally:
        # Clean up temporary directory if created
        if temp_dir and os.path.exists(temp_dir):
            import shutil
            shutil.rmtree(temp_dir, ignore_errors=True)

def create_excel_report(results, output_file):
    """Create an Excel report from the analysis results"""
    if not results:
        print("No valid results to create report")
        return
    
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tableau Analysis Report"
    
    # Headers
    headers = list(results[0].keys())
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')
    
    # Data
    for row_num, result in enumerate(results, 2):
        for col_num, header in enumerate(headers, 1):
            ws.cell(row=row_num, column=col_num, value=result.get(header, 0))
    
    # Auto-size columns
    for col_num, header in enumerate(headers, 1):
        # Fixed the max() function call here
        max_length = max(
            len(str(header)),
            max((len(str(row.get(header, ''))) for row in results if row.get(header) is not None), 
            default=10
        ))
        ws.column_dimensions[get_column_letter(col_num)].width = min(max_length + 2, 30)
    
    # Save the workbook
    wb.save(output_file)
    print(f"Report saved to {output_file}")

def main():
    if len(sys.argv) != 2:
        print("Usage: python tableau_analyzer.py <folder_path>")
        sys.exit(1)
    
    folder_path = sys.argv[1]
    if not os.path.isdir(folder_path):
        print(f"Error: {folder_path} is not a valid directory")
        sys.exit(1)
    
    # Find all .twb and .twbx files
    tableau_files = []
    for ext in ('*.twb', '*.twbx'):
        tableau_files.extend(Path(folder_path).rglob(ext))
    
    if not tableau_files:
        print(f"No .twb or .twbx files found in {folder_path}")
        sys.exit(0)
    
    print(f"Found {len(tableau_files)} Tableau files to analyze...")
    
    # Analyze each file
    results = []
    for file_path in tableau_files:
        print(f"Analyzing {file_path}...")
        result = analyze_tableau_file(str(file_path))
        if result:
            results.append(result)
    
    if not results:
        print("No valid results to generate report")
        return
    
    # Create output filename with timestamp
    from datetime import datetime
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = os.path.join(folder_path, f"tableau_analysis_{timestamp}.xlsx")
    
    # Generate Excel report
    create_excel_report(results, output_file)

if __name__ == "__main__":
    main()
