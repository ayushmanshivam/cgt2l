import json
import tableauserverclient as TSC
import tkinter as tk
from tkinter import messagebox, Menu, filedialog, ttk
import os
import zipfile
import xml.etree.ElementTree as ET
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side, Alignment, PatternFill
import logging

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Get the directory where the script is located
script_dir = os.path.dirname(os.path.abspath(__file__))

# Load configuration from config.json
try:
    with open(os.path.join(script_dir, 'config.json'), 'r') as f:
        config = json.load(f)
except FileNotFoundError:
    messagebox.showerror("Error", "config.json file not found. Please ensure it is in the same directory as the script.")
    raise

server_url = config.get('server_url')
pat_name = config.get('pat_name')
pat_secret = config.get('pat_secret')
site_id = config.get('site_id')

class TableauApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Tableau Metadata Extractor")
        self.root.geometry("500x300")
        self.root.configure(bg="#f0f0f0")
        self.file_path = None

        self.create_widgets()

    def create_widgets(self):
        style = ttk.Style()
        style.configure("TLabel", font=("Helvetica", 12), background="#f0f0f0")
        style.configure("TButton", font=("Helvetica", 12))

        self.label = ttk.Label(self.root, text="Load content from Tableau Server or select a file manually")
        self.label.pack(pady=10)

        self.option_var = tk.StringVar(self.root)
        self.option_var.set("Workbooks")

        self.option_menu = ttk.OptionMenu(self.root, self.option_var, "Workbooks", "Workbooks", "Published Data Sources")
        self.option_menu.pack(pady=10)

        self.load_button = ttk.Button(self.root, text="Load Content", command=show_content)
        self.load_button.pack(pady=10)

        self.browse_button = ttk.Button(self.root, text="Select Local File", command=self.select_file)
        self.browse_button.pack(pady=10)

        self.progress = ttk.Progressbar(self.root, orient=tk.HORIZONTAL, length=400, mode='determinate')
        self.progress.pack(pady=10)

    def select_file(self):
        self.file_path = filedialog.askopenfilename(
            title="Select Tableau .twb or .twbx File",
            filetypes=[("Tableau Workbook", "*.twb *.twbx")]
        )
        if self.file_path:
            base_name = os.path.basename(self.file_path).rsplit('.', 1)[0]
            self.extract_metadata(self.file_path, base_name)

    def extract_twb_from_twbx(self, twbx_file_path):
        with zipfile.ZipFile(twbx_file_path, 'r') as z:
            for file in z.namelist():
                if file.endswith('.twb'):
                    z.extract(file, os.path.dirname(twbx_file_path))
                    return os.path.join(os.path.dirname(twbx_file_path), file)
        return None

    def extract_metadata(self, file_path, base_name):
        if not file_path:
            messagebox.showerror("Error", "No file selected.")
            return

        self.progress.start()

        if file_path.endswith('.twbx'):
            twb_file_path = self.extract_twb_from_twbx(file_path)
            if not twb_file_path:
                self.progress.stop()
                messagebox.showerror("Error", "No .twb file found in the .twbx archive.")
                return
        else:
            twb_file_path = file_path

        try:
            tree = ET.parse(twb_file_path)
            root = tree.getroot()

            data_sources, worksheets, tables, joins, relationships, columns, source_filters, sheet_filters = [], [], [], [], [], [], [], []
            unique_columns, unique_tables = set(), set()
            dashboard_names, worksheet_names = set(), set()

            for datasource in root.findall('.//datasource'):
                ds_caption, connection_info = self.parse_datasource_info(datasource)
                ds_tables, ds_unique_tables = self.parse_relations(datasource, ds_caption)
                tables.extend(ds_tables)
                unique_tables.update(ds_unique_tables)

                for column in datasource.findall('.//column'):
                    col_key, col_data = self.parse_column_info(column, ds_caption, ds_tables)
                    if col_key not in unique_columns:
                        unique_columns.add(col_key)
                        columns.append(col_data)

                data_sources.append({
                    'Data Source Caption': ds_caption,
                    'Connection Type': connection_info['type'],
                    'dbname': connection_info['dbname'],
                    'schema': connection_info['schema'],
                    'service': connection_info['service'],
                    'username': connection_info['username'],
                    'warehouse': connection_info['warehouse'],
                    'server': connection_info['server'],
                    'port': connection_info['port']
                })

                source_filters.extend(self.parse_filters(datasource, ds_caption))

            relationships.extend(self.parse_relationships(root))
            worksheet_data = self.parse_worksheets(root, sheet_filters)
            worksheets.extend(worksheet_data)

            # Collect dashboard and worksheet names
            dashboard_names.update(self.get_dashboard_map(root).values())
            worksheet_names.update([ws['Worksheet Name'] for ws in worksheet_data])

            self.save_to_excel(data_sources, worksheets, tables, joins, relationships, columns, source_filters, sheet_filters, dashboard_names, worksheet_names, base_name)

            self.progress.stop()
            messagebox.showinfo("Success", f"Metadata extracted and saved to {os.path.join(script_dir, f'{base_name}_metadata.xlsx')}")

        except Exception as e:
            logging.error(f"Error during metadata extraction: {e}")
            self.progress.stop()
            messagebox.showerror("Error", str(e))

    def parse_datasource_info(self, datasource):
        ds_caption = 'N/A'
        connection_info = {'type': 'N/A', 'dbname': 'N/A', 'schema': 'N/A', 'service': 'N/A', 'username': 'N/A', 'warehouse': 'N/A', 'server': 'N/A', 'port': 'N/A'}
        
        for named_connection in datasource.findall('.//named-connection'):
            ds_caption = named_connection.get('caption', 'N/A')
            connection = named_connection.find('.//connection')
            if connection is not None:
                connection_info = {
                    'type': connection.get('class', 'N/A'),
                    'dbname': connection.get('dbname', 'N/A'),
                    'schema': connection.get('schema', 'N/A'),
                    'service': connection.get('service', 'N/A'),
                    'username': connection.get('username', 'N/A'),
                    'warehouse': connection.get('warehouse', 'N/A'),
                    'server': connection.get('server', 'N/A'),
                    'port': connection.get('port', 'N/A')
                }
        return ds_caption, connection_info

    def parse_relations(self, datasource, ds_caption):
        tables, unique_tables = [], set()
        for relation in datasource.findall('.//relation'):
            table_name = relation.get('name')
            table_type = relation.get('type')
            table_key = (ds_caption, table_name)
            if table_key not in unique_tables:
                unique_tables.add(table_key)
                tables.append({
                    'Data Source Name': ds_caption,
                    'Table Name': table_name,
                    'Table Type': table_type
                })
        return tables, unique_tables

    def parse_column_info(self, column, ds_caption, tables):
        col_name = column.get('name')
        col_datatype = column.get('datatype')
        col_role = column.get('role')
        col_formula = column.find('.//calculation')
        formula = col_formula.get('formula') if col_formula is not None else ''
        col_key = (ds_caption, col_name, tables[0]['Table Name']) if tables else (ds_caption, col_name, 'N/A')
        col_data = {
            'Data Source Name': ds_caption,
            'From Table': tables[0]['Table Name'] if tables else 'N/A',
            'Field Name': col_name,
            'Field Type': col_datatype,
            'Measure/Attribute': col_role,
            'Formula': formula
        }
        return col_key, col_data

    def parse_relationships(self, root):
        relationships = set()
        for relation in root.findall('.//relation'):
            join_type = relation.get('join', 'N/A')
            relation_type = relation.get('type', 'N/A')

            for clause in relation.findall('.//clause[@type="join"]'):
                expression_elements = clause.findall('.//expression[@op="="]//expression')
                if len(expression_elements) == 2:
                    join_from = expression_elements[0].get('op', 'N/A')
                    join_to = expression_elements[1].get('op', 'N/A')
                    
                    # Combine the fields into a tuple and add to the set to remove duplicates
                    relationships.add((join_type, relation_type, join_from, join_to))

        # Convert the set back to a list of dictionaries for Excel output
        return [
            {
                'Join Type': join_type,
                'Relation Type': relation_type,
                'Join From': join_from,
                'Join To': join_to
            }
            for join_type, relation_type, join_from, join_to in relationships
        ]

    def parse_worksheets(self, root, sheet_filters):
        worksheets = []
        dashboard_map = self.get_dashboard_map(root)

        for worksheet in root.findall('.//worksheet'):
            ws_name = worksheet.get('name')
            
            # Extract the visual type
            mark = worksheet.find('.//mark')
            visual_type = mark.get('class') if mark is not None else 'N/A'
            
            # Find the dashboard associated with this worksheet
            dashboard_name = dashboard_map.get(ws_name, 'N/A')
            
            for col in worksheet.findall('.//column'):
                col_name = col.get('name')
                worksheets.append({
                    'Worksheet Name': ws_name,
                    'Used Column': col_name,
                    'Visual Type': visual_type,
                    'Dashboard': dashboard_name
                })

            sheet_filters.extend(self.parse_filters(worksheet, ws_name))
        return worksheets


    def get_dashboard_map(self, root):
        dashboard_map = {}
        # Find all dashboards
        for dashboard in root.findall('.//dashboard'):
            dashboard_name = dashboard.get('name')
            # Iterate over zones to find associated worksheets
            for zone in dashboard.findall('.//zone'):
                sheet_name = zone.get('name')
                if sheet_name:
                    dashboard_map[sheet_name] = dashboard_name
        return dashboard_map

    def parse_filters(self, elem, name):
        filters = []
        for filter_elem in elem.findall('.//filter'):
            filter_column = filter_elem.get('column', 'N/A')
            for groupfilter in filter_elem.findall('.//groupfilter[@function="member"]'):
                member_value = groupfilter.get('member', 'N/A')
                filters.append({
                    'Sheet Name': name,
                    'Field Name': filter_column,
                    'Filtered Item': member_value
                })
        return filters

    def save_to_excel(self, data_sources, worksheets, tables, joins, relationships, columns, source_filters, sheet_filters, dashboard_names, worksheet_names, base_name):
        output_file_path = os.path.join(script_dir, f'{base_name}_metadata.xlsx')

        if os.path.exists(output_file_path):
            os.remove(output_file_path)

        with pd.ExcelWriter(output_file_path, engine='openpyxl') as writer:
            pd.DataFrame(data_sources).to_excel(writer, sheet_name='Data Sources', index=False)
            pd.DataFrame(worksheets).to_excel(writer, sheet_name='Worksheets', index=False)
            pd.DataFrame(tables).to_excel(writer, sheet_name='Tables', index=False)
            pd.DataFrame(relationships).to_excel(writer, sheet_name='Relationships', index=False)
            pd.DataFrame(columns).to_excel(writer, sheet_name='Columns', index=False)
            pd.DataFrame(source_filters).to_excel(writer, sheet_name='Data source level filters', index=False)
            pd.DataFrame(sheet_filters).to_excel(writer, sheet_name='Sheet Level Filters', index=False)
            
            # Create summary sheet
            summary_data = {
                "Dashboard": list(dashboard_names),
                "Worksheet": list(worksheet_names)
            }
            df_summary = pd.DataFrame(dict([(k, pd.Series(v)) for k, v in summary_data.items()]))
            df_summary.to_excel(writer, sheet_name='Summary', index=False)

        self.format_excel(output_file_path)

    def format_excel(self, file_path):
        wb = load_workbook(file_path)

        for sheet in wb.sheetnames:
            ws = wb[sheet]
            for cell in ws["1:1"]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )

            for row in ws.iter_rows():
                for cell in row:
                    cell.border = thin_border

        ws_nav = wb.create_sheet(title="Navigation", index=0)
        ws_nav.append(["Sheet Name", "Description"])
        for sheet in wb.sheetnames:
            if sheet != "Navigation":
                cell = ws_nav.cell(row=ws_nav.max_row + 1, column=1, value=sheet)
                cell.hyperlink = f"#{sheet}!A1"
                ws_nav.cell(row=cell.row, column=2, value=f"Go to {sheet}")

        for cell in ws_nav["1:1"]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")

        for row in ws_nav.iter_rows():
            for cell in row:
                cell.border = thin_border

        wb.save(file_path)

def fetch_workbooks():
    tableau_auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
    server = TSC.Server(server_url, use_server_version=True)

    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")

            all_workbooks, pagination_item = server.workbooks.get()
            workbook_names = [workbook.name for workbook in all_workbooks]
            workbook_ids = {workbook.name: workbook.id for workbook in all_workbooks}
            workbook_extensions = {workbook.name: ('.twbx' if workbook.content_url.endswith('.twbx') else '.twb') for workbook in all_workbooks}
            return workbook_names, workbook_ids, workbook_extensions

    except TSC.ServerResponseError as e:
        logging.error(f"Server error: {e}")
        return [], {}, {}
    except Exception as e:
        logging.error(f"An error occurred: {e}")
        return [], {}, {}

def fetch_published_datasources():
    tableau_auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
    server = TSC.Server(server_url, use_server_version=True)

    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")

            all_datasources, pagination_item = server.datasources.get()
            datasource_names = [datasource.name for datasource in all_datasources]
            datasource_ids = {datasource.name: datasource.id for datasource in all_datasources}
            datasource_extensions = {datasource.name: ('.tdsx' if datasource.content_url.endswith('.tdsx') else '.tds') for datasource in all_datasources}
            return datasource_names, datasource_ids, datasource_extensions

    except TSC.ServerResponseError as e:
        logging.error(f"Server error: {e}")
        return [], {}, {}
    except Exception as e:
        logging.error(f"An error occurred: {e}")
        return [], {}, {}

def download_workbook(workbook_id, workbook_name, workbook_extension, extract_metadata_flag=False):
    tableau_auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
    server = TSC.Server(server_url, use_server_version=True)

    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")
            download_path = os.path.join(script_dir, f"{workbook_name}{workbook_extension}")
            file_path = server.workbooks.download(workbook_id, filepath=download_path)
            messagebox.showinfo("Success", f"Workbook downloaded successfully to: {file_path}")
            if extract_metadata_flag:
                app.extract_metadata(file_path, workbook_name)
    except TSC.ServerResponseError as e:
        logging.error(f"Server error: {e}")
        messagebox.showerror("Error", f"Server error: {e}")
    except Exception as e:
        logging.error(f"An error occurred: {e}")
        messagebox.showerror("Error", f"An error occurred: {e}")

def download_datasource(datasource_id, datasource_name, datasource_extension):
    tableau_auth = TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
    server = TSC.Server(server_url, use_server_version=True)

    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")
            download_path = os.path.join(script_dir, f"{datasource_name}{datasource_extension}")
            file_path = server.datasources.download(datasource_id, filepath=download_path)
            messagebox.showinfo("Success", f"Datasource downloaded successfully to: {file_path}")
    except TSC.ServerResponseError as e:
        logging.error(f"Server error: {e}")
        messagebox.showerror("Error", f"Server error: {e}")
    except Exception as e:
        logging.error(f"An error occurred: {e}")
        messagebox.showerror("Error", f"An error occurred: {e}")

def show_content():
    selected_option = app.option_var.get()
    if selected_option == "Workbooks":
        content_names, content_ids, content_extensions = fetch_workbooks()
    elif selected_option == "Published Data Sources":
        content_names, content_ids, content_extensions = fetch_published_datasources()
    else:
        content_names, content_ids, content_extensions = [], {}, {}

    if content_names:
        listbox.delete(0, tk.END)
        for name in content_names:
            listbox.insert(tk.END, name)
        global current_content_ids
        global current_content_extensions
        current_content_ids = content_ids
        current_content_extensions = content_extensions
    else:
        messagebox.showerror("Error", f"Failed to fetch {selected_option.lower()} or none found.")

root = tk.Tk()
root.title("Tableau Content")

frame = tk.Frame(root, bg="#f0f0f0")
frame.pack(padx=10, pady=10)

listbox = tk.Listbox(frame, width=50, height=20)
listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

scrollbar = tk.Scrollbar(frame)
scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

listbox.config(yscrollcommand=scrollbar.set)
scrollbar.config(command=listbox.yview)

button_frame = tk.Frame(root, bg="#f0f0f0")
button_frame.pack(pady=10)

app = TableauApp(root)

def on_right_click(event):
    selected_item = listbox.get(listbox.curselection())
    item_id = current_content_ids[selected_item]
    item_extension = current_content_extensions[selected_item]

    context_menu = Menu(root, tearoff=0)
    if item_extension in ['.twb', '.twbx']:
        context_menu.add_command(label="Download Workbook", command=lambda: download_workbook(item_id, selected_item, item_extension))
        context_menu.add_command(label="Metadata Extract", command=lambda: download_workbook(item_id, selected_item, item_extension, extract_metadata_flag=True))
    elif item_extension in ['.tds', '.tdsx']:
        context_menu.add_command(label="Download Datasource", command=lambda: download_datasource(item_id, selected_item, item_extension))
    
    context_menu.post(event.x_root, event.y_root)

listbox.bind("<Button-3>", on_right_click)

current_content_ids = {}
current_content_extensions = {}

root.mainloop()
