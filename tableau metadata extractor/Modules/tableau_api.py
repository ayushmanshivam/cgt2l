import tableauserverclient as TSC
import logging
import os
import sys
import time
import pandas as pd
from datetime import datetime
from typing import Dict, List, Any, Tuple
from Modules.utils import load_config
from Modules.tableau_metadata_extractor import TableauMetadataExtractor
from Modules.file_operations import FileOperations

config = load_config()
server_url = config.get('server_url')
pat_name = config.get('pat_name')
pat_secret = config.get('pat_secret')
site_id = config.get('site_id')
"""
Optional credentials set at runtime by the UI (e.g., tableau_app.py). If provided,
they will override values from config for the current process.
"""
username = globals().get('username', '')
password = globals().get('password', '')

# Determine application root directory (where EXE lives when frozen; else CWD)
def _app_root_dir() -> str:
    try:
        if getattr(sys, 'frozen', False) and hasattr(sys, 'executable'):
            return os.path.dirname(sys.executable)
    except Exception:
        pass
    return os.getcwd()

# Base output under "Extracted" beside the executable
base_download_dir = os.path.join(_app_root_dir(), "Extracted")
workbooks_dir = os.path.join(base_download_dir, "workbooks")
datasources_dir = os.path.join(base_download_dir, "data source")
combined_metadata_dir = os.path.join(base_download_dir, "combined")

# Create folders if they don't exist
for _d in (base_download_dir, workbooks_dir, datasources_dir, combined_metadata_dir):
    os.makedirs(_d, exist_ok=True)

def _build_auth():
    """Return a TSC auth object based on available credentials.

    Priority:
    1) Personal Access Token if both pat_name and pat_secret are set.
    2) Username/Password if provided.
    """
    global pat_name, pat_secret, site_id, username, password
    if pat_name and pat_secret:
        return TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)
    if username and password:
        return TSC.TableauAuth(username, password, site_id)
    # Fallback to config-based PAT if present (covers cases where UI didn't inject creds)
    return TSC.PersonalAccessTokenAuth(pat_name, pat_secret, site_id)


def fetch_workbooks():
    tableau_auth = _build_auth()
    server = TSC.Server(server_url, use_server_version=True)
    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")
            all_workbooks, _ = server.workbooks.get()
            workbook_names = [wb.name for wb in all_workbooks]
            workbook_ids = {wb.name: wb.id for wb in all_workbooks}
            workbook_extensions = {
                wb.name: ('.twbx' if wb.content_url.endswith('.twbx') else '.twb')
                for wb in all_workbooks
            }
            return workbook_names, workbook_ids, workbook_extensions
    except Exception as e:
        logging.error(f"Error fetching workbooks: {e}")
        return [], {}, {}

def fetch_published_datasources():
    tableau_auth = _build_auth()
    server = TSC.Server(server_url, use_server_version=True)
    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Successfully signed in to Tableau Server")
            all_datasources, _ = server.datasources.get()
            datasource_names = [ds.name for ds in all_datasources]
            datasource_ids = {ds.name: ds.id for ds in all_datasources}
            datasource_extensions = {
                ds.name: ('.tdsx' if ds.content_url.endswith('.tdsx') else '.tds')
                for ds in all_datasources
            }
            return datasource_names, datasource_ids, datasource_extensions
    except Exception as e:
        logging.error(f"Error fetching datasources: {e}")
        return [], {}, {}

def _wait_for_stable_file(path: str, timeout: float = 45.0, interval: float = 0.5) -> bool:
    """Wait until file exists and its size stops changing for one interval.
    Returns True if the file stabilizes within timeout, else False.
    """
    try:
        end = time.time() + timeout
        last_size = -1
        stable_ticks = 0
        while time.time() < end:
            if not os.path.exists(path):
                time.sleep(interval)
                continue
            try:
                size = os.path.getsize(path)
            except Exception:
                size = -1
            if size > 0 and size == last_size:
                stable_ticks += 1
                if stable_ticks >= 2:  # stable for ~1 interval
                    return True
            else:
                stable_ticks = 0
            last_size = size
            time.sleep(interval)
    except Exception:
        pass
    return os.path.exists(path)

def download_workbook(workbook_id, workbook_name, extension, extract_flag, index, total):
    tableau_auth = _build_auth()
    server = TSC.Server(server_url, use_server_version=True)
    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Downloading workbook from Tableau Server: %s (%s/%s)", workbook_name, index, total)
            os.makedirs(workbooks_dir, exist_ok=True)
            attempts = 3
            last_err = None
            desired_exts = (".twb", ".twbx")
            for attempt in range(1, attempts + 1):
                file_path = None
                try:
                    # Attempt download
                    file_path = server.workbooks.download(workbook_id, filepath=workbooks_dir)
                    # Validate path or recover by scanning folder
                    if not file_path or not os.path.exists(file_path):
                        logging.warning("Download path missing; scanning workbooks_dir (attempt %s)", attempt)
                        candidates = []
                        for f in os.listdir(workbooks_dir):
                            p = os.path.join(workbooks_dir, f)
                            if not os.path.isfile(p):
                                continue
                            if f.lower().startswith(workbook_name.lower()) and f.lower().endswith(desired_exts):
                                candidates.append(p)
                        if not candidates:
                            all_tbl = [os.path.join(workbooks_dir, f) for f in os.listdir(workbooks_dir)
                                       if f.lower().endswith(desired_exts)]
                            if all_tbl:
                                candidates = sorted(all_tbl, key=lambda p: os.path.getmtime(p), reverse=True)
                        if candidates:
                            file_path = candidates[0]
                    # Wait for file to stabilize to avoid partial reads
                    if file_path and _wait_for_stable_file(file_path, timeout=60, interval=0.5):
                        return file_path
                    else:
                        last_err = RuntimeError("Downloaded file did not stabilize or was not found")
                except Exception as e:
                    last_err = e
                    logging.warning("Workbook download attempt %s failed: %s", attempt, e)
                # Cleanup any partial files that match the intended name pattern
                try:
                    for f in os.listdir(workbooks_dir):
                        p = os.path.join(workbooks_dir, f)
                        if os.path.isfile(p) and f.lower().startswith(workbook_name.lower()) and f.lower().endswith(desired_exts):
                            # If not stable, remove to retry cleanly
                            if not _wait_for_stable_file(p, timeout=2, interval=0.2):
                                try:
                                    os.remove(p)
                                except Exception:
                                    pass
                except Exception:
                    pass
                # Backoff before retry
                time.sleep(1.5 * attempt)
            # After retries, give up
            logging.error("Failed to download workbook %s after %s attempts: %s", workbook_name, attempts, last_err)
            return None

    except Exception as e:
        logging.error(f"Failed to download workbook {workbook_name}: {e}")
        return None

def download_datasource(datasource_id, datasource_name, extension, extract_flag, index, total):
    tableau_auth = _build_auth()
    server = TSC.Server(server_url, use_server_version=True)
    try:
        with server.auth.sign_in(tableau_auth):
            logging.info("Downloading datasource from Tableau Server: %s (%s/%s)", datasource_name, index, total)
            os.makedirs(datasources_dir, exist_ok=True)
            attempts = 3
            last_err = None
            desired_exts = (".tds", ".tdsx")
            for attempt in range(1, attempts + 1):
                file_path = None
                try:
                    file_path = server.datasources.download(datasource_id, filepath=datasources_dir)
                    if not file_path or not os.path.exists(file_path):
                        logging.warning("Download path missing; scanning datasources_dir (attempt %s)", attempt)
                        candidates = []
                        for f in os.listdir(datasources_dir):
                            p = os.path.join(datasources_dir, f)
                            if not os.path.isfile(p):
                                continue
                            if f.lower().startswith(datasource_name.lower()) and f.lower().endswith(desired_exts):
                                candidates.append(p)
                        if not candidates:
                            all_tbl = [os.path.join(datasources_dir, f) for f in os.listdir(datasources_dir)
                                       if f.lower().endswith(desired_exts)]
                            if all_tbl:
                                candidates = sorted(all_tbl, key=lambda p: os.path.getmtime(p), reverse=True)
                        if candidates:
                            file_path = candidates[0]
                    if file_path and _wait_for_stable_file(file_path, timeout=60, interval=0.5):
                        return file_path
                    else:
                        last_err = RuntimeError("Downloaded file did not stabilize or was not found")
                except Exception as e:
                    last_err = e
                    logging.warning("Datasource download attempt %s failed: %s", attempt, e)
                # Cleanup any partial files
                try:
                    for f in os.listdir(datasources_dir):
                        p = os.path.join(datasources_dir, f)
                        if os.path.isfile(p) and f.lower().startswith(datasource_name.lower()) and f.lower().endswith(desired_exts):
                            if not _wait_for_stable_file(p, timeout=2, interval=0.2):
                                try:
                                    os.remove(p)
                                except Exception:
                                    pass
                except Exception:
                    pass
                time.sleep(1.5 * attempt)
            logging.error("Failed to download datasource %s after %s attempts: %s", datasource_name, attempts, last_err)
            return None

    except Exception as e:
        logging.error(f"Failed to download datasource {datasource_name}: {e}")
        return None

def fetch_and_export_metadata(output_dir: str = None) -> Tuple[bool, str]:
    """
    Fetches all workbooks and published datasources from Tableau Server,
    extracts their metadata, and exports to a consolidated Excel file.
    
    Args:
        output_dir: Directory to save the output Excel file. If None, uses the default output directory.
        
    Returns:
        Tuple of (success: bool, message: str)
    """
    try:
        # Initialize Tableau Server connection
        tableau_auth = _build_auth()
        server = TSC.Server(server_url, use_server_version=True)
        
        # Create output directory if it doesn't exist
        output_dir = output_dir or combined_metadata_dir
        os.makedirs(output_dir, exist_ok=True)
        
        # Use stable output filename (overwrite on each run)
        output_file = os.path.join(output_dir, "tableau_metadata_export.xlsx")
        
        # Initialize metadata extractor
        metadata_extractor = TableauMetadataExtractor(output_dir=output_dir)
        
        with server.auth.sign_in(tableau_auth):
            # Process workbooks
            workbooks, _ = server.workbooks.get()
            workbook_metadata = []
            
            for wb in workbooks:
                try:
                    # Download workbook into the workbooks_dir and use the returned path
                    os.makedirs(workbooks_dir, exist_ok=True)
                    try:
                        wb_path = server.workbooks.download(wb.id, filepath=workbooks_dir)
                    except Exception:
                        wb_path = None
                    # If TSC didn't return a path (older versions), try to locate most recent matching file
                    if not wb_path or not os.path.exists(wb_path):
                        candidates = [
                            os.path.join(workbooks_dir, f)
                            for f in os.listdir(workbooks_dir)
                            if os.path.isfile(os.path.join(workbooks_dir, f)) and f.lower().startswith(wb.name.lower()) and f.lower().endswith((".twb", ".twbx"))
                        ]
                        if candidates:
                            candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
                            wb_path = candidates[0]
                    # Ensure file is present and stable
                    if not wb_path or not _wait_for_stable_file(wb_path, timeout=60, interval=0.5):
                        logging.error(f"Workbook download did not produce a stable file for {wb.name}")
                        continue
                    
                    # Extract metadata
                    result = metadata_extractor.process_file(wb_path)
                    if result:
                        workbook_metadata.append({
                            'Name': wb.name,
                            'Type': 'Workbook',
                            'ID': wb.id,
                            'Content URL': wb.content_url,
                            'Created At': wb.created_at.isoformat() if wb.created_at else '',
                            'Updated At': wb.updated_at.isoformat() if wb.updated_at else '',
                            'Project': wb.project_name,
                            'Owner': wb.owner_id,
                            'Metadata File': result
                        })
                    
                    # Clean up downloaded file
                    try:
                        if wb_path and os.path.exists(wb_path):
                            os.remove(wb_path)
                    except Exception:
                        pass
                        
                except Exception as e:
                    logging.error(f"Error processing workbook {wb.name}: {str(e)}")
            
            # Process published datasources
            datasources, _ = server.datasources.get()
            datasource_metadata = []
            
            for ds in datasources:
                try:
                    # Download datasource into the datasources_dir and use the returned path
                    os.makedirs(datasources_dir, exist_ok=True)
                    try:
                        ds_path = server.datasources.download(ds.id, filepath=datasources_dir)
                    except Exception:
                        ds_path = None
                    if not ds_path or not os.path.exists(ds_path):
                        candidates = [
                            os.path.join(datasources_dir, f)
                            for f in os.listdir(datasources_dir)
                            if os.path.isfile(os.path.join(datasources_dir, f)) and f.lower().startswith(ds.name.lower()) and f.lower().endswith((".tds", ".tdsx"))
                        ]
                        if candidates:
                            candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
                            ds_path = candidates[0]
                    if not ds_path or not _wait_for_stable_file(ds_path, timeout=60, interval=0.5):
                        logging.error(f"Datasource download did not produce a stable file for {ds.name}")
                        continue
                    
                    # Extract metadata
                    result = metadata_extractor.process_file(ds_path)
                    if result:
                        datasource_metadata.append({
                            'Name': ds.name,
                            'Type': 'Published Datasource',
                            'ID': ds.id,
                            'Content URL': ds.content_url,
                            'Created At': ds.created_at.isoformat() if ds.created_at else '',
                            'Updated At': ds.updated_at.isoformat() if ds.updated_at else '',
                            'Project': ds.project_name,
                            'Owner': ds.owner_id,
                            'Metadata File': result
                        })
                    
                    # Clean up downloaded file
                    try:
                        if ds_path and os.path.exists(ds_path):
                            os.remove(ds_path)
                    except Exception:
                        pass
                        
                except Exception as e:
                    logging.error(f"Error processing datasource {ds.name}: {str(e)}")
            
            # Combine all metadata
            all_metadata = workbook_metadata + datasource_metadata
            
            if not all_metadata:
                return False, "No metadata was extracted from the server."
            
            # Convert to DataFrame and save to Excel
            df = pd.DataFrame(all_metadata)
            df.to_excel(output_file, index=False, engine='openpyxl')
            
            return True, f"Successfully exported metadata for {len(all_metadata)} items to {output_file}"
    
    except Exception as e:
        error_msg = f"Error fetching and exporting metadata: {str(e)}"
        logging.error(error_msg)
        return False, error_msg