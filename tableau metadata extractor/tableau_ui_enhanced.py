
import streamlit as st
import os


def show_status(message: str, level: str = "info", is_toast: bool = False):
    """
    Display a status message either as a toast notification or in the status area.

    Args:
        message: The message to display
        level: One of 'info', 'success', 'warning', 'error'
        is_toast: If True, show as a toast notification (temporary).
                 If False, update the main status area.
    """
    if is_toast:
        # Show as a toast notification
        st.toast(message, icon={"info": "ℹ️", "success": "✅", "warning": "⚠️", "error": "❌"}.get(level, "ℹ️"))
    else:
        # Update the main status area
        if 'status_area' not in st.session_state:
            st.session_state.status_area = st.empty()

        # Clear previous status
        st.session_state.status_area.empty()

        # Show new status with appropriate formatting
        if level == "info":
            st.session_state.status_area.info(f"ℹ️ {message}")
        elif level == "success":
            st.session_state.status_area.success(f"✅ {message}")
        elif level == "warning":
            st.session_state.status_area.warning(f"⚠️ {message}")
        elif level == "error":
            st.session_state.status_area.error(f"❌ {message}")


def clear_status():
    """Clear the main status area."""
    if 'status_area' in st.session_state:
        st.session_state.status_area.empty()


import os
import sys
from typing import Dict, List, Any, Optional, Tuple, Union

# EARLY AUTH GATE: prevent any UI from rendering if not authenticated
if not st.session_state.get("auth", {}).get("is_authenticated"):
    st.warning("Please sign in to Tableau Server to use the enhanced UI.")
    st.stop()

# Lazy pandas loader to avoid heavy import during initial UI load
_pd_module = None
def _pd():
    global _pd_module
    if _pd_module is None:
        import importlib
        _pd_module = importlib.import_module('pandas')
    return _pd_module

# Add the parent directory to the Python path
parent_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if parent_dir not in sys.path:
    sys.path.insert(0, parent_dir)

# Import UI components and pipeline modules
try:
    from Modules.ui_components_vintage import (
        apply_custom_css, create_navigation_sidebar, create_extraction_options,
        create_search_interface, display_metadata_table, create_action_buttons,
        display_progress, show_success_message, show_error_message
    )

    # Import Tableau API functions
    from Modules.tableau_api import (
        fetch_workbooks,
        fetch_published_datasources,
        download_workbook,
        download_datasource,
        base_download_dir,
        workbooks_dir,
        datasources_dir,
        combined_metadata_dir,
    )

    # Import modular pipeline
    from Modules.tableau_metadata_extractor import TableauMetadataExtractor
    from Modules.workbook_metadata_extraction import process_workbook_file
    from Modules.published_datasource_extraction import process_datasource_file
    # Import active combine functions
    from Modules.combine_metadata import (
        combine_enhanced_metadata,
        combine_published_datasources,
        combine_all_metadata,
    )

except ImportError as e:
    print(f"Error importing modules: {e}")
    print("Current working directory:", os.getcwd())
    print("sys.path:", sys.path)
    print("Trying to import directly from files...")
    
    # Try importing directly from files as a fallback
    try:
        import importlib.util
        
        def import_from_file(module_name, file_path):
            spec = importlib.util.spec_from_file_location(module_name, file_path)
            if spec is None or spec.loader is None:
                raise ImportError(f"Could not load spec for {module_name} from {file_path}")
            module = importlib.util.module_from_spec(spec)
            sys.modules[module_name] = module
            spec.loader.exec_module(module)
            return module
            
        # Import modules directly
        workbook_metadata = import_from_file(
            'workbook_metadata_extraction', 
            os.path.join(parent_dir, 'Modules', 'workbook_metadata_extraction.py')
        )
        datasource_metadata = import_from_file(
            'published_datasource_extraction', 
            os.path.join(parent_dir, 'Modules', 'published_datasource_extraction.py')
        )
        # Import core extractor modules directly
        extractor_mod = import_from_file(
            'tableau_metadata_extractor',
            os.path.join(parent_dir, 'Modules', 'tableau_metadata_extractor.py')
        )
        
        # Get the required functions and classes from loaded modules
        process_workbook_file = workbook_metadata.process_workbook_file
        process_datasource_file = datasource_metadata.process_datasource_file
        TableauMetadataExtractor = extractor_mod.TableauMetadataExtractor
        
    except Exception as e2:
        print(f"Failed to import modules directly: {e2}")
        raise ImportError(f"Could not import required modules: {e}")

# Directory setup: use paths imported from Modules.tableau_api
# Ensure directories exist (in case this script runs before tableau_api created them)
for directory in [base_download_dir, workbooks_dir, datasources_dir, combined_metadata_dir]:
    os.makedirs(directory, exist_ok=True)

# Apply custom styling
apply_custom_css()
st.markdown("""
    <style>
        /* Removed sticky header to avoid overlap/glitching on some resolutions */
    </style>
    """, unsafe_allow_html=True)



# Initialize session state
st.session_state["_run_counter"] = st.session_state.get("_run_counter", 0) + 1
st.session_state["enh_sidebar_rendered"] = False  # reset per rerun
def initialize_session_state():
    """Initialize all session state variables"""
    defaults = {
        "metadata_content": _pd().DataFrame(columns=["Metadata"]),
        "download_progress": 0,
        "selected_option": "Workbooks",
        "selected_items": [],
        "selected_items_frozen": [],
        "selection_confirmed": False,
        "active_button": None,
        "content_ids": {},
        "content_extensions": {},
        "processing_cancelled": False,
        "current_operation": None
    }

    for key, default_value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = default_value


initialize_session_state()

# Authentication gate
if not st.session_state.get("auth", {}).get("is_authenticated"):
    st.warning("Please sign in to Tableau Server to use the enhanced UI.")
    st.stop()

# Header

st.markdown("<h3 style='text-align: center;'>📊 Tableau Metadata Extractor Pro</h3>", unsafe_allow_html=True)

# Sidebar navigation (receive logout button as well)
workbooks_selected, datasources_selected, combined_selected, uploaded_files, logout_selected = create_navigation_sidebar()

# Track nav click this run and set active view
nav_clicked = False
if workbooks_selected:
    st.session_state.active_button = "Workbooks"
    nav_clicked = True
elif datasources_selected:
    st.session_state.active_button = "Published"
    nav_clicked = True
elif combined_selected:
    st.session_state.active_button = "Combined"
    nav_clicked = True

# Handle logout: clear auth/credentials and return to login UI
if logout_selected:
    try:
        # Clear auth credentials used by tableau_api
        st.session_state['auth'] = {"is_authenticated": False}
        for k in list(st.session_state.keys()):
            if k.startswith(('metadata_', 'selected_', 'download_', 'active_', 'content_', 'show_', 'current_')):
                del st.session_state[k]
        # Rerun the main app script (tableau_app.py is the main runner)
        st.rerun()
    except Exception as e:
        st.error(f"Logout failed: {e}")

# Handle navigation button clicks
if workbooks_selected:
    st.session_state.active_button = "Workbooks"

if datasources_selected:
    st.session_state.active_button = "Published"

if combined_selected:
    st.session_state.active_button = "Combined"

# Handle uploaded files (multiple) — do not auto-process; persist in session and process below
if uploaded_files:
    st.session_state.local_uploaded_files = uploaded_files
    show_success_message(f"{len(uploaded_files)} file(s) selected. Use the controls below to process.")

# Main content area
col1, col2 = st.columns([2, 1])

# Local Files processing UI inside main content area
with col1:
    if st.session_state.get("active_button") == "Local Files":
        st.subheader("Local Files")
        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            local_extract_flag = st.checkbox("Extract Metadata", value=True, key="local_extract_flag")
        with c2:
            local_combine_flag = st.checkbox("Combine Results", value=False, key="local_combine_flag")
        with c3:
            local_retain_flag = st.checkbox("Retain Files", value=True, key="local_retain_flag")

        process_btn = st.button("Process Local Files", key="btn_process_local")
        processed_summary = []
        report_paths = []
        if process_btn:
            files_to_process = st.session_state.get("local_uploaded_files") or []
            if not files_to_process:
                show_error_message("No files selected. Please upload files above.")
            for idx, up in enumerate(files_to_process, start=1):
                with st.spinner(f"Processing {idx}/{len(files_to_process)}: {up.name}..."):
                    ext = os.path.splitext(up.name)[1].lower()
                    if ext in [".twb", ".twbx"]:
                        target_dir = workbooks_dir
                        item_type = "Workbook"
                    elif ext in [".tds", ".tdsx"]:
                        target_dir = datasources_dir
                        item_type = "Data Source"
                    else:
                        show_error_message(f"Unsupported file format for {up.name}")
                        continue

                    os.makedirs(target_dir, exist_ok=True)
                    file_path = os.path.join(target_dir, up.name)
                    try:
                        with open(file_path, "wb") as f:
                            f.write(up.getbuffer())
                    except Exception as e:
                        show_error_message(f"Failed to save {up.name}", str(e))
                        continue

                    output_path = None
                    if local_extract_flag:
                        try:
                            extractor = TableauMetadataExtractor(output_dir=target_dir)
                            output_path = extractor.process_file(file_path)
                            if output_path and os.path.exists(output_path):
                                show_success_message(f"Extracted: {os.path.basename(output_path)}")
                                try:
                                    st.caption(f"Saved to: {os.path.abspath(output_path)}")
                                except Exception:
                                    pass
                                report_paths.append(output_path)
                            else:
                                show_error_message(f"Failed to extract metadata from {up.name}")
                        except Exception as e:
                            show_error_message(f"Error processing {up.name}", str(e))

                    if not local_retain_flag:
                        try:
                            os.remove(file_path)
                        except Exception:
                            pass

                    processed_summary.append({
                        "File": up.name,
                        "Type": item_type,
                        "Saved To": file_path,
                        "Report": output_path or "-",
                    })

        if processed_summary:
            st.info("Processed Local Files")
            try:
                st.dataframe(_pd().DataFrame(processed_summary), use_container_width=True, hide_index=True)
            except Exception:
                st.write(processed_summary)

        # Perform combination for Local Files if requested
        if process_btn and local_combine_flag:
            try:
                # Determine which kinds were processed in this run
                kinds = {row.get("Type") for row in processed_summary}
                # Resolve combined output directory
                try:
                    combined_dir = combined_metadata_dir  # pre-defined in app
                except NameError:
                    combined_dir = os.path.join(os.path.dirname(workbooks_dir), "combined_metadata")
                os.makedirs(combined_dir, exist_ok=True)

                combined_file_path = None
                from Modules.combine_metadata import combine_enhanced_metadata, combine_all_metadata

                if kinds == {"Workbook"}:
                    outname = os.path.join(combined_dir, "combined_workbooks.xlsx")
                    combined_file_path = combine_enhanced_metadata(workbooks_dir, outname, status_container=None)
                elif kinds == {"Data Source"}:
                    outname = os.path.join(combined_dir, "combined_datasources.xlsx")
                    combined_file_path = combine_enhanced_metadata(datasources_dir, outname, status_container=None)
                else:
                    # Mixed or unknown -> combine both
                    outname = os.path.join(combined_dir, "combined_all.xlsx")
                    combined_file_path = combine_all_metadata(
                        workbooks_dir=workbooks_dir,
                        datasources_dir=datasources_dir,
                        output_path=outname,
                        status_container=None,
                    )

                if combined_file_path and os.path.exists(combined_file_path):
                    show_success_message(f"Combined metadata generated: {os.path.basename(combined_file_path)}")
                    try:
                        with open(combined_file_path, "rb") as cf:
                            st.download_button(
                                label=f"Download Combined: {os.path.basename(combined_file_path)}",
                                data=cf,
                                file_name=os.path.basename(combined_file_path),
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="local_combined_download"
                            )
                    except Exception as e:
                        st.warning(f"Could not provide combined download: {e}")
                else:
                    show_error_message("Combine requested, but no combined file was created.")
            except Exception as e:
                show_error_message("Error during combine for Local Files", str(e))

with col1:
    # Processing options
    select_all, extract_flag, combine_flag, retain_files = create_extraction_options()

    # Search interface
    search_query, search_type = create_search_interface()

with col2:
    # Status and progress
    if st.session_state.download_progress > 0:
        display_progress(st.session_state.download_progress, st.session_state.get('current_operation', 'Processing...'))


# Fetch and display data based on navigation selection
def fetch_and_display_data():
    """Fetch and display data based on current selection"""

    # Helper to make display names unique within a list by appending incremental counters
    def _make_unique(labels: List[str]) -> List[str]:
        counts: Dict[str, int] = {}
        unique: List[str] = []
        for lbl in labels:
            c = counts.get(lbl, 0)
            if c == 0:
                unique.append(lbl)
            else:
                unique.append(f"{lbl} [{c+1}]")
            counts[lbl] = c + 1
        return unique

    if st.session_state.active_button == "Workbooks":
        with st.spinner("Fetching workbooks..."):
            # Store previous selections before refreshing
            prev_selected = st.session_state.get('selected_items', [])
            
            names, ids, exts = fetch_workbooks()
            if not names:
                st.warning("No workbooks found.")
                return
                
            st.session_state.selected_option = "Workbooks"
            # Reset confirmation whenever view switches
            st.session_state.selection_confirmed = False
            st.session_state.selected_items_frozen = []
            # Disambiguate duplicate names within the same set
            display_names = _make_unique(names)
            
            # Create enhanced metadata DataFrame with object type
            metadata_df = _pd().DataFrame({
                "Metadata": display_names,
                "Object_Type": ["Workbook"] * len(names),
                "Source": ["Tableau Server"] * len(names)
            })
            st.session_state.metadata_content = metadata_df
            
            # Build mappings keyed by display name (use base_name to look up dicts)
            id_map = {}
            ext_map = {}
            type_map = {}
            for disp, base_name in zip(display_names, names):
                id_map[disp] = ids.get(base_name)
                ext_map[disp] = exts.get(base_name)
                type_map[disp] = "Workbook"
                
            st.session_state.content_ids = id_map
            st.session_state.content_extensions = ext_map
            st.session_state.content_types = type_map
            
            # Create a unique key for this view's widget
            widget_key = f"multiselect_{st.session_state.selected_option}"
            
            # Initialize the widget state if it doesn't exist
            if widget_key not in st.session_state:
                st.session_state[widget_key] = []
                
            # If select_all is True, select all options
            if select_all:
                st.session_state[widget_key] = display_names.copy()

    elif st.session_state.active_button == "Published":
        with st.spinner("Fetching published data sources..."):
            # Store previous selections before refreshing
            prev_selected = st.session_state.get('selected_items', [])
            
            names, ids, exts = fetch_published_datasources()
            if not names:
                st.warning("No published data sources found.")
                return
                
            st.session_state.selected_option = "Published Data Sources"
            # Reset confirmation whenever view switches
            st.session_state.selection_confirmed = False
            st.session_state.selected_items_frozen = []
            # Disambiguate duplicate names within the same set
            display_names = _make_unique(names)
            
            # Create enhanced metadata DataFrame with object type
            metadata_df = _pd().DataFrame({
                "Metadata": display_names,
                "Object_Type": ["Data Source"] * len(names),
                "Source": ["Tableau Server"] * len(names)
            })
            st.session_state.metadata_content = metadata_df
            
            # Build mappings keyed by display name (use base_name to look up dicts)
            id_map = {}
            ext_map = {}
            type_map = {}
            for disp, base_name in zip(display_names, names):
                id_map[disp] = ids.get(base_name)
                ext_map[disp] = exts.get(base_name)
                type_map[disp] = "Data Source"
                
            st.session_state.content_ids = id_map
            st.session_state.content_extensions = ext_map
            st.session_state.content_types = type_map
            
            # Create a unique key for this view's widget
            widget_key = f"multiselect_{st.session_state.selected_option}"
            
            # Initialize the widget state if it doesn't exist
            if widget_key not in st.session_state:
                st.session_state[widget_key] = []
                
            # If select_all is True, select all options
            if select_all:
                st.session_state[widget_key] = display_names.copy()
            st.session_state.content_extensions = ext_map
            st.session_state.content_types = type_map
            # Reset selection state to avoid stale defaults from previous views
            st.session_state['selected_items'] = []
            st.session_state.pop('selected_items_ms', None)

    elif st.session_state.active_button == "Combined":
        with st.spinner("Fetching workbooks and data sources..."):
            # Store previous selections before refreshing
            prev_selected = st.session_state.get('selected_items', [])
            
            wb_names, wb_ids, wb_exts = fetch_workbooks()
            ds_names, ds_ids, ds_exts = fetch_published_datasources()

            # Disambiguate duplicates within each list first
            wb_unique = _make_unique(wb_names)
            ds_unique = _make_unique(ds_names)

            # Then disambiguate between sets by adding type suffix for overlapping display labels
            wb_set = set(wb_unique)
            ds_set = set(ds_unique)
            duplicates = wb_set.intersection(ds_set)
            wb_display = [f"{n} [Workbook]" if n in duplicates else n for n in wb_unique]
            ds_display = [f"{n} [Data Source]" if n in duplicates else n for n in ds_unique]

            combined_names = wb_display + ds_display
            if not combined_names:
                st.warning("No workbooks or data sources found.")
                return
                
            st.session_state.selected_option = "Combined"
            # Reset confirmation whenever view switches
            st.session_state.selection_confirmed = False
            st.session_state.selected_items_frozen = []
            
            # Create enhanced metadata DataFrame with object types
            wb_df = _pd().DataFrame({
                "Metadata": wb_display,
                "Object_Type": ["Workbook"] * len(wb_names),
                "Source": ["Tableau Server"] * len(wb_names)
            })

            ds_df = _pd().DataFrame({
                "Metadata": ds_display,
                "Object_Type": ["Data Source"] * len(ds_names),
                "Source": ["Tableau Server"] * len(ds_names)
            })

            combined_df = _pd().concat([wb_df, ds_df], ignore_index=True)
            st.session_state.metadata_content = combined_df
            
            # Build mappings keyed by display name
            ids_map = {}
            exts_map = {}
            types_map = {}
            for base_name, disp in zip(wb_names, wb_display):
                ids_map[disp] = wb_ids.get(base_name)
                exts_map[disp] = wb_exts.get(base_name)
                types_map[disp] = "Workbook"
            for base_name, disp in zip(ds_names, ds_display):
                ids_map[disp] = ds_ids.get(base_name)
                exts_map[disp] = ds_exts.get(base_name)
                types_map[disp] = "Data Source"
                
            st.session_state.content_ids = ids_map
            st.session_state.content_extensions = exts_map
            st.session_state.content_types = types_map
            
            # Preserve selections that still exist in the new data
            if prev_selected:
                all_display_names = wb_display + ds_display
                valid_selections = [item for item in prev_selected if item in all_display_names]
                if valid_selections:
                    st.session_state['selected_items'] = valid_selections
                    st.session_state['selected_items_ms'] = valid_selections
                else:
                    st.session_state['selected_items'] = []
                    st.session_state.pop('selected_items_ms', None)
            else:
                # No previous selection to preserve; start with none selected
                st.session_state['selected_items'] = []
                st.session_state.pop('selected_items_ms', None)


# Fetch data only when a nav button was clicked this run, or nothing is loaded yet
if nav_clicked or st.session_state.get('metadata_content') is None or st.session_state.get('metadata_content', _pd().DataFrame()).empty:
    if st.session_state.get('active_button'):
        # Reset selection confirmation and payload on view switch
        st.session_state.selection_confirmed = False
        st.session_state.selected_items_frozen = []
        st.session_state.selected_payload = []
        st.session_state.pop('selection_done', None)
        st.session_state.pop('selection_done_view', None)
        fetch_and_display_data()

# Display metadata table and get selections
selected_items = display_metadata_table(
    st.session_state.metadata_content,
    search_query,
    search_type,
    select_all=select_all  # Pass the select_all toggle state
)
st.session_state.selected_items = selected_items

# Handle Done below the dropdown (set by the display_metadata_table component)
current_view_key = st.session_state.get('selected_option', 'workbooks').replace(' ', '_').lower()
if st.session_state.get('selection_done') and st.session_state.get('selection_done_view') == current_view_key:
    st.session_state.selected_items_frozen = list(st.session_state.selected_items)
    # Build a frozen processing payload so we don't refetch per item later
    payload = []
    missing = []
    for disp in st.session_state.selected_items_frozen:
        item_id = (st.session_state.get('content_ids') or {}).get(disp)
        item_type = (st.session_state.get('content_types') or {}).get(disp)
        item_ext = (st.session_state.get('content_extensions') or {}).get(disp)
        if not item_id or not item_type:
            missing.append(disp)
            continue
        payload.append({
            'display': disp,
            'id': item_id,
            'type': item_type,
            'ext': item_ext,
        })
    st.session_state.selected_payload = payload
    st.session_state.selection_confirmed = True
    # Clear the flag to avoid re-trigger on next rerun
    st.session_state['selection_done'] = False
    if not payload:
        st.warning("No items selected. Please select items before clicking Done.")
    else:
        if missing:
            st.warning(f"Some items were skipped due to missing server id/type: {', '.join(missing)}")
        # Do not render success here to avoid duplicate banners; the persistent banner below will show it

# Persistent confirmation banner: keep showing after Download is clicked
if st.session_state.get('selection_confirmed') and st.session_state.get('selected_payload'):
    try:
        st.success(
            f"Selection confirmed ({len(st.session_state.get('selected_payload', []))} items). You may proceed to Process.")
    except Exception:
        pass

# Action buttons
download_btn, cancel_btn = create_action_buttons()

# Handle cancel button
if cancel_btn:
    st.session_state.processing_cancelled = True
    st.session_state.download_progress = 0
    st.session_state.current_operation = None
    st.info("🛑 Operation cancelled.")

# Warn if Process clicked without confirmation
if download_btn and not st.session_state.selection_confirmed:
    st.warning("Please click Done to confirm your selection before processing.")
elif download_btn and st.session_state.selection_confirmed and not st.session_state.selected_items_frozen:
    st.warning("No items were confirmed. Please select items and click Done.")

# Handle download and extraction / or combine-only path
if download_btn and st.session_state.selection_confirmed and st.session_state.get('selected_payload'):
    # Do not proceed if neither Extract nor Combine is enabled
    if not extract_flag and not combine_flag:
        st.warning("Please enable 'Extract Metadata' and/or 'Combine Results' before processing.")
        st.stop()
    st.session_state.processing_cancelled = False
    combined_file = None
    processed_items = 0
    selected_payload = list(st.session_state.selected_payload)
    total_items = len(selected_payload)
    
    # Fast path: Combine requested WITHOUT extraction — do not force server sign-in or downloads
    if combine_flag and not extract_flag:
        with st.container():
            status_container = st.empty()
            status_container.info("Combine requested without extraction. Using existing metadata files on disk.")
            try:
                os.makedirs(combined_metadata_dir, exist_ok=True)
                if st.session_state.selected_option == "Workbooks":
                    output_path = os.path.abspath(os.path.join(combined_metadata_dir, "combined_metadata_workbook.xlsx"))
                    combined_file = combine_enhanced_metadata(
                        directory=workbooks_dir,
                        outname=output_path,
                        status_container=status_container
                    )
                elif st.session_state.selected_option == "Published Data Sources":
                    output_path = os.path.abspath(os.path.join(combined_metadata_dir, "combined_metadata_datasource.xlsx"))
                    combined_file = combine_enhanced_metadata(
                        directory=datasources_dir,
                        outname=output_path,
                        status_container=status_container
                    )
                else:
                    output_path = os.path.abspath(os.path.join(combined_metadata_dir, "combined_metadata_combined.xlsx"))
                    combined_file = combine_all_metadata(
                        workbooks_dir=workbooks_dir,
                        datasources_dir=datasources_dir,
                        output_path=output_path,
                        status_container=status_container,
                    )
                if combined_file and os.path.exists(combined_file):
                    status_container.success(f"Combined file ready: {os.path.basename(combined_file)}")
                    try:
                        with open(combined_file, "rb") as cf:
                            st.download_button(
                                label=f"Download Combined: {os.path.basename(combined_file)}",
                                data=cf,
                                file_name=os.path.basename(combined_file),
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_combined_only"
                            )
                    except Exception as e:
                        status_container.warning(f"Could not provide combined download button: {e}")
                else:
                    status_container.error("No metadata files found to combine. Please run extraction first or verify the Extracted/ folders.")
            except Exception as e:
                status_container.error(f"Error combining metadata files: {str(e)}")
        # Skip the server sign-in/download path entirely
        # After finishing combine-only flow, clear the confirmation so the banner goes away
        try:
            st.session_state.selection_confirmed = False
        except Exception:
            pass
        
    else:
        # Initialize Tableau Server connection (only when download is required)
        from Modules.tableau_api import _build_auth, server_url
        from tableauserverclient import Server
        from tableauserverclient.server.endpoint.exceptions import ServerResponseError

        # Initialize server connection with better error handling
        try:
            tableau_auth = _build_auth()
            if not tableau_auth:
                st.error("Failed to initialize authentication. Please check your credentials.")
                st.stop()

            server = Server(server_url, use_server_version=True)

            # Test connection immediately
            with server.auth.sign_in(tableau_auth):
                server.server_info.get()  # Test connection

        except ServerResponseError as e:
            if '401002' in str(e):
                st.error("Authentication failed (401002). Please sign in with a valid Personal Access Token from the login page and try again.")
            else:
                st.error(f"Tableau Server error: {str(e)}")
            st.stop()
        except Exception as e:
            st.error(f"Failed to connect to Tableau Server: {str(e)}")
            st.stop()

        # Do not allow download-only behavior when both toggles are OFF
        if not extract_flag and not combine_flag:
            st.warning("No action selected. Please enable 'Extract Metadata' and/or 'Combine Results'.")
            st.stop()
                    
    

    with st.container():
        # Removed noisy subheader to avoid layout overlap

        # Create container for progress bar (always visible)
        st.subheader("Progress")
        progress_container = st.empty()
        progress_bar = progress_container.progress(0)
        # Create a status container below the progress bar
        status_container = st.empty()

        total_items = len(selected_payload)
        processed_items = 0
        all_data = []  # Initialize the list to collect metadata for combined mode

        for i, item_info in enumerate(selected_payload, 1):
            if st.session_state.processing_cancelled:
                break

            display_name = item_info['display']
            status_container.info(f"Processing {i}/{total_items}: {display_name}")
            progress_bar.progress(int((i / total_items) * 100))

            try:
                # Use explicit type mapping instead of guessing by extension
                item_type = item_info['type']
                id_ = item_info['id']
                if not id_ or not item_type:
                    status_container.error(f"Missing id/type for '{display_name}'. Skipping.")
                    continue

                # Step 1: Download the file
                file_path = None
                status_container.info(f"Starting download for: {display_name} ({item_type or 'Unknown Type'})")
                if item_type == "Workbook":
                    file_path = download_workbook(id_, display_name, ".twb", extract_flag, i, total_items)
                elif item_type == "Data Source":
                    file_path = download_datasource(id_, display_name, ".tds", extract_flag, i, total_items)
                else:
                    # Fallback to extension if type missing
                    ext = item_info.get('ext') or ".twb"
                    if ext in [".twb", ".twbx"]:
                        file_path = download_workbook(id_, display_name, ext, extract_flag, i, total_items)
                    elif ext in [".tds", ".tdsx"]:
                        file_path = download_datasource(id_, display_name, ext, extract_flag, i, total_items)

                if not file_path:
                    status_container.error(f"Failed to download: {display_name}. The server may have denied access, or the item was removed.")
                    continue
                else:
                    try:
                        exists = os.path.exists(file_path)
                    except Exception:
                        exists = False
                    status_container.success(f"Downloaded to: {file_path}")
                    if not exists:
                        status_container.warning("Downloaded path does not exist on disk. Please check permissions and working directory.")
                    # Offer source file download from UI when retention is ON
                    if retain_files and exists:
                        try:
                            with open(file_path, "rb") as srcf:
                                st.download_button(
                                    label=f"Download Source: {os.path.basename(file_path)}",
                                    data=srcf,
                                    file_name=os.path.basename(file_path),
                                    mime="application/octet-stream",
                                    key=f"src_download_{i}"
                                )
                        except Exception as e:
                            status_container.warning(f"Could not provide source download button: {e}")

                # Step 2: Extract metadata if requested
                if extract_flag:
                    status_container.info(f"Extracting metadata for {display_name}...")
                    # Save metadata reports alongside their downloads so Combine can find them
                    out_dir = workbooks_dir if (item_type == "Workbook") else datasources_dir
                    extractor = TableauMetadataExtractor(output_dir=out_dir)
                    # Run extraction with a timeout and heartbeat to avoid UI freeze
                    output_path = None
                    try:
                        from concurrent.futures import ThreadPoolExecutor, TimeoutError as _FuturesTimeout
                        import time as _time
                        _timeout_seconds = 180  # 3 minutes per file
                        with ThreadPoolExecutor(max_workers=1) as _exec:
                            _fut = _exec.submit(extractor.process_file, file_path)
                            _start = _time.time()
                            _dots = [".", "..", "..."]
                            _di = 0
                            while True:
                                try:
                                    output_path = _fut.result(timeout=0.25)
                                    break
                                except _FuturesTimeout:
                                    # heartbeat update
                                    _di = (_di + 1) % 3
                                    status_container.info(f"Extracting metadata for {display_name}{_dots[_di]}")
                                    if (_time.time() - _start) > _timeout_seconds:
                                        status_container.error("Extraction timed out after 180s. The file may be very large or malformed.")
                                        try:
                                            _exec.shutdown(cancel_futures=True)
                                        except Exception:
                                            pass
                                        output_path = None
                                        break
                    except Exception as _ext_err:
                        status_container.error(f"Extraction failed: {_ext_err}")

                    if output_path and os.path.exists(output_path):
                        processed_items += 1
                        status_container.success(f"Successfully extracted metadata for {display_name}.")
                        try:
                            st.caption(f"Saved to: {os.path.abspath(output_path)}")
                        except Exception:
                            pass

                        # Show individual download button (combined mode reads from directories later)
                        with open(output_path, "rb") as f:
                            st.download_button(
                                label=f"Download Report for {os.path.basename(display_name)}",
                                data=f,
                                file_name=os.path.basename(output_path),
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"download_btn_{i}"
                            )
                    else:
                        status_container.error(f"Failed to extract metadata for {display_name}.")

                # Step 3: Cleanup downloaded file when retention is OFF
                # If user does not want to retain files, remove the downloaded workbook/datasource
                if not retain_files and file_path and os.path.exists(file_path):
                    try:
                        os.remove(file_path)
                        status_container.info(f"🧹 Removed source file: {os.path.basename(file_path)} (retain files OFF)")
                    except Exception as cleanup_err:
                        status_container.warning(f"Could not remove {os.path.basename(file_path)}: {cleanup_err}")

            except Exception as e:
                status_container.error(f"An error occurred while processing {display_name}: {e}")

        # Combine metadata if requested
        if combine_flag and processed_items > 0 and not st.session_state.processing_cancelled:
            st.session_state.current_operation = "Combining metadata files"

            try:
                # Ensure combined_metadata directory exists
                os.makedirs(combined_metadata_dir, exist_ok=True)

                if st.session_state.selected_option == "Workbooks":
                    output_path = os.path.abspath(
                        os.path.join(combined_metadata_dir, "combined_metadata_workbook.xlsx"))

                    # Call the combine function for workbooks
                    combined_file = combine_enhanced_metadata(
                        directory=workbooks_dir,
                        outname=output_path,
                        status_container=status_container
                    )

                elif st.session_state.selected_option == "Published Data Sources":
                    output_path = os.path.abspath(
                        os.path.join(combined_metadata_dir, "combined_metadata_datasource.xlsx"))

                    # Call the combine function for published data sources
                    combined_file = combine_published_datasources(
                        input_dir=datasources_dir,
                        output_path=output_path,
                        status_container=status_container
                    )

                elif st.session_state.selected_option == "Combined":
                    output_path = os.path.abspath(
                        os.path.join(combined_metadata_dir, "combined_metadata_combined.xlsx"))

                    # Use the new unified combiner to produce workbook-structured Excel
                    combined_file = combine_all_metadata(
                        workbooks_dir=workbooks_dir,
                        datasources_dir=datasources_dir,
                        output_path=output_path,
                        status_container=status_container,
                    )

                if combined_file and os.path.exists(combined_file):
                    status_container.success("Metadata combination completed successfully!")
                    show_status(f"Combined file saved: {os.path.basename(combined_file)}", is_toast=True)
                    # Provide download button for combined file
                    try:
                        with open(combined_file, "rb") as cf:
                            st.download_button(
                                label=f"Download Combined: {os.path.basename(combined_file)}",
                                data=cf,
                                file_name=os.path.basename(combined_file),
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="download_combined"
                            )
                    except Exception as e:
                        status_container.warning(f"Could not provide combined download button: {e}")
                

            except Exception as e:
                status_container.error(f"Error combining metadata files: {str(e)}")

        # If combine was requested but nothing was processed/extracted
        if combine_flag and processed_items == 0 and not st.session_state.processing_cancelled:
            status_container.warning("Combine is enabled but no items were extracted. Enable 'Extract Metadata' and process items first.")

        # Processing completed; clear confirmation so the banner disappears
        try:
            st.session_state.selection_confirmed = False
        except Exception:
            pass

# Footer with additional information

with st.expander("ℹ️ About Tableau Metadata Extractor Pro", expanded=False):
    st.markdown("""
    ### Features
    - **Enhanced Metadata Extraction**: Comprehensive extraction of workbook and data source metadata
    - **Object Type Tracking**: Automatically categorizes Workbooks vs Data Sources
    - **Advanced Search**: Search across multiple metadata fields
    - **File Retention Options**: Choose whether to keep or delete files after processing
    - **Modular Architecture**: Clean, maintainable code structure
    - **Enhanced UI/UX**: Modern interface with hover effects and better styling

    ### Supported Metadata
    - Data source connections and SQL queries
    - Calculated fields and formulas
    - Parameters and their configurations
    - Filters and their settings
    - Sets and groups
    - Worksheet and dashboard structures
    - Repository information

    ### Sample Files
    Check the `sample_workbooks` directory for example files that demonstrate various metadata extraction capabilities.
    """)

with st.expander(" 👉 Click to open the Readme steps ", expanded=False):
    st.markdown("""
### Tableau Metadata Extractor

#### Introduction
- Simplifies metadata extraction from Tableau workbooks and published data sources
- Modern web-based interface for easy access and use
- Automates metadata collection for auditing, documentation, and analysis

#### Features

##### Modes of Operation
- **Workbooks**: Extract from .twb, .twbx files
- **Published Data Sources**: Extract from .tds, .tdsx files
- **Combined Mode**: Extract from both and merge into one Excel file

##### Processing Options
- **Select All**: Select all files for extraction
- **Extract Metadata**: Creates individual Excel files with detailed metadata
- **Combine Metadata**: Merges metadata into a single Excel file
- **Retain Files**: Option to keep downloaded files for future use

##### Search & Filter
- Search across all metadata fields
- Filter by content type and other attributes

#### How to Use

##### Extracting Metadata
1. Navigate to the Workbooks tab
2. Upload .twb or .twbx files
3. Select files and enable 'Extract Metadata'
4. View and download results

##### Combining Metadata
1. Select multiple workbooks or data sources
2. Enable 'Extract Metadata' and 'Combine Metadata' options
3. Process the files
4. Download the combined report

##### Searching Metadata
1. Use the search bar to find specific content
2. Apply filters to narrow down results
3. View detailed information in the results table

##### File Management
- Use the 'Retain Files' option to keep source files after processing
- All processed files are available for download
- workbooks
- public data sources (pds)
- combined mode

For all cases, either use both toggles or ensure files are present locally

    """)
# Debug information has been removed for security