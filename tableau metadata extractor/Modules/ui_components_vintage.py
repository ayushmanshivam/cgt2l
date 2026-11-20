import streamlit as st
import pandas as pd
import os
import secrets


def apply_custom_css():
    """Apply custom CSS for better button styling and UI"""
    st.markdown("""
    <style>
    /* Navigation bar styles */
    [data-testid="stSidebar"] {
        background-color: #1a3a5f;  /* Dark blue background for sidebar */
    }

    /* Navigation header */
    [data-testid="stSidebar"] h2 {
        color: white !important;
        padding: 1rem;
        margin-bottom: 0.5rem;
    }

    /* Navigation buttons */
    .stButton > button {
       width: 100%;
    background-color: rgb(93 119 146);
    color: white;
    border: none;
    border-radius: 8px;
    padding: 0.5rem 1rem;
    margin: 0.25rem 0;
    font-weight: 500;
    text-align: left;
    transition: all 0.2s ease;
    box-shadow: 0px 4px 10px rgb(22 22 24 / 60%);
    }

    /* Button hover effect */
    .stButton > button:hover {
        background-color: gray  /* Slightly lighter on hover */
        color: black;
        transform: none;
       box-shadow: 0px 4px 10px rgb(22 22 24 / 60%);
    }

    /* Selected/Active button style */
    .stButton > button:active,
    .stButton > button:focus,
    .stButton > button:active:not(:disabled),
    .stButton > button:focus:not(:disabled) {
        background-color: #2c3e50;
        color: white;
        border: none;
        box-shadow: none;
    }

    /* Selected button style */
    .selected-button > button,
    .stButton > button:active:not(:disabled),
    .stButton > button:focus:not(:disabled) {
        background-color: white !important;  /* Sky blue for selected/active state */
        color: black !important;  /* Dark text for better contrast */
        border: 2px solid #1E90FF !important;  /* Slightly darker blue border */
        box-shadow: 0 0 0 2px rgba(30, 144, 255, 0.3) !important;  /* Glow effect */
    }

    /* Progress bar styling */
    .stProgress > div > div > div > div {
        /* Animated gradient shimmer */
        background: linear-gradient(90deg, rgba(37,99,235,0.85), rgba(147,51,234,0.9), rgba(37,99,235,0.85));
        background-size: 200% 100%;
        animation: progressShimmer 2.2s linear infinite;
        box-shadow: 0 0 12px rgba(37, 99, 235, 0.35);
    }

    @keyframes progressShimmer {
        0% { background-position: 0% 0%; }
        100% { background-position: 200% 0%; }
    }

    /* Success/warning/error message styling */
    .stSuccess {
        background-color: #d4edda;
        border-color: #c3e6cb;
        color: #155724;
    }

    .stWarning {
        background-color: #fff3cd;
        border-color: #ffeaa7;
        color: #856404;
    }

    .stError {
        background-color: #f8d7da;
        border-color: #f5c6cb;
        color: #721c24;
    }

    /* Sidebar styling */
    .css-1d391kg {
        background-color: #f8f9fa;
    }

    /* Main content area */
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }

    /* Table styling */
    .dataframe {
        border: 1px solid #e0e0e0;
        border-radius: 8px;
    }

    /* Found items banner */
    .found-banner {
        margin: 0.25rem 0 0.5rem 0;
        padding: 10px 14px;
        border-radius: 10px;
        background: rgba(2, 6, 23, 0.08); /* darker than info to differentiate */
        color: #0b1220;
        border: 1px solid rgba(2, 6, 23, 0.12);
        box-shadow: inset 0 1px 0 rgba(255,255,255,0.2);
        font-weight: 600;
    }

    /* Toggle switch styling */
    .stCheckbox > label {
        font-weight: 500;
    }
    /*logo */
    
    .st-emotion-cache-102y9h7 img {
    max-width: 110%;
    vertical-align: top;
    position: relative;
    bottom: 90px;
    right: 20px;
}

    /* --- Tabs: prevent label truncation and adjust sizing for 125% zoom --- */
    /* Ensure tabs size to their content and do not clip long labels */
    .stTabs [data-baseweb="tab-list"],
    .stTabs [role="tablist"] {
        gap: 8px !important;            /* small gap between tabs */
        flex-wrap: wrap !important;      /* allow wrapping on narrow widths */
    }
    .stTabs [role="tab"] {
        flex: 0 0 auto !important;       /* do not force equal widths */
        min-width: max-content !important;/* size to label */
        padding: 0.5rem 1rem !important; /* comfortable padding */
        border-radius: 10px !important;  /* keep rounded look */
    }
    /* Ensure inner markdown text doesn't truncate */
    .stTabs [role="tab"] div[data-testid="stMarkdownContainer"] p,
    .stTabs [role="tab"] p {
        white-space: nowrap !important;
        overflow: visible !important;
        text-overflow: clip !important;
        margin: 0 !important;
    }
    /* On very small widths, allow wrapping at spaces to avoid overflow */
    @media (max-width: 640px) {
        .stTabs [role="tab"] div[data-testid="stMarkdownContainer"] p,
        .stTabs [role="tab"] p {
            white-space: normal !important;
            word-break: keep-all !important;
        }
    }

    /* --- MultiSelect dropdown layering fix: prevent selected chips from overlapping the dropdown menu --- */
    /* Ensure the popover/listbox appears above the value container */
    .stMultiSelect [data-baseweb="popover"],
    .stMultiSelect div[role="listbox"] {
        z-index: 10050 !important;
        max-height: 360px !important; /* constrain list height */
        overflow-y: auto !important;  /* scroll instead of growing */
    }
    /* Avoid clipping the popover within the multiselect container */
    .stMultiSelect,
    .stMultiSelect [data-baseweb="select"] {
        overflow: visible !important;
    }
    /* Keep the selected tags below the popover */
    .stMultiSelect [data-baseweb="tag"] {
        z-index: 1 !important;
    }
    /* Make sure the combobox itself doesn't create a higher stacking context */
    .stMultiSelect [role="combobox"] {
        position: relative;
        z-index: 0 !important;
    }

    /* Reduce excessive gaps inside options list caused by nested wrappers */
    .stMultiSelect div[role="listbox"] > div {
        margin: 0 !important;
        padding: 0 !important;
    }
    .stMultiSelect div[role="option"] {
        padding-top: 6px !important;
        padding-bottom: 6px !important;
    }
    </style>
    """, unsafe_allow_html=True)


def create_navigation_sidebar():
    """Create enhanced navigation sidebar with better styling"""
    # If we've already rendered the sidebar in this rerun, skip re-creating widgets to avoid duplicate keys
    if st.session_state.get("enh_sidebar_rendered"):
        return False, False, False, None, False

    with st.sidebar:
        st.markdown('''
        <div style="position: absolute; top: 10px; left: 10px; z-index: 1000;">
            <img src="https://companieslogo.com/img/orig/CAP.PA_BIG-cbc06f01.png?t=1720244491" width="200" style="margin: 0; padding: 0;">
        </div>
        <div style="margin-top: 100px;"></div>
        ''', unsafe_allow_html=True)
    with st.sidebar:
        # Stable per-session namespace to guarantee unique widget keys
        if "enh_ns" not in st.session_state:
            st.session_state["enh_ns"] = "enh_" + secrets.token_hex(4)
        _ns = st.session_state["enh_ns"]
        nav_container = st.container(border=False)
    
    with nav_container:
        st.header("🎯 Selection")
        # Navigation buttons in a single column
        workbooks_selected = st.button(
            "📊 Workbooks",
            key=f"{_ns}_nav_workbooks",
            help="Extract metadata from Tableau workbooks",
            use_container_width=True
        )

        datasources_selected = st.button(
            "📄 Data Sources",
            key=f"{_ns}_nav_datasources",
            help="Extract metadata from published data sources",
            use_container_width=True
        )

        combined_selected = st.button(
            "🔗 Combined",
            key=f"{_ns}_nav_combined",
            help="Extract from both workbooks and data sources",
            use_container_width=True
        )

        # Local Files as a button
        local_files_selected = st.button(
            "📁 Local Files",
            key=f"{_ns}_nav_local_files",
            help="Upload and process local Tableau files",
            use_container_width=True
        )

        # Mark Local Files as active when clicked
        if local_files_selected:
            st.session_state["active_button"] = "Local Files"

        # File uploader (visible when Local Files is active)
        uploaded_files = []
        show_uploader = local_files_selected or (st.session_state.get("active_button") == "Local Files")
        if show_uploader:
            uploaded_files = st.file_uploader(
                "Upload Tableau Files",
                type=["twb", "twbx", "tds", "tdsx"],
                help="Upload local Tableau files for metadata extraction",
                key=f"{_ns}_file_uploader",
                accept_multiple_files=True
            )

        st.divider()

        # Reset button
        if st.button("🔄 Reset All", type="secondary", use_container_width=True):
            # Thoroughly reset session state used by enhanced UI and local processing
            keys_to_clear_prefixes = (
                'metadata_', 'selected_', 'download_', 'active_',
                'content_', 'current_', 'enh_', 'show_', 'ms_items_'
            )
            keys_to_clear_exact = {
                # Enhanced selection flow
                'selected_items', 'selected_items_frozen', 'selected_payload',
                'selection_confirmed', 'processing_cancelled', 'metadata_content',
                # Toggle flags (enhanced)
                'select_all', 'extract_flag', 'combine_flag', 'retain_files',
                # Local files toggles
                'local_extract_flag', 'local_combine_flag', 'local_retain_flag',
                # View
                'active_button'
            }

            for key in list(st.session_state.keys()):
                if key in keys_to_clear_exact or key.startswith(keys_to_clear_prefixes):
                    try:
                        del st.session_state[key]
                    except Exception:
                        pass

            # Explicitly set toggles off
            st.session_state["select_all"] = False
            st.session_state["extract_flag"] = False
            st.session_state["combine_flag"] = False
            st.session_state["retain_files"] = False
            st.session_state["local_extract_flag"] = False
            st.session_state["local_combine_flag"] = False
            st.session_state["local_retain_flag"] = False

            # Force a clean rerun
            st.rerun()

        # Logout button just below Reset
        logout_selected = st.button("🚪 Log out", type="secondary", use_container_width=True, help="Sign out and return to login")

    # Mark as rendered for this rerun
    st.session_state["enh_sidebar_rendered"] = True

    return workbooks_selected, datasources_selected, combined_selected, uploaded_files, logout_selected


def create_extraction_options():
    """Create extraction and processing options"""

    st.markdown("<hr>", unsafe_allow_html=True)

    col1, col2, col3, col4 = st.columns(4)

    # Initialize session state for toggles if they don't exist
    if "select_all" not in st.session_state:
        st.session_state["select_all"] = False
    if "extract_flag" not in st.session_state:
        st.session_state["extract_flag"] = False
    if "combine_flag" not in st.session_state:
        st.session_state["combine_flag"] = False
    if "retain_files" not in st.session_state:
        st.session_state["retain_files"] = False
    if "select_all_was_true" not in st.session_state:
        st.session_state["select_all_was_true"] = False

    with col1:
        # Get the current toggle state
        current_select_all = st.session_state.get("select_all", False)
        
        # Create the toggle
        select_all = st.toggle(
            "Select All",
            value=current_select_all,
            help="Select all items for processing",
            key="select_all_toggle"
        )
        
        # Check if the toggle state has changed
        if select_all != current_select_all:
            st.session_state["select_all"] = select_all
            if not select_all:
                st.session_state["select_all_was_true"] = True

    with col2:
        extract_flag = st.toggle(
            "Extract Metadata",
            value=st.session_state["extract_flag"],
            help="Extract detailed metadata from files",
            key="extract_flag"
        )

    with col3:
        combine_flag = st.toggle(
            "Combine Results",
            value=st.session_state["combine_flag"],
            help="Combine all metadata into single file. Extracted metadata should be downloaded for combining metadata.",
            key="combine_flag"
        )

    with col4:
        retain_files = st.toggle(
            "Retain Files",
            value=st.session_state["retain_files"],
            help="Keep original files after extraction",
            key="retain_files"
        )

    return select_all, extract_flag, combine_flag, retain_files


def create_search_interface():
    """Create enhanced search interface"""

    st.markdown("<hr>", unsafe_allow_html=True)

    col1, col2 = st.columns([3, 1])

    with col1:
        search_query = st.text_input(
            "Search metadata",
            placeholder="Type to search workbooks, data sources, or metadata...",
            help="Search across all metadata fields"
        )

    with col2:
        search_type = st.selectbox(
            "Search in",
            ["All", "Name", "Description", "Fields"],
            help="Specify search scope"
        )

    return search_query, search_type


def display_metadata_table(df, search_query="", search_type="All", select_all=False):
    """Display enhanced metadata table with filtering and a stable multiselect dropdown.

    Uses a consistent widget key per view so the dropdown remains open across reruns
    on Streamlit >= 1.14 and does not recreate the widget unnecessarily.
    """
    if df.empty:
        st.warning("⚠️ No metadata available. Please select a source from the sidebar.")
        return []

    # Apply search filter
    filtered_df = df.copy()
    if search_query:
        if search_type == "All":
            mask = df.astype(str).apply(
                lambda x: x.str.contains(search_query, case=False, na=False)
            ).any(axis=1)
            filtered_df = df[mask]
        else:
            search_column = "Metadata" if search_type == "Name" else search_type
            if search_column in df.columns:
                filtered_df = df[
                    df[search_column].astype(str).str.contains(search_query, case=False, na=False)
                ]

    # Remove blank rows
    filtered_df = filtered_df.dropna(how='all')
    filtered_df = filtered_df[filtered_df.astype(str).ne('').any(axis=1)]

    if filtered_df.empty:
        st.info("No results found for your search.")
        return []

    # Display results count with a prominent banner
    st.markdown(f"<div class='found-banner'>📊 Found {len(filtered_df)} items</div>", unsafe_allow_html=True)

    # Options for multiselect
    options = filtered_df["Metadata"].tolist() if "Metadata" in filtered_df.columns else filtered_df.iloc[:, 0].tolist()

    # Stable widget key per view
    current_view = st.session_state.get('selected_option', 'workbooks').replace(' ', '_').lower()
    ms_key = f'ms_items_{current_view}'
    widget_key = f'{ms_key}_widget'

    # Initialize persistent selection state if needed
    if ms_key not in st.session_state:
        st.session_state[ms_key] = []

    # Ensure only valid selections remain when options change
    st.session_state[ms_key] = [x for x in st.session_state[ms_key] if x in options]

    # Seed the widget state ONLY when first created OR when Select All is actively true
    if widget_key not in st.session_state:
        st.session_state[widget_key] = list(st.session_state[ms_key])
    # If Select All is toggled on, mirror all options into both states
    if select_all and len(options) > 0:
        st.session_state[ms_key] = options.copy()
        st.session_state[widget_key] = options.copy()

    # Also sanitize any existing widget selection against current options
    if widget_key in st.session_state:
        st.session_state[widget_key] = [x for x in st.session_state[widget_key] if x in options]

    # Render multiselect with stable key and no default (avoid popover close on reruns)
    st.multiselect(
        "Select items to process",
        options=options,
        key=widget_key,
        help="Pick one or more items. Press Done below to confirm."
    )

    # Persist current selection back to view-level state
    selected_items = list(st.session_state.get(widget_key, []))
    st.session_state[ms_key] = selected_items

    # Add a Done button directly under the dropdown; set a simple session flag
    if st.button("Done", key=f"{widget_key}_done"):
        st.session_state['selection_done'] = True
        st.session_state['selection_done_view'] = current_view

    # Show the filtered dataframe in an optional expander to avoid layout shifts
    with st.expander("Preview results", expanded=False):
        st.dataframe(
            filtered_df,
            use_container_width=True,
            hide_index=True
        )

    return selected_items


def create_action_buttons():

    col1, col2, col3 = st.columns(3)

    with col1:
        download_btn = st.button(
            "⬇️ Download ",
            type="primary",
            use_container_width=True,
            help="Download selected items and extract metadata"
        )

    with col2:
        cancel_btn = st.button(
            "❌ Cancel",
            type="secondary",
            use_container_width=True,
            help="Cancel current operation"
        )

    return download_btn, cancel_btn


def display_progress(progress_value, status_text="Processing..."):
    """Display enhanced progress indicator"""
    if progress_value > 0:
        st.subheader("📊 Progress")
        progress_bar = st.progress(progress_value / 100)
        st.text(f"{status_text} ({progress_value}%)")
        return progress_bar
    return None


def display_statistics(metadata_df, selected_option=""):
    """Display detailed statistics about the workbook/data sources"""
    if metadata_df.empty:
        st.warning("No data available for statistics.")
        return

    st.subheader("📈 Detailed Statistics")

    # Create tabs for different statistics
    tab1, tab2, tab3, tab4 = st.tabs(["📊 Overview", "📋 Data Types", "🔍 Details", "📁 Files"])

    with tab1:
        col1, col2, col3, col4 = st.columns(4)

        with col1:
            st.metric("Total Items", len(metadata_df))

        with col2:
            if "Object_Type" in metadata_df.columns:
                workbook_count = len(metadata_df[metadata_df["Object_Type"] == "Workbook"])
                st.metric("Workbooks", workbook_count)

        with col3:
            if "Object_Type" in metadata_df.columns:
                ds_count = len(metadata_df[metadata_df["Object_Type"] == "Data Source"])
                st.metric("Data Sources", ds_count)

        with col4:
            if "Source_File" in metadata_df.columns:
                unique_files = metadata_df["Source_File"].nunique()
                st.metric("Unique Files", unique_files)

    with tab2:
        if "Object_Type" in metadata_df.columns:
            type_counts = metadata_df["Object_Type"].value_counts()
            st.bar_chart(type_counts)
        else:
            st.info("Object type information not available.")

    with tab3:
        # Show detailed breakdown
        if not metadata_df.empty:
            st.write("**Data Preview:**")
            st.dataframe(metadata_df.head(10), use_container_width=True)

            st.write("**Column Information:**")
            col_info = pd.DataFrame({
                "Column": metadata_df.columns,
                "Non-Null Count": [metadata_df[col].notna().sum() for col in metadata_df.columns],
                "Data Type": [str(metadata_df[col].dtype) for col in metadata_df.columns]
            })
            st.dataframe(col_info, use_container_width=True)

    with tab4:
        if "Source_File" in metadata_df.columns:
            file_stats = metadata_df.groupby("Source_File").size().reset_index(name="Item_Count")
            st.write("**Items per File:**")
            st.dataframe(file_stats, use_container_width=True)
        else:
            st.info("Source file information not available.")


def show_success_message(message, details=None):
    """Display enhanced success message"""
    st.success(f"✅ {message}")
    if details:
        with st.expander("📋 Details"):
            st.write(details)


def show_error_message(message, error_details=None):
    """Display enhanced error message"""
    st.error(f"❌ {message}")
    if error_details:
        with st.expander("🔍 Error Details"):
            st.code(str(error_details))
