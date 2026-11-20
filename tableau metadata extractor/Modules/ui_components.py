import streamlit as st
import pandas as pd
from typing import List, Dict, Any, Tuple, Optional
import time
from io import BytesIO
import base64


def apply_custom_css():
    st.markdown(
        """
        <style>
        .block-container { padding-top: 1rem; }
        </style>
        """,
        unsafe_allow_html=True,
    )


def create_navigation_sidebar() -> Tuple[bool, bool, bool, object]:
    with st.sidebar:
        st.header("Navigation")
        workbooks = st.button("Workbooks")
        published = st.button("Published Datasources")
        combined = st.button("Combined")
        st.divider()
        uploaded = st.file_uploader("Upload .twb/.twbx/.tds/.tdsx", type=["twb", "twbx", "tds", "tdsx"])
    return workbooks, published, combined, uploaded


def create_extraction_options():
    col1, col2 = st.columns(2)
    with col1:
        select_all = st.checkbox("Select all", value=False)
        extract_flag = st.checkbox("Extract metadata", value=True)
    with col2:
        combine_flag = st.checkbox("Combine outputs", value=False)
        retain_files = st.checkbox("Keep downloads", value=True)
    return select_all, extract_flag, combine_flag, retain_files


def create_search_interface():
    with st.expander("Search"):
        q = st.text_input("Query", value="")
        t = st.selectbox("Search type", ["Contains", "Equals", "Regex"], index=0)
    return q, t


def display_metadata_table(df: pd.DataFrame, search_query: str, search_type: str, select_all: bool = False) -> Tuple[List[Dict[str, Any]], pd.DataFrame]:
    """
    Display a table with selectable rows and return selected items.
    
    Args:
        df: DataFrame containing the metadata
        search_query: Text to filter the table
        search_type: Type of search ('Contains', 'Equals', 'Regex')
        select_all: Whether to select all items by default
        
    Returns:
        Tuple of (selected_items, filtered_df)
    """
    if df is None or df.empty:
        st.info("No items to display.")
        return [], pd.DataFrame()

    # Create a copy to avoid modifying the original DataFrame
    filtered = df.copy()
    
    # Apply search filter
    if search_query:
        if search_type == "Contains":
            mask = filtered["Metadata"].astype(str).str.contains(search_query, case=False, na=False)
        elif search_type == "Equals":
            mask = filtered["Metadata"].astype(str).str.lower() == search_query.lower()
        else:  # Regex
            try:
                mask = filtered["Metadata"].astype(str).str.contains(search_query, case=False, na=False, regex=True)
            except:
                mask = pd.Series(True, index=filtered.index)
                st.warning("Invalid regex pattern. Showing all items.")
        filtered = filtered[mask]

    # Add a unique identifier for each row
    filtered['_row_id'] = range(len(filtered))
    
    # Display selection interface
    st.write(f"Found {len(filtered)} items. Select items to process:")
    
    # Create checkboxes for each row
    selected_indices = []
    
    # Add select all/none buttons
    col1, col2 = st.columns([1, 1])
    with col1:
        if st.button("Select All"):
            selected_indices = list(range(len(filtered)))
    with col2:
        if st.button("Clear Selection"):
            selected_indices = []
    
    # Display the table with checkboxes
    for idx, row in filtered.iterrows():
        # Create a unique key for each checkbox
        if st.checkbox(f"{row['Metadata']}", 
                      value=(select_all or (idx in selected_indices)),
                      key=f"select_{row['_row_id']}"):
            selected_indices.append(idx)
    
    # Show selection count
    st.info(f"Selected {len(selected_indices)} items")
    
    # Return the selected items and filtered DataFrame
    selected_items = filtered.iloc[selected_indices].to_dict('records') if selected_indices else []
    return selected_items, filtered


def create_action_buttons(selected_count: int = 0) -> Dict[str, bool]:
    """
    Create action buttons for the UI.
    
    Args:
        selected_count: Number of currently selected items
        
    Returns:
        Dictionary with button states
    """
    actions = {
        'download': False,
        'cancel': False,
        'stats': False,
        'done': False
    }
    
    # Display selected count
    st.write(f"### Selected Items: {selected_count}")
    
    # Create action buttons
    cols = st.columns(4)
    
    with cols[0]:
        if st.button("🔄 Refresh List", help="Reload the items list"):
            st.experimental_rerun()
            
    with cols[1]:
        actions['download'] = st.button("💾 Download Selected", 
                                      type="primary",
                                      disabled=selected_count == 0,
                                      help="Download selected items")
    
    with cols[2]:
        actions['done'] = st.button("✅ Done", 
                                  type="secondary",
                                  help="Confirm selection and process")
    
    with cols[3]:
        actions['cancel'] = st.button("❌ Cancel", 
                                    type="secondary",
                                    help="Cancel current operation")
    
    return actions


def display_progress(progress: int, label: str = "Processing...") -> None:
    """
    Display a progress bar with optional text.
    
    Args:
        progress: Progress percentage (0-100)
        label: Text to display with the progress bar
    """
    progress_bar = st.progress(0)
    progress_bar.progress(min(progress, 100), text=label)
    
    # Add a small delay to allow UI to update
    time.sleep(0.1)
    
    # Clear the progress bar when done
    if progress >= 100:
        time.sleep(0.5)
        progress_bar.empty()


def display_statistics(df: pd.DataFrame, label: str = "Items"):
    st.subheader(f"Statistics - {label}")
    st.write({
        "count": int(len(df) if df is not None else 0),
        "columns": list(df.columns) if df is not None else [],
    })


def show_success_message(msg: str, details: Optional[str] = None) -> None:
    """
    Display a success message with optional details.
    
    Args:
        msg: Main success message
        details: Optional detailed information to display in an expander
    """
    st.success(msg)
    if details:
        with st.expander("View Details"):
            st.code(details, language='text')


def show_error_message(msg: str, details: Optional[str] = None, exception: Optional[Exception] = None) -> None:
    """
    Display an error message with optional details and exception information.
    
    Args:
        msg: Main error message
        details: Optional detailed error information
        exception: Optional exception object to display
    """
    st.error(msg)
    
    if details or exception:
        with st.expander("Error Details"):
            if details:
                st.text(details)
            if exception:
                st.exception(exception)


def get_download_link(data: Any, filename: str, text: str = "Download") -> str:
    """
    Generate a download link for the given data.
    
    Args:
        data: Data to be downloaded (can be DataFrame, string, or bytes)
        filename: Name of the file to be downloaded
        text: Display text for the download link
        
    Returns:
        HTML anchor tag with download link
    """
    if isinstance(data, pd.DataFrame):
        data = data.to_csv(index=False).encode('utf-8')
    elif isinstance(data, str):
        data = data.encode('utf-8')
    
    b64 = base64.b64encode(data).decode()
    return f'<a href="data:file/txt;base64,{b64}" download="{filename}">{text}</a>'


def show_download_buttons(data: Dict[str, Any], base_filename: str) -> None:
    """
    Display download buttons for different formats.
    
    Args:
        data: Dictionary containing data to download (keys are format names)
        base_filename: Base name for downloaded files
    """
    st.subheader("Download Options")
    
    for format_name, format_data in data.items():
        if format_data is not None:
            filename = f"{base_filename}_{format_name}.{format_name.lower()}"
            st.download_button(
                label=f"Download {format_name.upper()}",
                data=format_data,
                file_name=filename,
                mime="text/csv" if format_name.lower() == 'csv' else "application/json"
            )
