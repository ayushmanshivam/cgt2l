"""
Metadata Package

This package contains modules for preparing Tableau metadata for Excel export.
Each module handles a specific sheet in the Excel output.
"""

from .base_preparer import BasePreparer
from .summary_preparer import SummaryPreparer
from .worksheets_preparer import WorksheetsPreparer
from .datasource_preparer import DatasourcePreparer
from .tables_preparer import TablesPreparer
from .columns_preparer import ColumnsPreparer
from .relationships_preparer import RelationshipsPreparer
from .sheet_filters_preparer import SheetFiltersPreparer
from .source_filters_preparer import SourceFiltersPreparer

# Define the mapping of sheet names to their respective preparer classes
PREPARER_MAPPING = {
    # Main sheets
    'Summary': SummaryPreparer,
    'Worksheets': WorksheetsPreparer,
    'Data Sources': DatasourcePreparer,  # Changed from 'Data Source' to match SHEET_NAMES
    'Data Source': DatasourcePreparer,  # Keep for backward compatibility
    'Tables': TablesPreparer,
    'Columns': ColumnsPreparer,
    'Relationships': RelationshipsPreparer,
    'Sheet Level Filters': SheetFiltersPreparer,
    'Source Level Filters': SourceFiltersPreparer,
    # Aliases to match legacy/variant sheet names
    'Data source level filters': SourceFiltersPreparer,  # legacy sheet name used by exporter
    'Data Source Level Filters': SourceFiltersPreparer,  # title-cased variant
    
    # Additional sheets for specific object types
    'Data Source Details': DatasourcePreparer,  # Will be filtered in the preparer
    'Calculations': SummaryPreparer,  # Will be filtered in the preparer
    'Workbooks': SummaryPreparer  # Will be filtered in the preparer
}

def get_preparer(sheet_name: str, metadata: dict, base_name: str, object_type: str) -> BasePreparer:
    """
    Factory function to get the appropriate preparer for a given sheet name.
    
    Args:
        sheet_name: Name of the sheet to prepare
        metadata: Dictionary containing the metadata
        base_name: Base name of the file being processed
        object_type: Type of object ('workbook', 'datasource', 'combined')
        
    Returns:
        An instance of the appropriate preparer class
        
    Raises:
        ValueError: If no preparer is found for the given sheet name
    """
    # First try to get the exact sheet name match
    preparer_class = PREPARER_MAPPING.get(sheet_name)
    
    # If no exact match, try to find a similar key (case-insensitive)
    if not preparer_class:
        for key, prep_class in PREPARER_MAPPING.items():
            if key.lower() == sheet_name.lower():
                preparer_class = prep_class
                break
    
    if not preparer_class:
        raise ValueError(f"No preparer found for sheet: {sheet_name}")
    
    # Create the preparer instance, passing the sheet_name if the constructor accepts it
    try:
        # Try to pass sheet_name as a parameter if the preparer accepts it
        return preparer_class(metadata, base_name, object_type, sheet_name=sheet_name)
    except TypeError:
        # Fall back to not passing sheet_name if the preparer doesn't accept it
        return preparer_class(metadata, base_name, object_type)
