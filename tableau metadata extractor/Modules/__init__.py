"""
Modules package for Tableau Metadata Extractor.

This package contains all the modules required for extracting and processing Tableau metadata.
"""

# Import key functions and classes to make them available at the package level
from .workbook_metadata_extraction import process_workbook_file
from .published_datasource_extraction import process_datasource_file
from .tableau_metadata_extractor import TableauMetadataExtractor

__all__ = [
    'process_workbook_file',
    'process_datasource_file',
    'TableauMetadataExtractor'
]