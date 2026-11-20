"""
File Operations Module

Handles all file I/O operations for the Tableau metadata extraction tool.
"""

import os
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple, Dict, Any

class FileOperations:
    """Handles file operations for Tableau metadata extraction."""
    
    @staticmethod
    def ensure_directory_exists(directory: str) -> bool:
        """Ensure that a directory exists, creating it if necessary."""
        try:
            os.makedirs(directory, exist_ok=True)
            return True
        except Exception as e:
            print(f"Error creating directory {directory}: {str(e)}")
            return False
    
    @staticmethod
    def is_valid_file(file_path: str) -> bool:
        """Check if a file exists and is accessible."""
        return os.path.isfile(file_path) and os.access(file_path, os.R_OK)
    
    @staticmethod
    def get_file_extension(file_path: str) -> str:
        """Get the lowercase file extension without the dot."""
        return Path(file_path).suffix.lower()[1:] if Path(file_path).suffix else ''
    
    @staticmethod
    def extract_twbx(file_path: str, extract_dir: str) -> Optional[str]:
        """
        Extract a .twbx file to a temporary directory.
        
        Args:
            file_path: Path to the .twbx file
            extract_dir: Directory to extract to
            
        Returns:
            Path to the extracted .twb file, or None if extraction failed
        """
        try:
            # Create extraction directory if it doesn't exist
            os.makedirs(extract_dir, exist_ok=True)
            
            # Extract the .twbx file (which is a zip file)
            with zipfile.ZipFile(file_path, 'r') as zip_ref:
                # Find the .twb file inside the .twbx
                twb_files = [f for f in zip_ref.namelist() if f.lower().endswith('.twb')]
                if not twb_files:
                    print(f"No .twb file found in {file_path}")
                    return None
                
                # Extract the first .twb file found
                twb_file = twb_files[0]
                zip_ref.extract(twb_file, extract_dir)
                
                # Return the path to the extracted .twb file
                return os.path.join(extract_dir, twb_file)
                
        except Exception as e:
            print(f"Error extracting {file_path}: {str(e)}")
            return None
    
    @staticmethod
    def extract_tdsx(file_path: str, extract_dir: str) -> Optional[str]:
        """
        Extract a .tdsx file to a temporary directory and return the embedded .tds path.
        """
        try:
            os.makedirs(extract_dir, exist_ok=True)
            with zipfile.ZipFile(file_path, 'r') as zip_ref:
                tds_files = [f for f in zip_ref.namelist() if f.lower().endswith('.tds')]
                if not tds_files:
                    print(f"No .tds file found in {file_path}")
                    return None
                tds_file = tds_files[0]
                zip_ref.extract(tds_file, extract_dir)
                return os.path.join(extract_dir, tds_file)
        except Exception as e:
            print(f"Error extracting {file_path}: {str(e)}")
            return None
    
    @staticmethod
    def create_temp_directory() -> str:
        """Create a temporary directory for file operations."""
        return tempfile.mkdtemp(prefix='tableau_metadata_')
    
    @staticmethod
    def cleanup_temp_directory(directory: str) -> bool:
        """
        Remove a temporary directory and its contents.
        
        Args:
            directory: Path to the directory to remove
            
        Returns:
            bool: True if successful, False otherwise
        """
        try:
            if os.path.exists(directory):
                shutil.rmtree(directory)
            return True
        except Exception as e:
            print(f"Error cleaning up directory {directory}: {str(e)}")
            return False
    
    @staticmethod
    def find_files(directory: str, extensions: List[str]) -> List[str]:
        """
        Find all files with the given extensions in a directory.
        
        Args:
            directory: Directory to search in
            extensions: List of file extensions to include (without leading .)
            
        Returns:
            List of file paths matching the extensions
        """
        extensions = [ext.lower() for ext in extensions]
        matched_files = []
        
        for root, _, files in os.walk(directory):
            for file in files:
                if FileOperations.get_file_extension(file) in extensions:
                    matched_files.append(os.path.join(root, file))
        
        return matched_files
    
    @staticmethod
    def get_output_path(base_name: str, output_dir: str, suffix: str = '', extension: str = '.xlsx') -> str:
        """
        Generate an output file path with an optional suffix.
        
        Args:
            base_name: Base name of the file (without extension)
            output_dir: Directory to save the file in
            suffix: Optional suffix to add to the filename
            extension: File extension to use for the output (default: '.xlsx')
            
        Returns:
            Full path to the output file
        """
        # Ensure the output directory exists
        FileOperations.ensure_directory_exists(output_dir)
        
        # Clean the base name and append suffix once
        clean_name = os.path.splitext(os.path.basename(base_name))[0]
        if suffix:
            clean_name = f"{clean_name}_{suffix}"
            
        # Normalize extension
        if not extension:
            extension = '.xlsx'
        if not extension.startswith('.'):
            extension = f'.{extension}'
        
        # Return stable name (overwrite if exists). Suffix already applied above.
        return os.path.join(output_dir, f"{clean_name}{extension}")
