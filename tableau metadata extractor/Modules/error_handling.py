"""
Error Handling Module

Provides standardized error handling and logging for the Tableau Metadata Extractor application.
"""

import logging
import traceback
import os
from typing import Optional, Type, TypeVar, Callable, Any, Dict
from functools import wraps

# Configure logging
# Always write the log to the project root (parent of Modules/) so users can find it reliably
try:
    MODULE_DIR = os.path.dirname(__file__)
    PROJECT_ROOT = os.path.abspath(os.path.join(MODULE_DIR, os.pardir))
    LOG_PATH = os.path.join(PROJECT_ROOT, 'tableau_metadata_extractor.log')
except Exception:
    # Fallback to current working directory if path resolution fails
    LOG_PATH = os.path.abspath('tableau_metadata_extractor.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_PATH, mode='a', encoding='utf-8'),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)

# Type variable for generic function typing
F = TypeVar('F', bound=Callable[..., Any])

class TableauExtractorError(Exception):
    """Base exception class for Tableau Extractor specific errors."""
    def __init__(self, message: str, details: Optional[Dict[str, Any]] = None):
        self.message = message
        self.details = details or {}
        super().__init__(self.message)

class FileProcessingError(TableauExtractorError):
    """Raised when there's an error processing a file."""
    pass

class NetworkError(TableauExtractorError):
    """Raised when there's a network-related error."""
    pass

class AuthenticationError(TableauExtractorError):
    """Raised when there's an authentication or authorization error."""
    pass

def handle_errors(func: F) -> F:
    """
    A decorator to handle and log exceptions in a consistent way.
    
    Args:
        func: The function to wrap with error handling
        
    Returns:
        The wrapped function with error handling
    """
    @wraps(func)
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except TableauExtractorError as e:
            # Log the error with details
            logger.error(f"{e.__class__.__name__}: {e.message}")
            if e.details:
                logger.debug(f"Error details: {e.details}")
            # Re-raise the exception for the caller to handle
            raise
        except Exception as e:
            # Log unexpected errors with traceback
            error_msg = f"Unexpected error in {func.__name__}: {str(e)}"
            logger.error(error_msg, exc_info=True)
            # Wrap in our standard error type
            raise TableauExtractorError(
                "An unexpected error occurred. Please check the logs for details.",
                {"original_error": str(e), "function": func.__name__}
            ) from e
    return wrapper  # type: ignore

def log_error(message: str, exc_info: bool = True, **kwargs) -> None:
    """
    Log an error message with optional exception information.
    
    Args:
        message: The error message to log
        exc_info: Whether to include exception information if available
        **kwargs: Additional context to include in the log
    """
    if exc_info:
        logger.error(message, exc_info=True, extra=kwargs)
    else:
        logger.error(message, extra=kwargs)

def log_warning(message: str, **kwargs) -> None:
    """Log a warning message with optional context."""
    logger.warning(message, extra=kwargs if kwargs else None)

def log_info(message: str, **kwargs) -> None:
    """Log an informational message with optional context."""
    logger.info(message, extra=kwargs if kwargs else None)

def log_debug(message: str, **kwargs) -> None:
    """Log a debug message with optional context."""
    logger.debug(message, extra=kwargs if kwargs else None)

def handle_file_operation(func: Callable) -> Callable:
    """
    Decorator specifically for file operations that might fail.
    
    Automatically handles common file operation errors and provides
    more user-friendly error messages.
    """
    @wraps(func)
    def wrapper(*args, **kwargs):
        try:
            return func(*args, **kwargs)
        except FileNotFoundError as e:
            raise FileProcessingError(
                "The specified file or directory was not found.",
                {"path": str(e.filename) if hasattr(e, 'filename') else "unknown"}
            ) from e
        except PermissionError as e:
            raise FileProcessingError(
                "Permission denied when accessing the file or directory.",
                {"path": str(e.filename) if hasattr(e, 'filename') else "unknown"}
            ) from e
        except OSError as e:
            raise FileProcessingError(
                f"An operating system error occurred: {str(e)}",
                {"errno": e.errno, "strerror": e.strerror}
            ) from e
    return wrapper
