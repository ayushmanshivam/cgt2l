import os
import json
import logging
import streamlit as st

def load_config():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    try:
        with open(os.path.join(script_dir, 'config.json'), 'r') as f:
            return json.load(f)
    except FileNotFoundError:
        st.error("config.json file not found.")
        raise

def setup_logging():
    logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')


def is_sql_like(text: str) -> bool:
    """
    Check if the given text appears to be SQL code.
    
    Args:
        text: The text to check
        
    Returns:
        bool: True if the text appears to be SQL, False otherwise
    """
    if not text or not isinstance(text, str):
        return False
        
    text = text.strip().lower()
    if not text:
        return False
    
    # Check for SQL keywords
    sql_keywords = [
        'select', 'from', 'where', 'join', 'inner join', 'left join', 'right join',
        'group by', 'order by', 'having', 'limit', 'offset', 'with', 'as', 'on', 'and',
        'or', 'not', 'in', 'like', 'between', 'exists', 'case', 'when', 'then', 'else',
        'end', 'distinct', 'union', 'all', 'any', 'some', 'is null', 'is not null'
    ]
    
    if any(keyword in text for keyword in sql_keywords):
        return True
    
    # Check for table.column patterns
    import re
    if re.search(r'\b\w+\.\w+\b', text):
        return True
    
    return False
