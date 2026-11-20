"""
XML Utilities for Tableau metadata parsing

Provides robust parsing, namespace handling, and safe XPath helpers that work
across Tableau XML schema variations (.twb/.twbx/.tds/.tdsx).
"""
from __future__ import annotations
import os
from typing import Any, Iterable, List, Optional, Tuple, Union

try:
    from lxml import etree as ET  # preferred for speed and XPath
    HAS_LXML = True
except Exception:  # pragma: no cover - fallback path
    import xml.etree.ElementTree as ET  # type: ignore
    HAS_LXML = False


def parse_xml(content: Union[str, bytes], from_file: bool = False) -> Any:
    """Parse XML content or file path and return the root element.

    - If lxml is available, use it with recover to handle malformed XML when possible.
    - Strips namespaces for simpler downstream queries.
    """
    if from_file:
        with open(content, 'rb') as f:  # type: ignore[arg-type]
            data = f.read()
    else:
        data = content if isinstance(content, (bytes, bytearray)) else str(content).encode('utf-8')

    if HAS_LXML:
        parser = ET.XMLParser(recover=True, remove_comments=True, remove_blank_text=True)
        root = ET.fromstring(data, parser=parser)
    else:
        root = ET.fromstring(data)

    strip_namespaces(root)
    return root


def strip_namespaces(root: Any) -> None:
    """Remove namespaces in-place for lxml or ElementTree elements.

    Tableau XML heavily uses namespaces; removing them simplifies XPath/tag matching.
    """
    if root is None:
        return
    for elem in root.iter():
        if elem.tag and isinstance(elem.tag, str) and '}' in elem.tag:
            elem.tag = elem.tag.split('}', 1)[1]
        # Clean attributes with namespaced keys
        if hasattr(elem, 'attrib') and isinstance(elem.attrib, dict):
            keys = list(elem.attrib.keys())
            for k in keys:
                if '}' in k:
                    v = elem.attrib.pop(k)
                    elem.attrib[k.split('}', 1)[1]] = v


def xpath(root: Any, path: str) -> List[Any]:
    """Run a simple XPath-like query.

    Supports a small subset that's compatible with both lxml and stdlib ET after
    stripping namespaces. Falls back to findall with ".//tag" patterns.
    """
    if root is None:
        return []
    # Prefer lxml full XPath support
    if HAS_LXML and hasattr(root, 'xpath'):
        try:
            res = root.xpath(path)
            # lxml may return tuples for attribute selections; filter to elements/dicts
            return [r for r in res if r is not None]
        except Exception:
            pass
    # Fallback: handle very simple paths like .//relationship, .//table, etc.
    try:
        if path.startswith('.//'):
            tag = path[3:]
            return list(root.findall(f'.//{tag}'))
        if path.startswith('//'):
            tag = path[2:]
            return list(root.findall(f'.//{tag}'))
        return list(root.findall(path))
    except Exception:
        return []


def get_attr(el: Any, name: str, default: Any = None) -> Any:
    try:
        return el.attrib.get(name, default)
    except Exception:
        return default


def text_of(el: Any, default: str = '') -> str:
    try:
        return (el.text or '').strip()
    except Exception:
        return default


def detect_structure_version(root: Any) -> str:
    """Detects presence of key features to infer Tableau XML structure epoch.

    Returns one of: 'relationships', 'joins', or 'unknown'.
    """
    if not root:
        return 'unknown'
    # Newer model has <relationship> elements at datasource/workbook level
    if xpath(root, './/relationship'):
        return 'relationships'
    # Legacy joins under <join> or <relation type="join"> etc.
    if xpath(root, './/join') or xpath(root, './/relation'):
        return 'joins'
    return 'unknown'


def is_sql_like(s: Optional[str]) -> bool:
    if not s:
        return False
    s_up = s.strip().upper()
    # Basic heuristics
    keywords = ['SELECT', 'FROM', 'JOIN', 'WITH', 'INSERT', 'UPDATE', 'DELETE']
    return any(k in s_up for k in keywords)
