import os
import zipfile
import logging
import xml.etree.ElementTree as ET
from typing import Any, Dict, List, Optional, Tuple

from .xml_utils import parse_xml, xpath, get_attr  # type: ignore

logger = logging.getLogger(__name__)


def download_datasource_content(server: Any, datasource_obj: Any) -> Optional[bytes]:
    """Download a published datasource (.tds/.tdsx) and return the .tds XML bytes if found."""
    if not server:
        return None
    try:
        import tempfile
        with tempfile.TemporaryDirectory() as tmpdir:
            try:
                downloaded_path = server.datasources.download(
                    datasource_obj.id, filepath=tmpdir, include_extract=False  # type: ignore
                )
            except Exception as e:
                logger.debug(f"Failed to download datasource content: {e}")
                return None

            if not (isinstance(downloaded_path, str) and os.path.isfile(downloaded_path)):
                return None

            # If .tdsx, open and extract the first .tds entry; if .tds, read directly
            if zipfile.is_zipfile(downloaded_path):
                try:
                    with zipfile.ZipFile(downloaded_path, 'r') as zf:
                        tds_candidates = [n for n in zf.namelist() if n.lower().endswith('.tds')]
                        if not tds_candidates:
                            return None
                        with zf.open(tds_candidates[0]) as f:
                            return f.read()
                except Exception as e:
                    logger.debug(f"Failed reading .tdsx: {e}")
                    return None
            else:
                try:
                    with open(downloaded_path, 'rb') as f:
                        return f.read()
                except Exception as e:
                    logger.debug(f"Failed reading .tds: {e}")
                    return None
    except Exception as e:
        logger.debug(f"download_datasource_content unexpected error: {e}")
        return None


def parse_xml_root(xml_content: bytes) -> Optional[ET.Element]:
    """Parse XML bytes into an Element root using xml_utils.parse_xml first as it strips namespaces."""
    if not xml_content:
        return None
    try:
        return parse_xml(xml_content, from_file=False)
    except Exception:
        try:
            return ET.fromstring(xml_content)
        except Exception as e:
            logger.debug(f"Failed to parse XML: {e}")
            return None


def extract_connection_attrs(xml_root: ET.Element) -> Dict[str, Any]:
    """Extract connection attributes from XML root. Returns a flat dict of attributes."""
    attrs: Dict[str, Any] = {}
    if xml_root is None:
        return attrs
    try:
        conn_elems: List[ET.Element] = []
        named_conn_elems: List[ET.Element] = []
        try:
            conn_elems = (xpath(xml_root, './/connection') or [])
            named_conn_elems = (xpath(xml_root, './/named-connection') or [])
        except Exception:
            conn_elems = list(xml_root.iter('connection'))
            named_conn_elems = list(xml_root.iter('named-connection'))

        # Helper to merge attrs without overwriting existing
        def _merge(d: Dict[str, Any], more: Dict[str, Any]):
            for k, v in more.items():
                if v and k not in d:
                    d[k] = v

        # First, harvest from named-connection tags directly (they sometimes carry db/server/user)
        for nce in named_conn_elems:
            def ga(elem: ET.Element, key: str, default: str = '') -> str:
                try:
                    return get_attr(elem, key, default)
                except Exception:
                    return elem.get(key, default)  # type: ignore
            _merge(attrs, {
                'server': ga(nce, 'server', ga(nce, 'host', ga(nce, 'account', ''))),
                'port': ga(nce, 'port', ''),
                'database': ga(nce, 'database', ga(nce, 'dbname', '')),
                'dbname': ga(nce, 'dbname', ga(nce, 'database', '')),
                'schema': ga(nce, 'schema', ''),
                'username': ga(nce, 'username', ga(nce, 'user', '')),
                'service': ga(nce, 'service', ga(nce, 'sid', ga(nce, 'service_name', ''))),
                'warehouse': ga(nce, 'warehouse', ga(nce, 'wh', '')),
                'class': ga(nce, 'class', ga(nce, 'connector', '')),
                'connection_type': ga(nce, 'class', ga(nce, 'connector', '')),
            })
            # Also read connection-properties under named-connection
            try:
                nc_props_parents = xpath(nce, './/connection-properties') or []
            except Exception:
                nc_props_parents = []
            nc_prop_elems: List[ET.Element] = []
            for pp in nc_props_parents or []:
                try:
                    nc_prop_elems.extend(xpath(pp, './/connection-property') or [])
                except Exception:
                    nc_prop_elems.extend(list(pp.iter('connection-property')))
            for pe in nc_prop_elems:
                try:
                    name = ga(pe, 'name', '').strip().lower()
                    value = ga(pe, 'value', '')
                except Exception:
                    name = (pe.get('name') or '').strip().lower()
                    value = pe.get('value') or ''
                if not name or not value:
                    continue
                if name in ('server', 'host', 'account', 'serverurl', 'hosturl') and not attrs.get('server'):
                    attrs['server'] = value
                elif name in ('port', 'tcp port', 'serverport', 'portnumber') and not attrs.get('port'):
                    attrs['port'] = value
                elif name in ('database', 'dbname', 'db', 'defaultdb') and not (attrs.get('dbname') or attrs.get('database')):
                    attrs['dbname'] = value
                    attrs['database'] = value
                elif name == 'schema' and not attrs.get('schema'):
                    attrs['schema'] = value
                elif name in ('user', 'username', 'uid', 'user id') and not attrs.get('username'):
                    attrs['username'] = value
                elif name in ('warehouse', 'wh') and not attrs.get('warehouse'):
                    attrs['warehouse'] = value
                elif name in ('service', 'sid', 'service_name', 'servicename') and not attrs.get('service'):
                    attrs['service'] = value
                elif name in ('class', 'driver', 'dbclass') and not (attrs.get('class') or attrs.get('connection_type')):
                    attrs['class'] = value
                    attrs['connection_type'] = value
                else:
                    key = f"prop_{name}"
                    if key not in attrs:
                        attrs[key] = value

        for ce in conn_elems:
            def ga(elem: ET.Element, key: str, default: str = '') -> str:
                try:
                    return get_attr(elem, key, default)
                except Exception:
                    return elem.get(key, default)  # type: ignore
            # Start with direct attributes on <connection>
            _merge(attrs, {
                'server': ga(ce, 'server', ga(ce, 'host', ga(ce, 'account', ''))),
                'port': ga(ce, 'port', ga(ce, 'tcp port', '')),
                'database': ga(ce, 'database', ga(ce, 'dbname', '')),
                'dbname': ga(ce, 'dbname', ga(ce, 'database', '')),
                'schema': ga(ce, 'schema', ''),
                'username': ga(ce, 'username', ga(ce, 'user', ga(ce, 'uid', ''))),
                'service': ga(ce, 'service', ga(ce, 'sid', ga(ce, 'service_name', ''))),
                'warehouse': ga(ce, 'warehouse', ga(ce, 'wh', '')),
                'class': ga(ce, 'class', ''),
                'connection_type': ga(ce, 'class', ''),
            })
            # Also parse <connection-properties><connection-property name= value=> pairs
            try:
                props_parent = xpath(ce, './/connection-properties') or []
            except Exception:
                props_parent = []
            prop_elems: List[ET.Element] = []
            for pp in props_parent or []:
                try:
                    prop_elems.extend(xpath(pp, './/connection-property') or [])
                except Exception:
                    prop_elems.extend(list(pp.iter('connection-property')))
            for pe in prop_elems:
                try:
                    name = ga(pe, 'name', '').strip().lower()
                    value = ga(pe, 'value', '')
                except Exception:
                    name = (pe.get('name') or '').strip().lower()
                    value = pe.get('value') or ''
                if not name or not value:
                    continue
                # Normalize common names used by drivers/connectors
                if name in ('server', 'host', 'account', 'serverurl', 'hosturl') and not attrs.get('server'):
                    attrs['server'] = value
                elif name in ('port', 'tcp port', 'serverport', 'portnumber') and not attrs.get('port'):
                    attrs['port'] = value
                elif name in ('database', 'dbname', 'db', 'defaultdb') and not (attrs.get('dbname') or attrs.get('database')):
                    attrs['dbname'] = value
                    attrs['database'] = value
                elif name == 'schema' and not attrs.get('schema'):
                    attrs['schema'] = value
                elif name in ('user', 'username', 'uid', 'user id') and not attrs.get('username'):
                    attrs['username'] = value
                elif name in ('warehouse', 'wh') and not attrs.get('warehouse'):
                    attrs['warehouse'] = value
                elif name in ('service', 'sid', 'service_name', 'servicename') and not attrs.get('service'):
                    attrs['service'] = value
                elif name in ('class', 'driver', 'dbclass') and not (attrs.get('class') or attrs.get('connection_type')):
                    attrs['class'] = value
                    attrs['connection_type'] = value
                # Keep unknown properties as-is under a namespaced key for diagnostics
                else:
                    key = f"prop_{name}"
                    # Don't overwrite if already present
                    if key not in attrs:
                        attrs[key] = value
            # Do not break; continue to merge from additional connections/named-connections
    except Exception as e:
        logger.debug(f"extract_connection_attrs error: {e}")
    return {k: v for k, v in attrs.items() if v}


def extract_tables_and_fields(xml_root: ET.Element) -> Tuple[Dict[str, Dict[str, Any]], List[Dict[str, Any]]]:
    """Extract tables and fields from a .tds XML root.
    Returns (tables_dict, fields_list).
    """
    tables: Dict[str, Dict[str, Any]] = {}
    fields: List[Dict[str, Any]] = []
    if xml_root is None:
        return tables, fields
        
    def clean_name(name: str) -> str:
        """Remove square brackets and extra whitespace from names."""
        if not name:
            return ''
        # Remove all square brackets and trim whitespace
        return name.replace('[', '').replace(']', '').strip()
    
    try:
        # First pass: collect all tables from column metadata
        column_parents = {}
        for col in xml_root.findall('.//metadata-record'):
            if col.get('class') == 'column':
                local_name = col.find('local-name')
                parent_name = col.find('parent-name')
                if local_name is not None and parent_name is not None:
                    col_name = local_name.text or ''
                    table_name = parent_name.text or ''
                    column_parents[clean_name(col_name)] = clean_name(table_name)
        
        # Second pass: process tables
        for table in xml_root.findall('.//relation') + xml_root.findall('.//table'):
            # Get table name - prefer parent-name from column metadata
            table_name = ''
            
            # Check if we have a parent-name from column metadata
            if column_parents:
                table_name = next(iter(column_parents.values()), '')
            
            # Fall back to table attributes if no parent-name found
            if not table_name:
                table_name = table.get('name') or table.get('table') or table.get('caption') or ''
                table_name = clean_name(table_name)
            
            if not table_name:
                continue
                
            # Get schema and database info
            schema = clean_name(table.get('schema', ''))
            database = clean_name(table.get('database', ''))
            
            # Create a unique key for the table
            key_parts = []
            if database:
                key_parts.append(database)
            if schema:
                key_parts.append(schema)
            key_parts.append(table_name)
            key = '.'.join(key_parts)
            
            if key not in tables:
                tables[key] = {
                    'name': table_name,
                    'type': table.get('type', 'Table'),
                    'connection_type': 'N/A',
                    'database': database or 'N/A',
                    'schema': schema or 'N/A',
                    'columns': []
                }
        # Fields from column nodes
        def _append_field(name: str, tname: str, ftype: str, role: str, agg: str, hidden: bool, desc: str, calc: Optional[str] = None):
            # Clean up field names and table names
            clean_field_name = clean_name(name)
            clean_table_name = column_parents.get(clean_field_name, clean_name(tname))
            
            # If we couldn't find a table name, use the first available parent name or default
            if not clean_table_name and column_parents:
                clean_table_name = next(iter(column_parents.values()), 'N/A')
            
            field_obj = {
                'id': clean_field_name,
                'name': clean_field_name,
                'description': clean_name(desc),
                'data_type': clean_name(ftype) or 'N/A',
                'role': clean_name(role) or 'N/A',
                'aggregation': clean_name(agg) or 'N/A',
                'default_format': '',
                'calculation': clean_name(str(calc)) if calc else None,
                'is_hidden': hidden,
                'table': {'name': clean_table_name, 'type': 'Table'} if clean_table_name else None,
            }
            fields.append(field_obj)
            
            # Only add to tables if we have a valid table name
            if clean_table_name and clean_table_name != 'N/A':
                # Create a unique key for the table
                table_key = clean_table_name.lower()
                
                if table_key not in tables:
                    tables[table_key] = {
                        'name': clean_table_name,
                        'type': 'Table',
                        'connection_type': 'N/A',
                        'database': 'N/A',
                        'schema': 'N/A',
                        'columns': []
                    }
                
                # Ensure columns list exists and is a list
                if 'columns' not in tables[table_key] or not isinstance(tables[table_key]['columns'], list):
                    tables[table_key]['columns'] = []
                    
                # Add column if not already present
                existing_columns = {col['name'].lower() for col in tables[table_key]['columns']}
                if clean_field_name.lower() not in existing_columns:
                    tables[table_key]['columns'].append({
                        'id': clean_field_name,
                        'name': clean_field_name,
                        'caption': clean_field_name,
                        'data_type': clean_name(ftype) or 'N/A',
                        'role': clean_name(role) or 'N/A',
                        'aggregation': clean_name(agg) or 'N/A',
                        'calculation': clean_name(str(calc)) if calc else None,
                    })

        col_nodes: List[ET.Element] = []
        try:
            col_nodes = xpath(xml_root, './/column') or []
        except Exception:
            col_nodes = list(xml_root.iter('column'))
        for ce in col_nodes:
            def ga(elem: ET.Element, key: str, default: str = '') -> str:
                try:
                    return get_attr(elem, key, default)
                except Exception:
                    return elem.get(key, default)  # type: ignore
                    
            cname = ga(ce, 'name', ga(ce, 'caption', ga(ce, 'local-name', '')))
            if not cname:
                continue
                
            # Clean up column name
            if cname.startswith('[') and cname.endswith(']'):
                cname = cname[1:-1].strip()
            elif (cname.startswith('"') and cname.endswith('"')) or (cname.startswith("'") and cname.endswith("'")):
                cname = cname[1:-1].strip()
                
            ftype = ga(ce, 'datatype', ga(ce, 'type', ''))
            role = ga(ce, 'role', '')
            agg = ga(ce, 'aggregation', '')
            hidden = (ga(ce, 'hidden', 'false').lower() == 'true')
            desc = ga(ce, 'description', '')
            
            # For columns, first check if they belong to the 'Extract' table
            tname = ga(ce, 'tablename', '')
            
            # Special handling for 'Extract' table - preserve it exactly as is
            if tname and tname.strip() == 'Extract':
                tname = 'Extract'  # Keep the original 'Extract' name as is
            else:
                # For other tables, try to get parent-name if available
                tname = ga(ce, 'parent-name', '')
                if not tname and hasattr(ce, 'find'):
                    parent_elem = ce.find('parent-name')
                    if parent_elem is not None and hasattr(parent_elem, 'text') and parent_elem.text:
                        tname = parent_elem.text.strip()
                
                # Fall back to tablename if parent-name not found
                if not tname:
                    tname = ga(ce, 'tablename', '')
                
                # Clean up the table name
                if tname:
                    tname = tname.strip()
                    if tname.startswith('[') and tname.endswith(']'):
                        tname = tname[1:-1].strip()
                    elif (tname.startswith('"') and tname.endswith('"')) or (tname.startswith("'") and tname.endswith("'")):
                        tname = tname[1:-1].strip()
            # find calculation formula if present
            calc_formula = None
            try:
                calc_nodes = xpath(ce, './/calculation') or []
            except Exception:
                calc_nodes = list(ce.iter('calculation'))
            if calc_nodes:
                try:
                    cf = get_attr(calc_nodes[0], 'formula', '')
                except Exception:
                    cf = calc_nodes[0].get('formula', '')  # type: ignore
                calc_formula = cf or None
            _append_field(cname, tname, ftype, role, agg, hidden, desc, calc_formula)

        # Additional fallback: parse metadata-records for columns
        md_nodes: List[ET.Element] = []
        try:
            md_nodes = xpath(xml_root, './/metadata-record') or []
        except Exception:
            md_nodes = list(xml_root.iter('metadata-record'))
        for me in md_nodes:
            def ga2(elem: ET.Element, key: str, default: str = '') -> str:
                try:
                    return get_attr(elem, key, default)
                except Exception:
                    return elem.get(key, default)  # type: ignore
            mclass = (ga2(me, 'class', '') or '').lower()
            if mclass not in ('column', 'column-instance'):
                continue
            # Prefer child tags when present per Tableau metadata-records schema
            # Field Name: remote-name > local-name > name/caption attributes
            cname = ''
            try:
                rn = me.find('remote-name')
                if rn is not None and rn.text:
                    cname = rn.text.strip()
            except Exception:
                pass
            if not cname:
                try:
                    ln = me.find('local-name')
                    if ln is not None and ln.text:
                        cname = ln.text.strip()
                except Exception:
                    pass
            if not cname:
                cname = ga2(me, 'name', ga2(me, 'caption', ''))
            if not cname:
                continue

            # From Table: parent-name (child) > parent-name attribute > tablename attribute
            tname = ''
            try:
                pn = me.find('parent-name')
                if pn is not None and pn.text:
                    tname = pn.text.strip()
            except Exception:
                pass
            if not tname:
                tname = ga2(me, 'parent-name', ga2(me, 'tablename', ''))

            # Field Type: local-type (child) > datatype/type attributes
            ftype = ''
            try:
                lt = me.find('local-type')
                if lt is not None and lt.text:
                    ftype = lt.text.strip()
            except Exception:
                pass
            if not ftype:
                ftype = ga2(me, 'datatype', ga2(me, 'type', ''))

            # Role and aggregation
            role = ga2(me, 'role', '')
            agg = ''
            try:
                agge = me.find('aggregation')
                if agge is not None and agge.text:
                    agg = agge.text.strip()
            except Exception:
                agg = ga2(me, 'aggregation', '')

            hidden = (ga2(me, 'hidden', 'false').lower() == 'true')
            desc = ga2(me, 'description', '')
            # If role missing, infer: numeric types or aggregation implies measure; else dimension
            if not role:
                try:
                    ltf = (ftype or '').lower()
                    if agg or any(t in ltf for t in ['int', 'integer', 'real', 'float', 'double', 'number', 'numeric', 'decimal']):
                        role = 'measure'
                    else:
                        role = 'dimension'
                except Exception:
                    role = 'dimension'
            # calculation may appear as child under metadata-record too
            calc_formula = None
            try:
                calc_nodes = xpath(me, './/calculation') or []
            except Exception:
                calc_nodes = list(me.iter('calculation'))
            if calc_nodes:
                try:
                    cf = get_attr(calc_nodes[0], 'formula', '')
                except Exception:
                    cf = calc_nodes[0].get('formula', '')  # type: ignore
                calc_formula = cf or None
            _append_field(cname, tname, ftype, role, agg, hidden, desc, calc_formula)
    except Exception as e:
        logger.debug(f"extract_tables_and_fields error: {e}")
    return tables, fields
