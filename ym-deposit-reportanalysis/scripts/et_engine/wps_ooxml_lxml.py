"""Optional hardened lxml worksheet streaming and explicit partial recovery."""
from contextvars import ContextVar
from functools import lru_cache
import io
import re
from xml.parsers import expat

from wps_ooxml import MAX_XML_BYTES

RECOVERY = ContextVar('et_worksheet_recovery', default=False)
STREAM_THRESHOLD = 256 * 1024
XML_OPTIONS = {'resolve_entities': False, 'no_network': True, 'load_dtd': False, 'huge_tree': False}


class BackendSyntaxError(ValueError):
    """A streaming backend rejected XML already accepted by the safety pass."""


@lru_cache(maxsize=1)
def optional_etree():
    """Check that both optional XML interfaces accept the hardened options."""
    try:
        from lxml import etree
    except (ImportError, OSError):
        return None
    try:
        parser = etree.XMLParser(recover=True, **XML_OPTIONS)
        etree.fromstring(b'<sheet/>', parser)
        list(etree.iterparse(io.BytesIO(b'<sheet/>'), recover=False, **XML_OPTIONS))
    except (TypeError, ValueError, etree.XMLSyntaxError):
        return None
    return etree


def _iterparse(data, etree):
    """Translate parser-only syntax errors without exposing backend details."""
    try:
        yield from etree.iterparse(io.BytesIO(data), events=('start', 'end'),
                                   recover=False, remove_comments=True,
                                   remove_pis=True, **XML_OPTIONS)
    except etree.XMLSyntaxError as exc:
        raise BackendSyntaxError(
            'Validated worksheet XML was rejected by the optional streaming parser') from exc


def iter_rows(data):
    """Use lxml for large, Expat-validated worksheets."""
    etree = optional_etree() if len(data) >= STREAM_THRESHOLD else None
    if etree is None:
        return None
    return _iterparse(data, etree)


def recovery_bytes(data, exc):
    """Repair only malformed UTF-8 worksheet XML without DTDs or entities."""
    if not RECOVERY.get() or not isinstance(exc.__cause__, expat.ExpatError):
        return None
    etree = optional_etree()
    if etree is None or len(data) > MAX_XML_BYTES:
        return None
    try:
        decoded = data.decode('utf-8-sig')
    except UnicodeError:
        return None
    if '\0' in decoded or re.search(r'<!\s*(?:DOCTYPE|ENTITY)', decoded, re.IGNORECASE):
        return None
    decl = re.match(r'<\?xml\s+[^?]*\bencoding\s*=\s*["\']([^"\']+)', decoded, re.IGNORECASE)
    if decl and decl.group(1).lower() not in ('utf-8', 'utf8', 'us-ascii', 'ascii'):
        return None
    parser = etree.XMLParser(recover=True, remove_comments=True, remove_pis=True, **XML_OPTIONS)
    try:
        root = etree.fromstring(data, parser)
    except etree.XMLSyntaxError:
        return None
    if root is None or root.getroottree().docinfo.doctype:
        return None
    return etree.tostring(root, encoding='utf-8')
