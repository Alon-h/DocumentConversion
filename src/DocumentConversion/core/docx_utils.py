"""
Word (OOXML) XML parsing, serialization, and manipulation helpers.

Provides safe lxml-based XML operations for reading and writing .docx internals.
All Word XML manipulation in the project should use these helpers — never raw
regex on XML strings (except for the legacy colorize_within_runs function).
"""

import re
import zipfile
import os

from lxml import etree

from ..config import OOXML_NS, W, M


# Also register the namespaces that the original script used but aren't in
# the minimal config set.  These are needed so lxml serializes with clean prefixes.
_EXTENDED_NS = {
    **OOXML_NS,
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "v":   "urn:schemas-microsoft-com:vml",
    "o":   "urn:schemas-microsoft-com:office:office",
    "xml": "http://www.w3.org/XML/1998/namespace",
}


# ---------------------------------------------------------------------------
# Parse / serialize
# ---------------------------------------------------------------------------

def parse_xml(xml_bytes_or_str):
    """Parse a Word XML document and return the lxml root element.

    Strips the XML declaration first (lxml's tostring re-adds it) and
    registers all known namespace prefixes so serialized output uses clean
    'w:' prefixes rather than 'ns0:' aliases.

    Args:
        xml_bytes_or_str: Raw XML as bytes or a UTF-8 string.

    Returns:
        lxml.etree._Element — the root element.
    """
    if isinstance(xml_bytes_or_str, str):
        data = xml_bytes_or_str.encode("utf-8")
    else:
        data = xml_bytes_or_str
    # Strip <?xml ...?> declaration so lxml doesn't choke on encoding attr
    data = re.sub(rb'^<\?xml[^?]*\?>\s*', b'', data)
    for prefix, uri in _EXTENDED_NS.items():
        etree.register_namespace(prefix, uri)
    return etree.fromstring(data)


def serialize_xml(root):
    """Serialize an lxml element back to a UTF-8 byte string with XML declaration.

    Returns:
        bytes — the serialized XML.
    """
    return etree.tostring(root, xml_declaration=True, encoding="utf-8", standalone=True)


# ---------------------------------------------------------------------------
# Bookmark management
# ---------------------------------------------------------------------------

def get_max_existing_bookmark_id(xml_bytes_or_str):
    """Return the highest w:id found on any bookmark element in the document.

    Uses XPath on the parsed tree so nested bookmarks inside table cells,
    text boxes, or structured document tags are all found correctly.
    """
    root = parse_xml(xml_bytes_or_str)
    ids = [
        int(el.get(W("id")))
        for el in root.iter(W("bookmarkStart"), W("bookmarkEnd"))
        if el.get(W("id")) is not None
    ]
    return max(ids, default=0)


# ---------------------------------------------------------------------------
# Run property helpers
# ---------------------------------------------------------------------------

def make_ltr_rpr():
    """Return a <w:rPr> element containing <w:rtl w:val="0"/> — forces LTR rendering."""
    rpr = etree.Element(W("rPr"))
    rtl = etree.SubElement(rpr, W("rtl"))
    rtl.set(W("val"), "0")
    return rpr


def get_para_text(p_elem):
    """Return the concatenated text content of all <w:t> children in a paragraph."""
    return "".join((t.text or "") for t in p_elem.iter(W("t")))


def parse_styles_catalog(styles_xml_str) -> dict:
    """Parse word/styles.xml into a dict keyed by w:styleId.

    Returns:
        {
            style_id: {
                "type": str,
                "name": str,
                "shd_fill": Optional[str],
                "border_color": Optional[str],
                "text_color": Optional[str],
            }
        }
    """
    if not styles_xml_str:
        return {}
    root = parse_xml(styles_xml_str)
    catalog = {}
    for st in root.findall(W("style")):
        sid = st.get(W("styleId"))
        if not sid:
            continue
        stype = st.get(W("type")) or "paragraph"
        name_el = st.find(W("name"))
        sname = name_el.get(W("val")) if name_el is not None else sid

        shd_fill = None
        for parent_tag in (W("pPr"), W("tcPr"), W("tblPr")):
            parent = st.find(parent_tag)
            if parent is not None:
                shd = parent.find(W("shd"))
                if shd is not None and shd.get(W("fill")):
                    val = shd.get(W("fill"))
                    if val and val.lower() != "auto":
                        shd_fill = val
                        break

        border_color = None
        tbl_pr = st.find(W("tblPr"))
        if tbl_pr is not None:
            bdrs = tbl_pr.find(W("tblBorders"))
            if bdrs is not None:
                for side in ("top", "left", "bottom", "right"):
                    b = bdrs.find(W(side))
                    if b is not None and b.get(W("color")) and b.get(W("val")) != "none":
                        val = b.get(W("color"))
                        if val.lower() != "auto":
                            border_color = val
                            break

        text_color = None
        rpr = st.find(W("rPr"))
        if rpr is not None:
            col = rpr.find(W("color"))
            if col is not None and col.get(W("val")) and col.get(W("val")).lower() != "auto":
                text_color = col.get(W("val"))

        catalog[sid] = {
            "type": stype,
            "name": sname,
            "shd_fill": shd_fill,
            "border_color": border_color,
            "text_color": text_color,
        }
    return catalog


# ---------------------------------------------------------------------------
# Docx zip read/write
# ---------------------------------------------------------------------------

def read_docx_xml(docx_path, entry_name):
    """Read a single XML entry from a .docx zip and return it as a UTF-8 string.

    Args:
        docx_path: Path to the .docx file.
        entry_name: Zip entry path (e.g. 'word/document.xml').

    Returns:
        The XML content as a string, or None if the entry doesn't exist.
    """
    with zipfile.ZipFile(docx_path, "r") as zin:
        if entry_name in zin.namelist():
            return zin.read(entry_name).decode("utf-8")
    return None


def rewrite_docx(docx_path, patches):
    """Apply a dict of {entry_name: new_bytes_or_str} patches to a .docx file.

    Replaces the specified entries in-place (atomic write via temp file).
    Entries not in the patches dict are copied through unchanged.

    Args:
        docx_path: Path to the .docx file (overwritten in place).
        patches: Dict mapping zip entry names to their new content (bytes or str).
    """
    tmp_path = docx_path + ".tmp.docx"
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.namelist():
                    if item in patches:
                        data = patches[item]
                        if isinstance(data, str):
                            data = data.encode("utf-8")
                        zout.writestr(item, data)
                    else:
                        zout.writestr(item, zin.read(item))
        os.replace(tmp_path, docx_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        raise
