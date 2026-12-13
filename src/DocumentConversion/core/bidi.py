"""
Bidirectional (RTL/Hebrew) text handling for Word documents.

Provides paragraph-level and run-level bidi injection for Hebrew/Arabic
documents, LTR stray-bidi cleanup for English documents, plus detection helpers.
"""

import re

from lxml import etree

from ..config import W, M, RTL_CHAR_PATTERN
from .docx_utils import parse_xml, serialize_xml


# Style names that indicate a paragraph or run should stay LTR in an RTL document.
_LTR_STYLE_PATTERNS = re.compile(
    r'(?:[Cc]ode|[Vv]erbatim|[Uu][Rr][Ll]|[Hh]yperlink|[Ss]ource[Cc]ode)'
)
_LTR_PARA_STYLES = {"Bibliography", "SourceCode", "VerbatimChar"}


# ---------------------------------------------------------------------------
# Detection
# ---------------------------------------------------------------------------

def is_rtl_language(lang_name):
    """Return True if the language name implies RTL text direction."""
    from ..config import RTL_LANGUAGES
    return bool(lang_name) and lang_name.lower() in RTL_LANGUAGES


def contains_rtl_chars(text):
    """Return True if the text contains any RTL characters (Hebrew, Arabic, etc.)."""
    return bool(re.search(RTL_CHAR_PATTERN, text))


def _get_prose_text(p_elem):
    """Get paragraph text excluding OMML math (<m:t>) elements."""
    return "".join((t.text or "") for t in p_elem.iter(W("t")))


def _is_pure_english_paragraph(p_elem):
    """Return True if a paragraph contains real English/Latin words and zero RTL chars.

    Used inside Hebrew documents so pure-English paragraphs (e.g., an English
    abstract, quotation, or table cell) remain LTR instead of flipping backwards.
    Paragraphs with only numbers/punctuation/math/images return False so they
    still inherit the Hebrew document's RTL layout.
    """
    prose = _get_prose_text(p_elem)
    if contains_rtl_chars(prose):
        return False
    # Require at least one Latin word of 2+ letters (avoids mistaking single math/label letters)
    return bool(re.search(r'[A-Za-z]{2,}', prose))


# ---------------------------------------------------------------------------
# Run-level helpers
# ---------------------------------------------------------------------------

def _is_ltr_run(r_elem, is_hebrew_para):
    """Return True if a run element should be left as LTR."""
    rpr = r_elem.find(W("rPr"))

    # Check 1: already explicitly LTR
    if rpr is not None:
        rtl_el = rpr.find(W("rtl"))
        if rtl_el is not None and rtl_el.get(W("val")) == "0":
            return True

    # Check 2: code/verbatim/URL/hyperlink style
    if rpr is not None:
        rstyle = rpr.find(W("rStyle"))
        if rstyle is not None:
            val = rstyle.get(W("val"), "")
            if _LTR_STYLE_PATTERNS.search(val):
                return True

    # Check 3: explicit English language tag
    if rpr is not None:
        lang_el = rpr.find(W("lang"))
        if lang_el is not None:
            lang_val = lang_el.get(W("val"), "") or lang_el.get(W("eastAsia"), "")
            if re.match(r'en[_-]', lang_val, re.IGNORECASE):
                return True

    # Check 4: Paragraph Context (The Aggression Fix)
    # In Hebrew paragraphs, aggressively mark neutral runs (punctuation, numbers, colons)
    # as RTL so brackets/colons don't flip. In non-Hebrew paragraphs, leave runs LTR.
    if is_hebrew_para:
        return False
    return True


# ---------------------------------------------------------------------------
# Document-level patching
# ---------------------------------------------------------------------------

def add_bidi_to_paragraphs(xml_str):
    """Add <w:bidi/> to RTL paragraphs, creating <w:pPr> if missing.

    Skips:
    - Bibliography / SourceCode / Code paragraphs
    - Paragraphs explicitly marked LTR (<w:bidi w:val="0"/>) such as numbered equations
    - Pure-English prose paragraphs inside Hebrew documents
    """
    root = parse_xml(xml_str)
    for p_elem in root.iter(W("p")):
        ppr = p_elem.find(W("pPr"))
        if ppr is not None:
            pstyle = ppr.find(W("pStyle"))
            if pstyle is not None:
                style_val = pstyle.get(W("val"), "")
                if style_val in _LTR_PARA_STYLES or _LTR_STYLE_PATTERNS.search(style_val):
                    continue
            # Respect explicit bidi="0" (e.g., numbered equations) or existing <w:bidi/>
            if ppr.find(W("bidi")) is not None:
                continue

        # Skip pure-English prose paragraphs so they stay LTR
        if _is_pure_english_paragraph(p_elem):
            continue

        if ppr is None:
            ppr = etree.Element(W("pPr"))
            p_elem.insert(0, ppr)
        etree.SubElement(ppr, W("bidi"))

    return serialize_xml(root).decode("utf-8")


def add_rtl_to_runs(xml_str):
    """Add <w:rtl/> contextually based on the paragraph's dominant language.

    In Hebrew paragraphs, all neutral runs (punctuation, numbers, spaces) are
    marked RTL to prevent reordering. In non-Hebrew paragraphs, runs are left
    alone so English text renders correctly.
    """
    root = parse_xml(xml_str)

    for p_elem in root.iter(W("p")):
        ppr = p_elem.find(W("pPr"))
        if ppr is not None:
            pstyle = ppr.find(W("pStyle"))
            if pstyle is not None:
                style_val = pstyle.get(W("val"), "")
                if style_val in _LTR_PARA_STYLES or _LTR_STYLE_PATTERNS.search(style_val):
                    continue
            bidi_el = ppr.find(W("bidi"))
            if bidi_el is not None and bidi_el.get(W("val")) in ("0", "false"):
                continue

        para_text = _get_prose_text(p_elem)
        is_hebrew_para = contains_rtl_chars(para_text)

        for r_elem in p_elem.findall(W("r")):
            rpr = r_elem.find(W("rPr"))
            # Skip runs that already have any <w:rtl> element
            if rpr is not None and rpr.find(W("rtl")) is not None:
                continue

            if _is_ltr_run(r_elem, is_hebrew_para):
                continue

            # Inject <w:rtl/>
            if rpr is None:
                rpr = etree.Element(W("rPr"))
                r_elem.insert(0, rpr)
            etree.SubElement(rpr, W("rtl"))

    return serialize_xml(root).decode("utf-8")


def strip_stray_bidi_for_ltr(xml_str):
    """Safeguard for LTR (English) documents: remove any stray <w:bidi/>, <w:rtl/>,
    or <w:bidiVisual/> tags that may leak from templates or Pandoc defaults.

    Preserves <w:rtl/> only on runs that actually contain RTL characters.
    """
    root = parse_xml(xml_str)

    for p_elem in root.iter(W("p")):
        prose = _get_prose_text(p_elem)
        if not contains_rtl_chars(prose):
            ppr = p_elem.find(W("pPr"))
            if ppr is not None:
                for bidi_el in list(ppr.findall(W("bidi"))):
                    val = bidi_el.get(W("val"))
                    # Remove active bidi (no val, "1", or "true"); keep explicit "0" if present
                    if val in (None, "1", "true"):
                        ppr.remove(bidi_el)

        for r_elem in p_elem.findall(W("r")):
            run_text = "".join((t.text or "") for t in r_elem.findall(W("t")))
            if not contains_rtl_chars(run_text):
                rpr = r_elem.find(W("rPr"))
                if rpr is not None:
                    for rtl_el in list(rpr.findall(W("rtl"))):
                        val = rtl_el.get(W("val"))
                        if val in (None, "1", "true"):
                            rpr.remove(rtl_el)

    for tbl_pr in root.iter(W("tblPr")):
        for bv in list(tbl_pr.findall(W("bidiVisual"))):
            tbl_pr.remove(bv)

    return serialize_xml(root).decode("utf-8")
