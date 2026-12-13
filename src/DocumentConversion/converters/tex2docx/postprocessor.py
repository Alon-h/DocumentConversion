"""
DOCX post-processing: XML patching for equation numbers, cross-references,
table/image centering, RTL fixes, styles, margins, and text colors.

All the functions that operate on the generated .docx's XML after Pandoc
has produced it.
"""

import re
import zipfile
import os

from lxml import etree

from ...config import W, M, COLORS, EQMARKER, CAPMARKER, LBLMARKER, REFMARKER, PAGEREFMARKER, UNNUMMARKER, TOCMARKER
from ...core.docx_utils import (
    parse_xml, serialize_xml, get_max_existing_bookmark_id,
    make_ltr_rpr, get_para_text, parse_styles_catalog,
)
from ...core.bidi import add_bidi_to_paragraphs, add_rtl_to_runs, strip_stray_bidi_for_ltr


# ---------------------------------------------------------------------------
# Equation numbering
# ---------------------------------------------------------------------------

def make_numbered_eq_para(p_elem, number, bkmk, bkmk_id, eq_style_id=None):
    """Rebuild a paragraph element as a Word numbered-equation line.

    Takes the parsed <w:p> lxml element, strips the oMathPara wrapper,
    cleans up paragraph properties, and returns a new <w:p> element with:
      [centre ptab] [math] [right ptab] ( [SEQ field] )
    """
    # 1. Collect the oMath element (the actual equation content)
    omath = p_elem.find(".//" + M("oMath"))

    # 2. Build cleaned paragraph properties
    old_ppr = p_elem.find(W("pPr"))
    new_ppr = etree.Element(W("pPr"))
    if eq_style_id:
        etree.SubElement(new_ppr, W("pStyle"), {W("val"): eq_style_id})
    if old_ppr is not None:
        skip_tags = {W("jc"), W("tabs"), W("ind"), W("bidi")}
        if eq_style_id:
            skip_tags.add(W("pStyle"))
        for child in old_ppr:
            if child.tag not in skip_tags:
                new_ppr.append(child.__copy__())
    # Force LTR layout for the equation paragraph
    bidi_off = etree.SubElement(new_ppr, W("bidi"))
    bidi_off.set(W("val"), "0")
    jc = etree.SubElement(new_ppr, W("jc"))
    jc.set(W("val"), "left")

    # 3. Build the new <w:p>
    new_p = etree.Element(W("p"))
    new_p.append(new_ppr)

    # Centre positional tab
    run_c = etree.Element(W("r"))
    pt_c = etree.SubElement(run_c, W("ptab"))
    pt_c.set(W("alignment"), "center")
    pt_c.set(W("relativeTo"), "margin")
    pt_c.set(W("leader"), "none")
    new_p.append(run_c)

    # The math content
    if omath is not None:
        new_p.append(omath.__copy__())

    # Right positional tab
    run_r = etree.Element(W("r"))
    pt_r = etree.SubElement(run_r, W("ptab"))
    pt_r.set(W("alignment"), "right")
    pt_r.set(W("relativeTo"), "margin")
    pt_r.set(W("leader"), "none")
    new_p.append(run_r)

    # Opening parenthesis — explicitly LTR
    t_open = etree.Element(W("t"))
    t_open.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_open.text = "("
    r_open = etree.Element(W("r"))
    r_open.append(make_ltr_rpr())
    r_open.append(t_open)
    new_p.append(r_open)

    # Bookmark start (only for labelled equations)
    write_bkmk = bkmk and not bkmk.startswith("UNLBL")
    if write_bkmk:
        bkmk_start = etree.SubElement(new_p, W("bookmarkStart"))
        bkmk_start.set(W("id"), str(bkmk_id))
        bkmk_start.set(W("name"), bkmk)

    # Complex SEQ field
    def ltr_run(*children):
        rpr = etree.Element(W("rPr"))
        rtl = etree.SubElement(rpr, W("rtl"))
        rtl.set(W("val"), "0")
        r = etree.Element(W("r"))
        r.append(rpr)
        for ch in children:
            r.append(ch)
        return r

    fc_begin = etree.Element(W("fldChar"))
    fc_begin.set(W("fldCharType"), "begin")
    new_p.append(ltr_run(fc_begin))

    instr = etree.Element(W("instrText"))
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = " SEQ Equation \\* ARABIC "
    new_p.append(ltr_run(instr))

    fc_sep = etree.Element(W("fldChar"))
    fc_sep.set(W("fldCharType"), "separate")
    new_p.append(ltr_run(fc_sep))

    # Cached display value
    rpr_cache = etree.Element(W("rPr"))
    rtl_cache = etree.SubElement(rpr_cache, W("rtl"))
    rtl_cache.set(W("val"), "0")
    etree.SubElement(rpr_cache, W("noProof"))
    t_num = etree.Element(W("t"))
    t_num.text = str(number)
    r_cache = etree.Element(W("r"))
    r_cache.append(rpr_cache)
    r_cache.append(t_num)
    new_p.append(r_cache)

    fc_end = etree.Element(W("fldChar"))
    fc_end.set(W("fldCharType"), "end")
    new_p.append(ltr_run(fc_end))

    # Bookmark end
    if write_bkmk:
        bkmk_end = etree.SubElement(new_p, W("bookmarkEnd"))
        bkmk_end.set(W("id"), str(bkmk_id))

    # Closing parenthesis
    t_close = etree.Element(W("t"))
    t_close.text = ")"
    rpr_close = etree.Element(W("rPr"))
    rtl_close = etree.SubElement(rpr_close, W("rtl"))
    rtl_close.set(W("val"), "0")
    r_close = etree.Element(W("r"))
    r_close.append(rpr_close)
    r_close.append(t_close)
    new_p.append(r_close)

    return new_p


def inject_equation_numbers(xml_str, bookmark_id_start, available_styles=None):
    """Walk every <w:p> and number equation paragraphs.

    Returns:
        Tuple of (serialized_xml_str, next_bookmark_id).
    """
    root = parse_xml(xml_str)
    bookmark_id = bookmark_id_start
    pending_num = None
    pending_bkmk = None
    eq_style_id = "EquationNumbered" if (available_styles and "EquationNumbered" in available_styles) else None

    for p_elem in root.iter(W("p")):
        text = get_para_text(p_elem)
        marker_m = re.search(r'EQMARKER(\d+)BKMK(.*?)X', text)

        if marker_m:
            num = marker_m.group(1)
            bkmk = marker_m.group(2) or None

            has_math = (p_elem.find(".//" + M("oMathPara")) is not None or
                        p_elem.find(".//" + M("oMath")) is not None)

            if has_math:
                new_p = make_numbered_eq_para(p_elem, num, bkmk, bookmark_id, eq_style_id=eq_style_id)
                bookmark_id += 1
                p_elem.getparent().replace(p_elem, new_p)
            else:
                pending_num = num
                pending_bkmk = bkmk
                p_elem.getparent().remove(p_elem)
            continue

        if pending_num is not None:
            has_math = (p_elem.find(".//" + M("oMathPara")) is not None or
                        p_elem.find(".//" + M("oMath")) is not None)
            if has_math:
                new_p = make_numbered_eq_para(p_elem, pending_num, pending_bkmk, bookmark_id, eq_style_id=eq_style_id)
                bookmark_id += 1
                p_elem.getparent().replace(p_elem, new_p)
                pending_num = None
                pending_bkmk = None

    return serialize_xml(root).decode("utf-8"), bookmark_id


# ---------------------------------------------------------------------------
# Caption, label, and cross-reference field injection
# ---------------------------------------------------------------------------

def _make_seq_field(cap_type, prefix, bkmk, bkmk_id, apply_rtl, rpr_element):
    """Generate a caption SEQ field with prefix text, bookmark, and colon."""
    elements = []

    def get_rpr():
        if rpr_element is not None:
            rpr = rpr_element.__copy__()
        else:
            rpr = etree.Element(W("rPr"))
        if apply_rtl and rpr.find(W("rtl")) is None:
            etree.SubElement(rpr, W("rtl"))
        return rpr

    r_prefix = etree.Element(W("r"))
    r_prefix.append(get_rpr())
    t_prefix = etree.SubElement(r_prefix, W("t"))
    t_prefix.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_prefix.text = prefix
    elements.append(r_prefix)

    write_bkmk = bkmk and not bkmk.startswith("UNLBL")
    if write_bkmk:
        bkmk_start = etree.Element(W("bookmarkStart"))
        bkmk_start.set(W("id"), str(bkmk_id))
        bkmk_start.set(W("name"), bkmk)
        elements.append(bkmk_start)

    fld = etree.Element(W("fldSimple"))
    fld.set(W("instr"), f" SEQ {cap_type} \\* ARABIC ")
    r_fld = etree.SubElement(fld, W("r"))
    r_fld.append(get_rpr())

    rpr_fld = r_fld.find(W("rPr"))
    if rpr_fld is not None and rpr_fld.find(W("noProof")) is None:
        etree.SubElement(rpr_fld, W("noProof"))

    t_fld = etree.SubElement(r_fld, W("t"))
    t_fld.text = "1"
    elements.append(fld)

    if write_bkmk:
        bkmk_end = etree.Element(W("bookmarkEnd"))
        bkmk_end.set(W("id"), str(bkmk_id))
        elements.append(bkmk_end)

    r_colon = etree.Element(W("r"))
    r_colon.append(get_rpr())
    t_colon = etree.SubElement(r_colon, W("t"))
    t_colon.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_colon.text = ": "
    elements.append(r_colon)

    return elements


def _make_ref_field(bkmk, ref_type, use_template, section_bkmks, rpr_element):
    """Generate a REF or PAGEREF field."""
    fld = etree.Element(W("fldSimple"))

    if ref_type == "PAGEREF":
        instr = f' PAGEREF {bkmk} \\# "0" \\h '
    else:
        switches = "\\n \\h" if (use_template and bkmk in section_bkmks) else "\\h"
        instr = f" REF {bkmk} {switches} "

    fld.set(W("instr"), instr)

    r_fld = etree.SubElement(fld, W("r"))
    if rpr_element is not None:
        r_fld.append(rpr_element.__copy__())
    else:
        rpr = etree.SubElement(r_fld, W("rPr"))
        etree.SubElement(rpr, W("noProof"))

    t_fld = etree.SubElement(r_fld, W("t"))
    t_fld.text = "1"
    return fld


def inject_universal_fields(xml_str, apply_rtl, use_template, bookmark_id_start):
    """Process CAPMARKER, LBLMARKER, REFMARKER, PAGEREFMARKER, UNNUMMARKER tokens.

    Two passes:
    - Pass 1: Structural modifications (unnumbered sections, section label bookmarks)
    - Pass 2: Unified tokenizer for caption SEQ fields and cross-reference REF fields

    Returns:
        Modified XML string.
    """
    fig_prefix = "איור " if apply_rtl else "Figure "
    tbl_prefix = "טבלה " if apply_rtl else "Table "
    bookmark_id = bookmark_id_start

    root = parse_xml(xml_str)

    section_bkmks = set()
    for t_el in root.iter(W("t")):
        m_lbl = re.search(r'LBLMARKER([A-Za-z0-9_]+)X', t_el.text or "")
        if m_lbl:
            section_bkmks.add(m_lbl.group(1))

    # PASS 1: Structural modifications
    for p_elem in root.iter(W("p")):
        para_text = "".join(t.text or "" for t in p_elem.iter(W("t")))

        if UNNUMMARKER in para_text:
            for t_el in p_elem.iter(W("t")):
                if t_el.text:
                    t_el.text = t_el.text.replace(f" {UNNUMMARKER}", "").replace(UNNUMMARKER, "")
            # Strip Pandoc's explicit <w:rStyle w:val="SectionNumber"/> run and trailing tab run
            children_p = list(p_elem)
            drop_next_tab = False
            for ch in children_p:
                if ch.tag != W("r"):
                    drop_next_tab = False
                    continue
                rpr_ch = ch.find(W("rPr"))
                rst = rpr_ch.find(W("rStyle")) if rpr_ch is not None else None
                if rst is not None and rst.get(W("val")) == "SectionNumber":
                    p_elem.remove(ch)
                    drop_next_tab = True
                    continue
                if drop_next_tab and ch.find(W("tab")) is not None and not "".join((t.text or "") for t in ch.findall(W("t"))):
                    p_elem.remove(ch)
                    drop_next_tab = False
                    continue
                drop_next_tab = False
            if use_template:
                ppr = p_elem.find(W("pPr"))
                if ppr is None:
                    ppr = etree.Element(W("pPr"))
                    p_elem.insert(0, ppr)
                for old_num in ppr.findall(W("numPr")):
                    ppr.remove(old_num)
                num_pr = etree.SubElement(ppr, W("numPr"))
                etree.SubElement(num_pr, W("ilvl")).set(W("val"), "0")
                etree.SubElement(num_pr, W("numId")).set(W("val"), "0")

        lbl_m = re.search(r"LBLMARKER([A-Za-z0-9_]+)X", para_text)
        if lbl_m:
            bkmk = lbl_m.group(1)
            for t_el in p_elem.iter(W("t")):
                if t_el.text:
                    t_el.text = re.sub(r'\s*LBLMARKER' + bkmk + r'X\s*', '', t_el.text)

            b_start = etree.Element(W("bookmarkStart"))
            b_start.set(W("id"), str(bookmark_id))
            b_start.set(W("name"), bkmk)
            b_end = etree.Element(W("bookmarkEnd"))
            b_end.set(W("id"), str(bookmark_id))
            bookmark_id += 1

            if use_template:
                ppr = p_elem.find(W("pPr"))
                insert_pos = (list(p_elem).index(ppr) + 1) if ppr is not None else 0
                p_elem.insert(insert_pos, b_start)
                p_elem.append(b_end)
            else:
                wrapped = False
                for r_el in p_elem.findall(W("r")):
                    for t_el in r_el.findall(W("t")):
                        if t_el.text and re.match(r'^(\s*[\d\.]+)', t_el.text):
                            idx = list(p_elem).index(r_el)
                            p_elem.insert(idx, b_start)
                            p_elem.insert(idx + 2, b_end)
                            wrapped = True
                            break
                    if wrapped:
                        break
                if not wrapped:
                    ppr = p_elem.find(W("pPr"))
                    insert_pos = (list(p_elem).index(ppr) + 1) if ppr is not None else 0
                    p_elem.insert(insert_pos, b_start)
                    p_elem.append(b_end)

    # PASS 1.5: Clean CAPMARKER / UNNUMMARKERX from non-<w:t> XML attributes
    # (Pandoc copies captions into <w:tblCaption w:val="..."/> and <wp:docPr descr="..."/>,
    # and heading slugs into <w:bookmarkStart w:name="...-unnummarkerx"/>)
    cap_attr_re = re.compile(r"(?:CAPMARKERFigure|CAPMARKERTable)[A-Za-z0-9_]+X\s*")
    for tbl_cap in root.iter(W("tblCaption")):
        val = tbl_cap.get(W("val"))
        if val and "CAPMARKER" in val:
            tbl_cap.set(W("val"), cap_attr_re.sub("", val).strip())
    wp_docpr_tag = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
    for doc_pr in root.iter(wp_docpr_tag):
        for attr in ("descr", "name", "title"):
            val = doc_pr.get(attr)
            if val and "CAPMARKER" in val:
                doc_pr.set(attr, cap_attr_re.sub("", val).strip())
    for bm in root.iter(W("bookmarkStart")):
        name = bm.get(W("name"))
        if name and ("unnummarkerx" in name.lower() or "lblmarker" in name.lower()):
            cleaned_nm = re.sub(r"-?unnummarkerx|-?lblmarker[a-z0-9_]+x", "", name, flags=re.IGNORECASE).strip("-")
            bm.set(W("name"), cleaned_nm or f"bkmk_{bm.get(W('id'), '0')}")
    # Safety net: strip any stray UNNUMMARKERX inside math <m:t> runs
    for mt in root.iter(M("t")):
        if mt.text and UNNUMMARKER in mt.text:
            mt.text = mt.text.replace(f" {UNNUMMARKER}", "").replace(UNNUMMARKER, "")

    # PASS 2: The Unified Tokenizer
    marker_pattern = re.compile(
        r"(CAPMARKERFigure|CAPMARKERTable|REFMARKER|PAGEREFMARKER)([A-Za-z0-9_]+)X"
    )

    for p_elem in root.iter(W("p")):
        i = 0
        while i < len(p_elem):
            child = p_elem[i]
            if child.tag != W("r"):
                i += 1
                continue

            has_marker = False
            for t in child.findall(W("t")):
                if t.text and marker_pattern.search(t.text):
                    has_marker = True
                    break

            if not has_marker:
                i += 1
                continue

            rpr = child.find(W("rPr"))
            new_elements = []

            for sub_el in child:
                if sub_el.tag != W("t") or not sub_el.text:
                    new_r = etree.Element(W("r"))
                    if rpr is not None:
                        new_r.append(rpr.__copy__())
                    new_r.append(sub_el.__copy__())
                    new_elements.append(new_r)
                    continue

                text = sub_el.text
                if not marker_pattern.search(text):
                    new_r = etree.Element(W("r"))
                    if rpr is not None:
                        new_r.append(rpr.__copy__())
                    new_t = etree.SubElement(new_r, W("t"))
                    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    new_t.text = text
                    new_elements.append(new_r)
                    continue

                last_idx = 0
                for m in marker_pattern.finditer(text):
                    if m.start() > last_idx:
                        new_r = etree.Element(W("r"))
                        if rpr is not None:
                            new_r.append(rpr.__copy__())
                        new_t = etree.SubElement(new_r, W("t"))
                        new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                        new_t.text = text[last_idx:m.start()]
                        new_elements.append(new_r)

                    m_type, bkmk = m.group(1), m.group(2)

                    if m_type == "CAPMARKERFigure":
                        new_elements.extend(
                            _make_seq_field("Figure", fig_prefix, bkmk, bookmark_id, apply_rtl, rpr))
                        bookmark_id += 1
                    elif m_type == "CAPMARKERTable":
                        new_elements.extend(
                            _make_seq_field("Table", tbl_prefix, bkmk, bookmark_id, apply_rtl, rpr))
                        bookmark_id += 1
                    elif m_type == "REFMARKER":
                        new_elements.append(
                            _make_ref_field(bkmk, "REF", use_template, section_bkmks, rpr))
                    elif m_type == "PAGEREFMARKER":
                        new_elements.append(
                            _make_ref_field(bkmk, "PAGEREF", use_template, section_bkmks, rpr))

                    last_idx = m.end()

                if last_idx < len(text):
                    new_r = etree.Element(W("r"))
                    if rpr is not None:
                        new_r.append(rpr.__copy__())
                    new_t = etree.SubElement(new_r, W("t"))
                    new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    new_t.text = text[last_idx:]
                    new_elements.append(new_r)

            p_elem.remove(child)
            for el in reversed(new_elements):
                p_elem.insert(i, el)

            i += len(new_elements)

    return serialize_xml(root).decode("utf-8")


# ---------------------------------------------------------------------------
# Style and layout patches
# ---------------------------------------------------------------------------

def center_figure_styles(styles_xml_str):
    """Add jc=center to the Figure, CaptionedFigure, ImageCaption, and Caption paragraph styles."""
    root = parse_xml(styles_xml_str)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    for style_id in ("Figure", "CaptionedFigure", "ImageCaption", "Caption"):
        matches = root.xpath(f'//w:style[@w:styleId="{style_id}"]', namespaces=ns)
        for style_el in matches:
            ppr = style_el.find(W("pPr"))
            if ppr is None:
                ppr = etree.Element(W("pPr"))
                style_el.append(ppr)
            for old_jc in ppr.findall(W("jc")):
                ppr.remove(old_jc)
            jc = etree.Element(W("jc"))
            jc.set(W("val"), "center")
            ppr.insert(0, jc)
    return serialize_xml(root).decode("utf-8")


def fix_toc_styles(styles_xml_str, apply_rtl):
    """Ensure TOCHeading is unnumbered and TOC1..TOC3 styles render RTL in Hebrew docs.

    Respects OOXML strict <w:pPr> child order: numPr -> bidi -> spacing -> ind -> outlineLvl.
    """
    root = parse_xml(styles_xml_str)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    def _set_ppr_ordered(ppr_el, *, num_zero=False, bidi=False, spacing=None, ind=None, outline_lvl=None):
        managed = {W("numPr"), W("bidi"), W("spacing"), W("ind"), W("outlineLvl")}
        extras = [ch for ch in list(ppr_el) if ch.tag not in managed]
        ppr_el.clear()
        if num_zero:
            num_pr = etree.SubElement(ppr_el, W("numPr"))
            etree.SubElement(num_pr, W("ilvl"), {W("val"): "0"})
            etree.SubElement(num_pr, W("numId"), {W("val"): "0"})
        if bidi:
            etree.SubElement(ppr_el, W("bidi"))
        if spacing is not None:
            etree.SubElement(ppr_el, W("spacing"), spacing)
        if ind is not None:
            etree.SubElement(ppr_el, W("ind"), ind)
        for ex in extras:
            ppr_el.append(ex)
        if outline_lvl is not None:
            etree.SubElement(ppr_el, W("outlineLvl"), {W("val"): str(outline_lvl)})

    # 1. TOCHeading: suppress numbering (even though basedOn=Heading1) and exclude from outline
    for st in root.xpath('//w:style[@w:styleId="TOCHeading"]', namespaces=ns):
        ppr = st.find(W("pPr"))
        if ppr is None:
            ppr = etree.Element(W("pPr"))
            st.append(ppr)
        _set_ppr_ordered(ppr, num_zero=True, bidi=apply_rtl, outline_lvl=9)
        if apply_rtl:
            rpr = st.find(W("rPr"))
            if rpr is None:
                rpr = etree.Element(W("rPr"))
                st.append(rpr)
            if rpr.find(W("rtl")) is None:
                etree.SubElement(rpr, W("rtl"))

    # 2. TOC1..TOC3: create if absent and enforce RTL direction & indent when apply_rtl=True
    for lvl in (1, 2, 3):
        sid = f"TOC{lvl}"
        matches = root.xpath(f'//w:style[@w:styleId="{sid}"]', namespaces=ns)
        if matches:
            st = matches[0]
        else:
            st = etree.SubElement(root, W("style"), {W("type"): "paragraph", W("styleId"): sid})
            etree.SubElement(st, W("name"), {W("val"): f"toc {lvl}"})
            etree.SubElement(st, W("basedOn"), {W("val"): "Normal"})
            etree.SubElement(st, W("next"), {W("val"): "Normal"})

        ppr = st.find(W("pPr"))
        if ppr is None:
            ppr = etree.Element(W("pPr"))
            st.append(ppr)
        _set_ppr_ordered(
            ppr,
            bidi=apply_rtl,
            spacing={W("before"): "40", W("after"): "40"},
            ind={W("left"): "0", W("right"): str((lvl - 1) * 220)} if apply_rtl else None,
        )
        if apply_rtl:
            rpr = st.find(W("rPr"))
            if rpr is None:
                rpr = etree.Element(W("rPr"))
                st.append(rpr)
            if rpr.find(W("rtl")) is None:
                etree.SubElement(rpr, W("rtl"))

    return serialize_xml(root).decode("utf-8")


def fix_rtl_math_border_boxes(xml_str, apply_rtl=True):
    """Replace Word OMML <m:borderBox> containing Hebrew text with a bordered 1x1 table.

    Word's OMML layout engine overflows <m:borderBox> height when it wraps Hebrew runs,
    drawing a solid black vertical bar across the page. Unwrapping <m:borderBox> into a
    1x1 single-border table preserves the exact visual box cleanly.
    """
    if "borderBox" not in xml_str:
        return xml_str
    root = parse_xml(xml_str)
    body = root.find(W("body"))
    if body is None:
        return xml_str

    hebrew_re = re.compile(r"[\u0590-\u05FF]")
    changed = False

    for child in list(body):
        if child.tag != W("p"):
            continue
        bboxes = list(child.iter(M("borderBox")))
        if not bboxes:
            continue
        # Only rewrite if this paragraph's borderBox contains Hebrew characters
        has_heb = any(
            hebrew_re.search(t.text or "")
            for bb in bboxes
            for t in bb.iter(M("t"))
        )
        if not has_heb:
            continue

        # Unwrap <m:borderBox><m:e>...</m:e></m:borderBox>
        for bb in bboxes:
            parent = bb.getparent()
            if parent is None:
                continue
            idx = list(parent).index(bb)
            e_el = bb.find(M("e"))
            if e_el is not None:
                for sub in reversed(list(e_el)):
                    e_el.remove(sub)
                    parent.insert(idx, sub)
            parent.remove(bb)

        # Ensure paragraph is centered inside the box cell
        ppr = child.find(W("pPr"))
        if ppr is None:
            ppr = etree.Element(W("pPr"))
            child.insert(0, ppr)
        for old_jc in ppr.findall(W("jc")):
            ppr.remove(old_jc)
        etree.SubElement(ppr, W("jc"), {W("val"): "center"})

        # Build 1x1 centered bordered table around this paragraph
        tbl = etree.Element(W("tbl"))
        tblPr = etree.SubElement(tbl, W("tblPr"))
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "0", W("type"): "auto"})
        tblBorders = etree.SubElement(tblPr, W("tblBorders"))
        for side in ("top", "left", "bottom", "right"):
            etree.SubElement(tblBorders, W(side), {W("val"): "single", W("sz"): "6", W("space"): "0", W("color"): "000000"})
        for side in ("insideH", "insideV"):
            etree.SubElement(tblBorders, W(side), {W("val"): "none"})
        tcMar = etree.SubElement(tblPr, W("tblCellMar"))
        for side, val in (("top", "60"), ("bottom", "60"), ("left", "140"), ("right", "140")):
            etree.SubElement(tcMar, W(side), {W("w"): val, W("type"): "dxa"})
        if apply_rtl:
            etree.SubElement(tblPr, W("bidiVisual"))

        tr = etree.SubElement(tbl, W("tr"))
        tc = etree.SubElement(tr, W("tc"))
        tcPr = etree.SubElement(tc, W("tcPr"))
        etree.SubElement(tcPr, W("tcW"), {W("w"): "0", W("type"): "auto"})

        b_idx = list(body).index(child)
        body.remove(child)
        tc.append(child)
        body.insert(b_idx, tbl)
        changed = True

    if not changed:
        return xml_str
    return serialize_xml(root).decode("utf-8")


def center_tables(xml_str, apply_rtl):
    """Center all tables and set RTL visual direction for Hebrew documents."""
    root = parse_xml(xml_str)
    for tbl_pr in root.iter(W("tblPr")):
        for tag in (W("jc"), W("bidiVisual")):
            for old in tbl_pr.findall(tag):
                tbl_pr.remove(old)
        jc = etree.Element(W("jc"))
        jc.set(W("val"), "center")
        tbl_pr.append(jc)
        if apply_rtl:
            tbl_pr.append(etree.Element(W("bidiVisual")))
    return serialize_xml(root).decode("utf-8")


def center_standalone_images(xml_str):
    """Center paragraphs that contain only an image (no text)."""
    root = parse_xml(xml_str)
    for p_elem in root.iter(W("p")):
        if p_elem.find(".//" + W("drawing")) is not None:
            text = "".join((t.text or "") for t in p_elem.iter(W("t"))).strip()
            if not text:
                ppr = p_elem.find(W("pPr"))
                if ppr is None:
                    ppr = etree.Element(W("pPr"))
                    p_elem.insert(0, ppr)
                for old_jc in ppr.findall(W("jc")):
                    ppr.remove(old_jc)
                jc = etree.Element(W("jc"))
                jc.set(W("val"), "center")
                ppr.append(jc)
    return serialize_xml(root).decode("utf-8")


def fix_abstract_title(xml_str, apply_rtl):
    """Replace the AbstractTitle paragraph text with the Hebrew word."""
    if not apply_rtl:
        return xml_str

    title_word = "\u05ea\u05e7\u05e6\u05d9\u05e8"
    root = parse_xml(xml_str)

    for p_elem in root.iter(W("p")):
        ppr = p_elem.find(W("pPr"))
        if ppr is None:
            continue
        pstyle = ppr.find(W("pStyle"))
        if pstyle is None or pstyle.get(W("val")) != "AbstractTitle":
            continue
        runs = p_elem.findall(W("r"))
        for i, r_el in enumerate(runs):
            rpr = r_el.find(W("rPr"))
            if rpr is None:
                rpr = etree.Element(W("rPr"))
                r_el.insert(0, rpr)
            if rpr.find(W("rtl")) is None:
                etree.SubElement(rpr, W("rtl"))
            for t_el in r_el.findall(W("t")):
                t_el.text = title_word if i == 0 else ""

    return serialize_xml(root).decode("utf-8")


def set_docx_margins(xml_str, margins):
    """Inject custom page margins into the document's section properties."""
    if not any(margins.values()):
        return xml_str
    top = margins["top"] or 1440
    bottom = margins["bottom"] or 1440
    left = margins["left"] or 1440
    right = margins["right"] or 1440

    root = parse_xml(xml_str)
    for sect_pr in root.iter(W("sectPr")):
        for old in sect_pr.findall(W("pgMar")):
            sect_pr.remove(old)
        pg_mar = etree.Element(W("pgMar"))
        pg_mar.set(W("top"), str(top))
        pg_mar.set(W("right"), str(right))
        pg_mar.set(W("bottom"), str(bottom))
        pg_mar.set(W("left"), str(left))
        pg_mar.set(W("header"), "720")
        pg_mar.set(W("footer"), "720")
        pg_mar.set(W("gutter"), "0")
        sect_pr.append(pg_mar)
    return serialize_xml(root).decode("utf-8")


# ---------------------------------------------------------------------------
# Text color injection (safe lxml-based, supports single & multi-run spans)
# ---------------------------------------------------------------------------

def _set_run_color(r_elem, hex_color):
    """Set <w:color w:val="HEX"/> inside a <w:r> element's <w:rPr>."""
    rpr = r_elem.find(W("rPr"))
    if rpr is None:
        rpr = etree.Element(W("rPr"))
        r_elem.insert(0, rpr)
    for old_col in rpr.findall(W("color")):
        rpr.remove(old_col)
    col = etree.SubElement(rpr, W("color"))
    col.set(W("val"), hex_color)


def _clone_run_with_text(r_elem, text, hex_color=None):
    """Create a new <w:r> copying <w:rPr> from `r_elem`, with the given text and optional color."""
    new_r = etree.Element(W("r"))
    rpr = r_elem.find(W("rPr"))
    if rpr is not None:
        new_r.append(rpr.__copy__())
    if hex_color:
        _set_run_color(new_r, hex_color)
    t_el = etree.SubElement(new_r, W("t"))
    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_el.text = text
    return new_r


def colorize_within_runs(xml, text, hex_color):
    """Safely apply hex_color to occurrences of `text` inside <w:p> runs via lxml.

    Handles both single-run matches and spans split across multiple adjacent <w:r> runs.
    """
    if not text or not text.strip():
        return xml

    # Support either full XML document or XML fragment (e.g. unit test passing a bare <w:r>)
    is_fragment = not xml.lstrip().startswith("<?xml") and "<w:document" not in xml[:200]
    if is_fragment:
        wrapped = (
            '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            + xml
            + "</w:p>"
        )
        root = parse_xml(wrapped)
        paras = [root]
    else:
        root = parse_xml(xml)
        paras = list(root.iter(W("p")))

    for p_elem in paras:
        # Build flat list of (run_elem, text_str) for direct <w:r> children containing <w:t>
        runs = []
        for child in list(p_elem):
            if child.tag == W("r") and child.find(W("t")) is not None and child.find(W("drawing")) is None:
                r_text = "".join((t.text or "") for t in child.findall(W("t")))
                if r_text:
                    runs.append((child, r_text))
        if not runs:
            continue

        full_text = "".join(rt for _, rt in runs)
        match_start = full_text.find(text)
        if match_start == -1:
            continue
        match_end = match_start + len(text)

        # Walk runs and split any run overlapping [match_start, match_end)
        pos = 0
        for r_elem, r_text in runs:
            r_start = pos
            r_end = pos + len(r_text)
            pos = r_end

            if r_end <= match_start or r_start >= match_end:
                continue

            local_s = max(0, match_start - r_start)
            local_e = min(len(r_text), match_end - r_start)

            if local_s == 0 and local_e == len(r_text):
                _set_run_color(r_elem, hex_color)
            else:
                parent = r_elem.getparent()
                idx = list(parent).index(r_elem)
                new_runs = []
                if local_s > 0:
                    new_runs.append(_clone_run_with_text(r_elem, r_text[:local_s]))
                new_runs.append(_clone_run_with_text(r_elem, r_text[local_s:local_e], hex_color=hex_color))
                if local_e < len(r_text):
                    new_runs.append(_clone_run_with_text(r_elem, r_text[local_e:]))
                parent.remove(r_elem)
                for nr in reversed(new_runs):
                    parent.insert(idx, nr)

    if is_fragment:
        return "".join(etree.tostring(ch, encoding="unicode") for ch in root)
    return serialize_xml(root).decode("utf-8")


def inject_text_colors(xml, spans):
    for color_name, text in spans:
        hex_color = COLORS.get(color_name.lower())
        if not hex_color:
            if re.match(r"^[0-9A-Fa-f]{6}$", color_name):
                hex_color = color_name.upper()
            else:
                print(f"  Warning: unknown color '{color_name}', skipping.")
                continue
        xml = colorize_within_runs(xml, text, hex_color)
    return xml


# ---------------------------------------------------------------------------
# Style sync and cleanup
# ---------------------------------------------------------------------------

def sync_complex_script_styles(styles_xml_str):
    """Mirror Latin font/size/weight to Complex Scripts (Hebrew) in all style rPr elements.

    Forcefully overwrites incorrect fallbacks and deletes interfering cstheme attributes.
    """
    root = parse_xml(styles_xml_str)

    for rpr in root.iter(W("rPr")):
        # 1. Sync Font Family
        rfonts = rpr.find(W("rFonts"))
        if rfonts is not None:
            ascii_font = rfonts.get(W("ascii")) or rfonts.get(W("hAnsi"))
            if ascii_font:
                rfonts.set(W("cs"), ascii_font)
                if W("cstheme") in rfonts.attrib:
                    del rfonts.attrib[W("cstheme")]

        # 2. Sync Font Size
        sz = rpr.find(W("sz"))
        if sz is not None:
            val = sz.get(W("val"))
            if val is not None:
                szCs = rpr.find(W("szCs"))
                if szCs is None:
                    szCs = etree.SubElement(rpr, W("szCs"))
                szCs.set(W("val"), val)

        # 3. Sync Bold
        b = rpr.find(W("b"))
        if b is not None:
            val = b.get(W("val")) or "1"
            bCs = rpr.find(W("bCs"))
            if bCs is None:
                bCs = etree.SubElement(rpr, W("bCs"))
            bCs.set(W("val"), val)

        # 4. Sync Italic
        i_el = rpr.find(W("i"))
        if i_el is not None:
            val = i_el.get(W("val")) or "1"
            iCs = rpr.find(W("iCs"))
            if iCs is None:
                iCs = etree.SubElement(rpr, W("iCs"))
            iCs.set(W("val"), val)

    return serialize_xml(root).decode("utf-8")


def enable_update_fields_on_open(settings_xml_str):
    """Ensure Word evaluates and refreshes all fields (SEQ, REF, PAGEREF, TOC) when the document is opened."""
    root = parse_xml(settings_xml_str)
    if root.find(W("updateFields")) is None:
        etree.SubElement(root, W("updateFields"), {W("val"): "true"})
    return serialize_xml(root).decode("utf-8")


def clean_pandoc_direct_formatting(xml_str):
    """Strip Pandoc's hardcoded fonts/sizes from runs so template styles win."""
    root = parse_xml(xml_str)
    for rpr in root.iter(W("rPr")):
        if rpr.find(W("rStyle")) is not None:
            continue
        for tag in (W("rFonts"), W("sz"), W("szCs")):
            el = rpr.find(tag)
            if el is not None:
                rpr.remove(el)
    return serialize_xml(root).decode("utf-8")


# ---------------------------------------------------------------------------
# Inline Table of Contents & Adjacent-Table Spacer
# ---------------------------------------------------------------------------

def _make_toc_sdt(apply_rtl: bool) -> etree._Element:
    """Build an OOXML <w:sdt> Table of Contents block at the exact document position."""
    sdt = etree.Element(W("sdt"))
    sdt_pr = etree.SubElement(sdt, W("sdtPr"))
    dp = etree.SubElement(sdt_pr, W("docPartObj"))
    etree.SubElement(dp, W("docPartGallery"), {W("val"): "Table of Contents"})
    etree.SubElement(dp, W("docPartUnique"))

    content = etree.SubElement(sdt, W("sdtContent"))

    # 1. TOC Heading (unnumbered & excluded from outline)
    p_hdr = etree.SubElement(content, W("p"))
    ppr_hdr = etree.SubElement(p_hdr, W("pPr"))
    etree.SubElement(ppr_hdr, W("pStyle"), {W("val"): "TOCHeading"})
    num_pr = etree.SubElement(ppr_hdr, W("numPr"))
    etree.SubElement(num_pr, W("ilvl"), {W("val"): "0"})
    etree.SubElement(num_pr, W("numId"), {W("val"): "0"})
    etree.SubElement(ppr_hdr, W("outlineLvl"), {W("val"): "9"})
    if apply_rtl:
        etree.SubElement(ppr_hdr, W("bidi"))
    r_hdr = etree.SubElement(p_hdr, W("r"))
    if apply_rtl:
        rpr_h = etree.SubElement(r_hdr, W("rPr"))
        etree.SubElement(rpr_h, W("rtl"))
    t_hdr = etree.SubElement(r_hdr, W("t"))
    t_hdr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_hdr.text = "תוכן עניינים" if apply_rtl else "Table of Contents"

    # 2. TOC Field paragraph
    p_fld = etree.SubElement(content, W("p"))
    if apply_rtl:
        ppr_fld = etree.SubElement(p_fld, W("pPr"))
        etree.SubElement(ppr_fld, W("bidi"))

    def _add_fld_char(ftype, dirty=False):
        r = etree.SubElement(p_fld, W("r"))
        attrs = {W("fldCharType"): ftype}
        if dirty:
            attrs[W("dirty")] = "true"
        etree.SubElement(r, W("fldChar"), attrs)

    _add_fld_char("begin", dirty=True)
    r_instr = etree.SubElement(p_fld, W("r"))
    instr_el = etree.SubElement(r_instr, W("instrText"))
    instr_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr_el.text = ' TOC \\o "1-3" \\h \\z \\u '
    _add_fld_char("separate")
    _add_fld_char("end")

    return sdt


def inject_inline_toc(xml_str: str, apply_rtl: bool) -> str:
    """Replace TOCMARKERX paragraph with a native Word TOC <w:sdt> at its exact position."""
    if TOCMARKER not in xml_str:
        return xml_str
    root = parse_xml(xml_str)
    body = root.find(W("body"))
    if body is None:
        return xml_str
    for child in list(body):
        if child.tag == W("p"):
            txt = "".join((t.text or "") for t in child.iter(W("t"))).strip()
            if TOCMARKER in txt:
                idx = list(body).index(child)
                body.remove(child)
                body.insert(idx, _make_toc_sdt(apply_rtl))
    return serialize_xml(root).decode("utf-8")


def _make_spacer_para() -> etree._Element:
    p = etree.Element(W("p"))
    ppr = etree.SubElement(p, W("pPr"))
    etree.SubElement(ppr, W("spacing"), {W("before"): "40", W("after"): "40", W("line"): "120", W("lineRule"): "exact"})
    return p


def separate_adjacent_tables(xml_str: str) -> str:
    """Insert a compact spacer <w:p> between any two directly adjacent <w:tbl> elements
    so Microsoft Word never merges consecutive QBoxes, Rubrics, or Review callout boxes.
    """
    root = parse_xml(xml_str)
    body = root.find(W("body"))
    if body is None:
        return xml_str

    children = list(body)
    out = []
    for i, el in enumerate(children):
        out.append(el)
        if el.tag == W("tbl") and i + 1 < len(children) and children[i + 1].tag == W("tbl"):
            out.append(_make_spacer_para())

    if len(out) != len(children):
        body.clear()
        for el in out:
            body.append(el)
    return serialize_xml(root).decode("utf-8")


# ---------------------------------------------------------------------------
# Olympiad Style Page Headers & Footers (word/header1.xml & word/footer1.xml)
# ---------------------------------------------------------------------------

def _add_page_field_runs(p_elem, rpr_template=None):
    """Append a native Word PAGE field to `p_elem`."""
    def _mk_rpr():
        return rpr_template.__copy__() if rpr_template is not None else etree.Element(W("rPr"))

    for ftype in ("begin", "separate", "end"):
        if ftype == "separate":
            r_instr = etree.SubElement(p_elem, W("r"))
            r_instr.append(_mk_rpr())
            instr = etree.SubElement(r_instr, W("instrText"))
            instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            instr.text = " PAGE "
        r_fc = etree.SubElement(p_elem, W("r"))
        r_fc.append(_mk_rpr())
        etree.SubElement(r_fc, W("fldChar"), {W("fldCharType"): ftype})
        if ftype == "separate":
            r_val = etree.SubElement(p_elem, W("r"))
            r_val.append(_mk_rpr())
            t_val = etree.SubElement(r_val, W("t"))
            t_val.text = "1"


def _compute_header_body_width(margins: dict | None) -> int:
    """Compute printable body width in twips (A4 = 11906 twips minus left/right margins)."""
    m = margins or {}
    left_m = m.get("left") or 1134
    right_m = m.get("right") or 1134
    return max(6000, 11906 - left_m - right_m)


def _append_trailing_header_para(hdr_el):
    """Append a zero-height trailing <w:p> after a header table so Word never synthesizes one."""
    p_end = etree.SubElement(hdr_el, W("p"))
    ppr = etree.SubElement(p_end, W("pPr"))
    etree.SubElement(ppr, W("spacing"), {W("before"): "0", W("after"): "0", W("line"): "20", W("lineRule"): "exact"})
    rpr = etree.SubElement(ppr, W("rPr"))
    etree.SubElement(rpr, W("sz"), {W("val"): "2"})
    etree.SubElement(rpr, W("szCs"), {W("val"): "2"})


def build_ipho_header_xml(meta: dict, apply_rtl: bool = True, margins: dict | None = None) -> bytes:
    """Build word/header1.xml matching ipho_olympiad_style.sty's 2-block header + 1.5pt rule."""
    body_w = _compute_header_body_width(margins)
    c1_w = int(body_w * 0.35)
    c2_w = body_w - c1_w

    hdr = etree.Element(W("hdr"), nsmap={"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
    tbl = etree.SubElement(hdr, W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblW"), {W("w"): str(body_w), W("type"): "dxa"})
    etree.SubElement(tblPr, W("tblLayout"), {W("type"): "fixed"})
    tblBorders = etree.SubElement(tblPr, W("tblBorders"))
    for side in ("top", "left", "right", "insideH", "insideV"):
        etree.SubElement(tblBorders, W(side), {W("val"): "none"})
    etree.SubElement(tblBorders, W("bottom"), {W("val"): "single", W("sz"): "12", W("space"): "0", W("color"): "000000"})
    tblCellMar = etree.SubElement(tblPr, W("tblCellMar"))
    for side, val in (("top", "0"), ("left", "0"), ("bottom", "40"), ("right", "0")):
        etree.SubElement(tblCellMar, W(side), {W("w"): val, W("type"): "dxa"})
    if apply_rtl:
        etree.SubElement(tblPr, W("bidiVisual"))

    tblGrid = etree.SubElement(tbl, W("tblGrid"))
    etree.SubElement(tblGrid, W("gridCol"), {W("w"): str(c1_w)})
    etree.SubElement(tblGrid, W("gridCol"), {W("w"): str(c2_w)})

    tr = etree.SubElement(tbl, W("tr"))

    # Logical Cell 1 (renders RIGHT in Hebrew RTL, LEFT in English LTR): Q1-<PAGE> + languagever
    tc1 = etree.SubElement(tr, W("tc"))
    tcPr1 = etree.SubElement(tc1, W("tcPr"))
    etree.SubElement(tcPr1, W("tcW"), {W("w"): str(c1_w), W("type"): "dxa"})
    etree.SubElement(tcPr1, W("vAlign"), {W("val"): "bottom"})

    p1a = etree.SubElement(tc1, W("p"))
    pPr1a = etree.SubElement(p1a, W("pPr"))
    etree.SubElement(pPr1a, W("jc"), {W("val"): "right" if apply_rtl else "left"})
    etree.SubElement(pPr1a, W("spacing"), {W("before"): "0", W("after"): "20"})
    rpr_big = etree.Element(W("rPr"))
    etree.SubElement(rpr_big, W("b"))
    etree.SubElement(rpr_big, W("bCs"))
    etree.SubElement(rpr_big, W("sz"), {W("val"): "52"})    # 26pt
    etree.SubElement(rpr_big, W("szCs"), {W("val"): "52"})
    etree.SubElement(rpr_big, W("rtl"), {W("val"): "0"})
    r_q = etree.SubElement(p1a, W("r"))
    r_q.append(rpr_big.__copy__())
    t_q = etree.SubElement(r_q, W("t"))
    t_q.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_q.text = f"{meta.get('qprefix', 'Q')}{meta.get('qnumber', '1')}-"
    _add_page_field_runs(p1a, rpr_big)

    p1b = etree.SubElement(tc1, W("p"))
    pPr1b = etree.SubElement(p1b, W("pPr"))
    if apply_rtl:
        etree.SubElement(pPr1b, W("bidi"))
    # Under <w:bidi/> in Word, jc="left" is visual RIGHT (paragraph start)
    etree.SubElement(pPr1b, W("jc"), {W("val"): "left"})
    etree.SubElement(pPr1b, W("spacing"), {W("before"): "0", W("after"): "40"})
    r_lang = etree.SubElement(p1b, W("r"))
    rPr_lang = etree.SubElement(r_lang, W("rPr"))
    if apply_rtl:
        etree.SubElement(rPr_lang, W("rtl"))
    etree.SubElement(rPr_lang, W("sz"), {W("val"): "20"})
    etree.SubElement(rPr_lang, W("szCs"), {W("val"): "20"})
    etree.SubElement(r_lang, W("t")).text = meta.get("languagever", "עברית" if apply_rtl else "English")

    # Logical Cell 2 (renders LEFT in Hebrew RTL, RIGHT in English LTR): examtype + olympiadname
    tc2 = etree.SubElement(tr, W("tc"))
    tcPr2 = etree.SubElement(tc2, W("tcPr"))
    etree.SubElement(tcPr2, W("tcW"), {W("w"): str(c2_w), W("type"): "dxa"})
    etree.SubElement(tcPr2, W("vAlign"), {W("val"): "bottom"})

    p2a = etree.SubElement(tc2, W("p"))
    pPr2a = etree.SubElement(p2a, W("pPr"))
    if apply_rtl:
        etree.SubElement(pPr2a, W("bidi"))
    # Under <w:bidi/>, jc="right" aligns to visual LEFT (end of RTL line)
    etree.SubElement(pPr2a, W("jc"), {W("val"): "right"})
    etree.SubElement(pPr2a, W("spacing"), {W("before"): "0", W("after"): "20"})
    r_et = etree.SubElement(p2a, W("r"))
    rPr_et = etree.SubElement(r_et, W("rPr"))
    etree.SubElement(rPr_et, W("b"))
    etree.SubElement(rPr_et, W("bCs"))
    if apply_rtl:
        etree.SubElement(rPr_et, W("rtl"))
    etree.SubElement(rPr_et, W("sz"), {W("val"): "36"})   # 18pt
    etree.SubElement(rPr_et, W("szCs"), {W("val"): "36"})
    etree.SubElement(r_et, W("t")).text = meta.get("examtype", "תאוריה" if apply_rtl else "Theory")

    p2b = etree.SubElement(tc2, W("p"))
    pPr2b = etree.SubElement(p2b, W("pPr"))
    if apply_rtl:
        etree.SubElement(pPr2b, W("bidi"))
    etree.SubElement(pPr2b, W("jc"), {W("val"): "right"})
    etree.SubElement(pPr2b, W("spacing"), {W("before"): "0", W("after"): "40"})
    r_org = etree.SubElement(p2b, W("r"))
    rPr_org = etree.SubElement(r_org, W("rPr"))
    etree.SubElement(rPr_org, W("b"))
    etree.SubElement(rPr_org, W("bCs"))
    if apply_rtl:
        etree.SubElement(rPr_org, W("rtl"))
    etree.SubElement(rPr_org, W("sz"), {W("val"): "24"})  # 12pt
    etree.SubElement(rPr_org, W("szCs"), {W("val"): "24"})
    etree.SubElement(r_org, W("t")).text = meta.get("olympiadname", "האולימפיאדה הישראלית לפיזיקה" if apply_rtl else "Israeli Physics Olympiad")

    _append_trailing_header_para(hdr)
    return serialize_xml(hdr)


def build_review_header_xml(meta: dict, apply_rtl: bool = False, margins: dict | None = None) -> bytes:
    """Build word/header1.xml matching olympiad_review.sty's 2-sided gray header + 0.4pt rule."""
    body_w = _compute_header_body_width(margins)
    c1_w = body_w // 2
    c2_w = body_w - c1_w

    hdr = etree.Element(W("hdr"), nsmap={"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
    tbl = etree.SubElement(hdr, W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblW"), {W("w"): str(body_w), W("type"): "dxa"})
    etree.SubElement(tblPr, W("tblLayout"), {W("type"): "fixed"})
    tblBorders = etree.SubElement(tblPr, W("tblBorders"))
    for side in ("top", "left", "right", "insideH", "insideV"):
        etree.SubElement(tblBorders, W(side), {W("val"): "none"})
    etree.SubElement(tblBorders, W("bottom"), {W("val"): "single", W("sz"): "4", W("space"): "0", W("color"): "5A6678"})
    tblCellMar = etree.SubElement(tblPr, W("tblCellMar"))
    for side, val in (("top", "0"), ("left", "0"), ("bottom", "40"), ("right", "0")):
        etree.SubElement(tblCellMar, W(side), {W("w"): val, W("type"): "dxa"})
    if apply_rtl:
        etree.SubElement(tblPr, W("bidiVisual"))

    tblGrid = etree.SubElement(tbl, W("tblGrid"))
    etree.SubElement(tblGrid, W("gridCol"), {W("w"): str(c1_w)})
    etree.SubElement(tblGrid, W("gridCol"), {W("w"): str(c2_w)})

    tr = etree.SubElement(tbl, W("tr"))

    def _add_hdr_cell(text_val: str, align: str, col_w: int):
        tc = etree.SubElement(tr, W("tc"))
        tcPr = etree.SubElement(tc, W("tcPr"))
        etree.SubElement(tcPr, W("tcW"), {W("w"): str(col_w), W("type"): "dxa"})
        p = etree.SubElement(tc, W("p"))
        pPr = etree.SubElement(p, W("pPr"))
        if apply_rtl:
            etree.SubElement(pPr, W("bidi"))
        etree.SubElement(pPr, W("jc"), {W("val"): align})
        etree.SubElement(pPr, W("spacing"), {W("before"): "0", W("after"): "20"})
        r = etree.SubElement(p, W("r"))
        rPr = etree.SubElement(r, W("rPr"))
        if apply_rtl:
            etree.SubElement(rPr, W("rtl"))
        etree.SubElement(rPr, W("color"), {W("val"): "5A6678"})
        etree.SubElement(rPr, W("sz"), {W("val"): "18"})   # 9pt
        etree.SubElement(rPr, W("szCs"), {W("val"): "18"})
        etree.SubElement(r, W("t")).text = text_val

    if apply_rtl:
        # In Hebrew Review, LaTeX places title on visual RIGHT and org on visual LEFT.
        # Under <w:bidiVisual/> + <w:bidi/>: cell 1 renders RIGHT (jc="left" = visual RIGHT),
        # cell 2 renders LEFT (jc="right" = visual LEFT).
        _add_hdr_cell(meta.get("title", "סקירה בפיזיקה"), "left", c1_w)
        _add_hdr_cell(meta.get("org", "משלחת ישראל לאולימפיאדה בפיזיקה"), "right", c2_w)
    else:
        _add_hdr_cell(meta.get("org", "Israeli Physics Olympiad"), "left", c1_w)
        _add_hdr_cell(meta.get("title", "Physics Review"), "right", c2_w)

    _append_trailing_header_para(hdr)
    return serialize_xml(hdr)


def build_review_footer_xml() -> bytes:
    """Build centered page-number footer for olympiad_review.sty."""
    ftr = etree.Element(W("ftr"), nsmap={"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
    p = etree.SubElement(ftr, W("p"))
    pPr = etree.SubElement(p, W("pPr"))
    etree.SubElement(pPr, W("jc"), {W("val"): "center"})
    rpr = etree.Element(W("rPr"))
    etree.SubElement(rpr, W("sz"), {W("val"): "18"})
    etree.SubElement(rpr, W("szCs"), {W("val"): "18"})
    _add_page_field_runs(p, rpr)
    return serialize_xml(ftr)


def _register_header_footer_in_doc_xml(doc_xml_str: str, hdr_rid: Optional[str], ftr_rid: Optional[str]) -> str:
    """Attach headerReference / footerReference to <w:sectPr> in word/document.xml."""
    root = parse_xml(doc_xml_str)
    r_id_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    for sect_pr in root.iter(W("sectPr")):
        if hdr_rid:
            for old in sect_pr.findall(W("headerReference")):
                if old.get(W("type")) == "default":
                    sect_pr.remove(old)
            href = etree.Element(W("headerReference"))
            href.set(W("type"), "default")
            href.set(r_id_attr, hdr_rid)
            sect_pr.insert(0, href)
        if ftr_rid:
            for old in sect_pr.findall(W("footerReference")):
                if old.get(W("type")) == "default":
                    sect_pr.remove(old)
            fref = etree.Element(W("footerReference"))
            fref.set(W("type"), "default")
            fref.set(r_id_attr, ftr_rid)
            sect_pr.insert(1 if hdr_rid else 0, fref)
    return serialize_xml(root).decode("utf-8")


def _update_rels_and_content_types(rels_bytes: bytes, ct_bytes: bytes,
                                    add_header: bool, add_footer: bool):
    """Add header1.xml / footer1.xml relationships and content-type overrides cleanly."""
    rels_root = etree.fromstring(rels_bytes)
    rel_ns = rels_root.tag.split("}")[0].strip("{")
    existing_ids = {el.get("Id") for el in rels_root}
    existing_targets = {el.get("Target"): el.get("Id") for el in rels_root}

    def _next_rid():
        idx = 1
        while f"rId{idx}" in existing_ids:
            idx += 1
        rid = f"rId{idx}"
        existing_ids.add(rid)
        return rid

    hdr_rid = None
    if add_header:
        if "header1.xml" in existing_targets:
            hdr_rid = existing_targets["header1.xml"]
        else:
            hdr_rid = _next_rid()
            etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship", {
                "Id": hdr_rid,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
                "Target": "header1.xml",
            })

    ftr_rid = None
    if add_footer:
        if "footer1.xml" in existing_targets:
            ftr_rid = existing_targets["footer1.xml"]
        else:
            ftr_rid = _next_rid()
            etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship", {
                "Id": ftr_rid,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
                "Target": "footer1.xml",
            })

    ct_root = etree.fromstring(ct_bytes)
    ct_ns = ct_root.tag.split("}")[0].strip("{")
    existing_parts = {el.get("PartName") for el in ct_root}
    if add_header and "/word/header1.xml" not in existing_parts:
        etree.SubElement(ct_root, f"{{{ct_ns}}}Override", {
            "PartName": "/word/header1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
        })
    if add_footer and "/word/footer1.xml" not in existing_parts:
        etree.SubElement(ct_root, f"{{{ct_ns}}}Override", {
            "PartName": "/word/footer1.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
        })

    return (
        etree.tostring(rels_root, xml_declaration=True, encoding="utf-8", standalone=True),
        etree.tostring(ct_root, xml_declaration=True, encoding="utf-8", standalone=True),
        hdr_rid,
        ftr_rid,
    )


# ---------------------------------------------------------------------------
# Template header/footer placeholder substitution
# ---------------------------------------------------------------------------

def _is_plain_text_run(el: etree._Element) -> bool:
    """Return True if `el` is a <w:r> holding text without fields, tabs, or drawings."""
    if el.tag != W("r"):
        return False
    for sub in el:
        if sub.tag not in (W("rPr"), W("t")):
            return False
    return el.find(W("t")) is not None


def substitute_xml_placeholders(xml_bytes: bytes, replacements: dict) -> bytes:
    """Replace `{{KEY}}` placeholders in a header/footer XML stream cleanly.

    Preserves Word formatting (`<w:rPr>`), borders, drawings, and fields (`PAGE`),
    even when Microsoft Word splits a `{{TOKEN}}` across multiple `<w:r>` runs.
    """
    if not replacements:
        return xml_bytes

    root = parse_xml(xml_bytes)
    changed = False

    # Normalize keys to both "KEY" and "{{KEY}}" lookup
    token_map = {
        (k if k.startswith("{{") else f"{{{{{k}}}}}"): ("" if v is None else str(v))
        for k, v in replacements.items()
    }

    for p_elem in root.iter(W("p")):
        # Group consecutive plain text <w:r> siblings so fields/tabs stay untouched
        groups = []
        cur = []
        for ch in list(p_elem):
            if _is_plain_text_run(ch):
                t_nodes = ch.findall(W("t"))
                if len(t_nodes) == 1:
                    cur.append((ch, t_nodes[0]))
                    continue
                # Fallback if run has multiple <w:t>: handle per-node first
                if cur:
                    groups.append(cur)
                    cur = []
                for tn in t_nodes:
                    cur.append((ch, tn))
                    groups.append(cur)
                    cur = []
                continue
            if cur:
                groups.append(cur)
                cur = []
        if cur:
            groups.append(cur)

        for grp in groups:
            while True:
                texts = [(tn.text or "") for _, tn in grp]
                full = "".join(texts)
                matched = None
                for tok, val in token_map.items():
                    idx = full.find(tok)
                    if idx != -1:
                        matched = (idx, idx + len(tok), val)
                        break
                if matched is None:
                    break

                m_start, m_end, val = matched
                pos = 0
                for _, tn in grp:
                    rt = tn.text or ""
                    r_start = pos
                    r_end = pos + len(rt)
                    pos = r_end
                    if r_end <= m_start or r_start >= m_end:
                        continue
                    before = rt[:max(0, m_start - r_start)]
                    after = rt[max(0, m_end - r_start):]
                    if r_start <= m_start < r_end:
                        new_rt = before + val + after
                    else:
                        new_rt = after
                    tn.text = new_rt
                    if new_rt and (new_rt[0].isspace() or new_rt[-1].isspace()):
                        tn.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                changed = True

    if not changed:
        return xml_bytes
    return serialize_xml(root)


def _build_header_placeholder_map(active_style: str, header_meta: Optional[dict], apply_rtl: bool) -> dict:
    meta = header_meta or {}
    repl = {
        "QPREFIX": meta.get("qprefix", "Q"),
        "QNUMBER": meta.get("qnumber", "1"),
        "LANGUAGEVER": meta.get("languagever", "עברית" if apply_rtl else "English"),
        "EXAMTYPE": meta.get("examtype", "תאוריה" if apply_rtl else "Theory"),
        "OLYMPIADNAME": meta.get("olympiadname", "האולימפיאדה הישראלית לפיזיקה" if apply_rtl else "Israeli Physics Olympiad"),
        "TITLE": meta.get("title", "סקירה בפיזיקה" if apply_rtl else "Physics Review"),
        "ORG": meta.get("org", "משלחת ישראל לאולימפיאדה בפיזיקה" if apply_rtl else "Israeli Physics Olympiad"),
        "SUBTITLE": meta.get("subtitle", ""),
    }
    return repl


# ---------------------------------------------------------------------------
# Master patch orchestrator
# ---------------------------------------------------------------------------

def patch_docx(docx_path, text_color_spans, apply_rtl, margins, is_english_bib, use_template,
               is_ipho=False, doc_style=None, header_meta=None, extra_style_dirs=None,
               prefer_template_margins=False, header_source="auto", fancyhdr_spec=None):
    """Read the docx zip, apply all XML patches, and write it back atomically.

    The output file is only replaced if every patch succeeds.
    """
    active_style = doc_style or ("ipho" if is_ipho else "general")
    hsrc = (header_source or "auto").lower()
    extra_parts = {}
    hdr_rid = None
    ftr_rid = None
    hdr_replacements = _build_header_placeholder_map(active_style, header_meta, apply_rtl)
    applied_latex_header = False

    tmp_path = docx_path + ".tmp.docx"
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            names = zin.namelist()
            rels_bytes = zin.read("word/_rels/document.xml.rels")
            ct_bytes = zin.read("[Content_Types].xml")

            available_styles = {}
            if "word/styles.xml" in names:
                available_styles = parse_styles_catalog(zin.read("word/styles.xml").decode("utf-8"))

            has_existing_hdr = "word/header1.xml" in names
            has_existing_ftr = "word/footer1.xml" in names

            need_add_hdr = False
            need_add_ftr = False

            use_latex_hdr = bool(
                fancyhdr_spec and fancyhdr_spec.get("has_custom") and (
                    hsrc == "tex" or (hsrc == "auto" and active_style == "general")
                )
            )

            if use_latex_hdr:
                from .headers import build_latex_header_footer_xml
                lhdr, lftr = build_latex_header_footer_xml(fancyhdr_spec, apply_rtl=apply_rtl, margins=margins)
                if lhdr is not None:
                    extra_parts["word/header1.xml"] = lhdr
                    need_add_hdr = True
                    applied_latex_header = True
                if lftr is not None:
                    extra_parts["word/footer1.xml"] = lftr
                    need_add_ftr = True
                    applied_latex_header = True
            elif hsrc == "tex":
                if active_style == "ipho":
                    extra_parts["word/header1.xml"] = build_ipho_header_xml(header_meta or {}, apply_rtl=apply_rtl, margins=margins)
                    need_add_hdr = True
                elif active_style == "review":
                    extra_parts["word/header1.xml"] = build_review_header_xml(header_meta or {}, apply_rtl=apply_rtl, margins=margins)
                    extra_parts["word/footer1.xml"] = build_review_footer_xml()
                    need_add_hdr = True
                    need_add_ftr = True
            else:
                # Default / 'template': synthesize ONLY if the template did not provide one
                if active_style == "ipho" and not has_existing_hdr:
                    extra_parts["word/header1.xml"] = build_ipho_header_xml(header_meta or {}, apply_rtl=apply_rtl, margins=margins)
                    need_add_hdr = True
                elif active_style == "review":
                    if not has_existing_hdr:
                        extra_parts["word/header1.xml"] = build_review_header_xml(header_meta or {}, apply_rtl=apply_rtl, margins=margins)
                        need_add_hdr = True
                    if not has_existing_ftr:
                        extra_parts["word/footer1.xml"] = build_review_footer_xml()
                        need_add_ftr = True

            if need_add_hdr or need_add_ftr:
                rels_bytes, ct_bytes, hdr_rid, ftr_rid = _update_rels_and_content_types(
                    rels_bytes, ct_bytes, add_header=need_add_hdr, add_footer=need_add_ftr
                )

            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                # Pass 1: read document.xml to seed the bookmark ID counter
                raw_doc = zin.read("word/document.xml").decode("utf-8")
                next_bkmk_id = get_max_existing_bookmark_id(raw_doc) + 1

                for item in names:
                    if item == "word/_rels/document.xml.rels" and extra_parts:
                        zout.writestr(item, rels_bytes)
                        continue
                    if item == "[Content_Types].xml" and extra_parts:
                        zout.writestr(item, ct_bytes)
                        continue
                    if item in extra_parts:
                        continue

                    data = zin.read(item)

                    if item == "word/header1.xml":
                        data = substitute_xml_placeholders(data, hdr_replacements)
                    elif item == "word/footer1.xml":
                        data = substitute_xml_placeholders(data, hdr_replacements)
                    elif item == "word/document.xml":
                        xml = raw_doc

                        xml, next_bkmk_id = inject_equation_numbers(
                            xml, next_bkmk_id, available_styles=available_styles
                        )
                        xml = inject_universal_fields(xml, apply_rtl, use_template, next_bkmk_id)
                        xml = inject_inline_toc(xml, apply_rtl)
                        xml = center_tables(xml, apply_rtl)
                        xml = center_standalone_images(xml)
                        xml = fix_abstract_title(xml, apply_rtl)
                        if not prefer_template_margins:
                            xml = set_docx_margins(xml, margins)
                        if use_template:
                            xml = clean_pandoc_direct_formatting(xml)
                        if apply_rtl:
                            xml = add_bidi_to_paragraphs(xml)
                            xml = add_rtl_to_runs(xml)
                            # Mark section properties as RTL so Word renders TOC/columns RTL
                            doc_root = parse_xml(xml)
                            for sect_pr in doc_root.iter(W("sectPr")):
                                if sect_pr.find(W("bidi")) is None:
                                    doc_grid = sect_pr.find(W("docGrid"))
                                    if doc_grid is not None:
                                        sect_pr.insert(list(sect_pr).index(doc_grid), etree.Element(W("bidi")))
                                    else:
                                        sect_pr.append(etree.Element(W("bidi")))
                            xml = serialize_xml(doc_root).decode("utf-8")
                        else:
                            xml = strip_stray_bidi_for_ltr(xml)
                        if text_color_spans:
                            xml = inject_text_colors(xml, text_color_spans)
                        if active_style == "ipho":
                            from ...custom_styles.ipho.tex2docx import patch_ipho_docx_xml
                            xml = patch_ipho_docx_xml(xml, apply_rtl, available_styles=available_styles)
                        elif active_style == "review":
                            from ...custom_styles.review.tex2docx import patch_review_docx_xml
                            xml = patch_review_docx_xml(xml, apply_rtl, available_styles=available_styles)
                        elif active_style != "general":
                            from ...custom_styles.yaml_loader import get_custom_style, patch_custom_style_docx_xml
                            sdirs = list(extra_style_dirs or []) + [os.path.dirname(os.path.abspath(docx_path))]
                            cspec = get_custom_style(active_style, extra_dirs=sdirs)
                            if cspec:
                                xml = patch_custom_style_docx_xml(
                                    xml, cspec, apply_rtl=apply_rtl, available_styles=available_styles
                                )
                        xml = fix_rtl_math_border_boxes(xml, apply_rtl=apply_rtl)
                        xml = separate_adjacent_tables(xml)
                        if hdr_rid or ftr_rid:
                            xml = _register_header_footer_in_doc_xml(xml, hdr_rid, ftr_rid)
                        if applied_latex_header and fancyhdr_spec and fancyhdr_spec.get("first_page_empty"):
                            doc_root = parse_xml(xml)
                            for sect_pr in doc_root.iter(W("sectPr")):
                                if sect_pr.find(W("titlePg")) is None:
                                    sect_pr.append(etree.Element(W("titlePg")))
                            xml = serialize_xml(doc_root).decode("utf-8")
                        data = xml.encode("utf-8")

                    elif item == "word/styles.xml":
                        styles_xml = data.decode("utf-8")
                        styles_xml = center_figure_styles(styles_xml)
                        styles_xml = fix_toc_styles(styles_xml, apply_rtl)
                        if apply_rtl:
                            styles_xml = sync_complex_script_styles(styles_xml)
                        data = styles_xml.encode("utf-8")

                    elif item == "word/footnotes.xml" and apply_rtl:
                        xml = data.decode("utf-8")
                        xml = add_bidi_to_paragraphs(xml)
                        xml = add_rtl_to_runs(xml)
                        data = xml.encode("utf-8")

                    elif item == "word/settings.xml":
                        xml = data.decode("utf-8")
                        xml = enable_update_fields_on_open(xml)
                        data = xml.encode("utf-8")

                    zout.writestr(item, data)

                for part_name, part_bytes in extra_parts.items():
                    zout.writestr(part_name, part_bytes)

        os.replace(tmp_path, docx_path)

    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        raise
