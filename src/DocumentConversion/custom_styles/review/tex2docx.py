"""
Olympiad Review LaTeX -> Word (DOCX) transformation handlers.

Converts:
- \\reviewtitle, \\reviewsubtitle, \\revieworg, \\makereviewtitle -> centered styled title/subtitle
- \\begin{summarybox|examplebox|ideabox|remarkbox|warningbox}[opts]{Title} ... \\end{...}
  -> 2-row 1-column styled Word callout box table matching each environment's exact palette
     (colored title header bar + tinted body cell with colored border)
"""

import re
from typing import Dict, List, Optional
from lxml import etree

from ...config import W
from ...core.docx_utils import parse_xml, serialize_xml
from ...core.tex_utils import extract_balanced_group, parse_latex_command_args
from .styles import (
    REVIEW_BOX_ENVS, COLOR_TITLE_BLUE, COLOR_SUBTITLE_GRAY,
    WORD_STYLE_TITLE, WORD_STYLE_SUBTITLE, REVIEW_BOX_WORD_STYLES,
    get_box_palette, format_box_title,
)

MARKER_REV_TITLE = "REVTITLEMARKER"
MARKER_REV_SUBTITLE = "REVSUBTITLEMARKER"
MARKER_BOX_START = "REVBOXSTART"
MARKER_BOX_BODY = "REVBOXBODY"
MARKER_BOX_END = "REVBOXEND"


def _extract_review_metadata(tex: str, is_hebrew: bool) -> Dict[str, str]:
    meta = {
        "title": "סקירה בפיזיקה" if is_hebrew else "Physics Review",
        "subtitle": "מדריך עזר וסקירה עצמאית לאולימפיאדה" if is_hebrew else "Self-Contained Olympiad Review & Reference Guide",
        "org": "משלחת ישראל לאולימפיאדה בפיזיקה" if is_hebrew else "Israeli Physics Olympiad",
    }
    for key, cmd in (("title", "reviewtitle"), ("subtitle", "reviewsubtitle"), ("org", "revieworg")):
        m = re.search(rf"\\{cmd}\s*\{{", tex)
        if m:
            grp = extract_balanced_group(tex, m.end() - 1, "{", "}")
            if grp:
                meta[key] = grp[0].strip()
    return meta


def preprocess_review_tex(tex: str, lang: str = "english") -> str:
    """Preprocess olympiad_review.sty commands & tcolorbox environments into Pandoc markers."""
    is_heb = (lang or "english").lower() == "hebrew"
    meta = _extract_review_metadata(tex, is_heb)

    # 1. Pre-strip \section*{{{MARKER_REV_TITLE} ...}} is avoided by emitting a normal paragraph
    def _repl_maketitle(_m):
        return (
            f"\n\n{MARKER_REV_TITLE} {meta['title']}\n\n"
            f"{MARKER_REV_SUBTITLE} {meta['subtitle']}\n\n"
        )

    tex = re.sub(r"\\makereviewtitle\b", _repl_maketitle, tex)

    # Track section numbers (for examplebox numbered within section) and per-box counters
    section_num = 0
    box_counters = {env: 0 for env in REVIEW_BOX_ENVS}

    env_alt = "|".join(REVIEW_BOX_ENVS)
    token_re = re.compile(
        r"\\section(?:\[[^\]]*\])?\{|\\begin\{(" + env_alt + r")\}"
    )

    out: List[str] = []
    i = 0
    n = len(tex)
    while i < n:
        m = token_re.search(tex, i)
        if not m:
            out.append(tex[i:])
            break

        if m.group(1) is None:
            # Unstarred \section{...}: increment section counter & reset examplebox counter
            section_num += 1
            box_counters["examplebox"] = 0
            out.append(tex[i:m.end()])
            i = m.end()
            continue

        env_name = m.group(1)
        parsed = parse_latex_command_args(tex, m.end(), num_mandatory=1, allow_optional=True)
        end_tag = f"\\end{{{env_name}}}"
        if not parsed:
            out.append(tex[i:m.end()])
            i = m.end()
            continue

        opt_str, args, after_args = parsed
        end_idx = tex.find(end_tag, after_args)
        if end_idx == -1:
            out.append(tex[i:m.end()])
            i = m.end()
            continue

        raw_title = args[0].strip()
        inner_body = tex[after_args:end_idx].strip()

        # Check for optional tcolorbox label (e.g. [label=ex:foo])
        label_tex = ""
        if opt_str:
            lm = re.search(r"\blabel\s*=\s*([^,\]]+)", opt_str)
            if lm:
                label_tex = f" \\label{{{lm.group(1).strip()}}}"

        pal = get_box_palette(env_name)
        num_str = ""
        if pal["numbered"]:
            box_counters[env_name] += 1
            if pal["within_section"] and section_num > 0:
                num_str = f"{section_num}.{box_counters[env_name]}"
            else:
                num_str = str(box_counters[env_name])

        full_title = format_box_title(env_name, raw_title, num_str, is_heb)

        out.append(tex[i:m.start()])
        out.append(
            f"\n\n{MARKER_BOX_START}_{env_name}X\n\n"
            f"{full_title}{label_tex}\n\n"
            f"{MARKER_BOX_BODY}\n\n"
            f"{inner_body}\n\n"
            f"{MARKER_BOX_END}\n\n"
        )
        i = end_idx + len(end_tag)

    return "".join(out)


def _add_cell_margins(tcPr, top=80, bottom=80, left=140, right=140):
    tcMar = etree.SubElement(tcPr, W("tcMar"))
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        etree.SubElement(tcMar, W(side), {W("w"): str(val), W("type"): "dxa"})


def _ensure_para_bidi(p_elem):
    ppr = p_elem.find(W("pPr"))
    if ppr is None:
        ppr = etree.Element(W("pPr"))
        p_elem.insert(0, ppr)
    if ppr.find(W("bidi")) is None:
        etree.SubElement(ppr, W("bidi"))


def _build_review_box_table(env_name: str,
                            title_paras: List[etree._Element],
                            body_paras: List[etree._Element],
                            apply_rtl: bool,
                            table_style_id: Optional[str] = None) -> etree._Element:
    """Build a 2-row, 1-column Word callout box table matching olympiad_review.sty.

    When `table_style_id` is supplied (defined in the active Word template),
    borders, shading, cell margins, and header typography are inherited purely
    from that Word Table Style so editing the template immediately updates output.
    """
    pal = get_box_palette(env_name)
    tbl = etree.Element(W("tbl"))

    tblPr = etree.SubElement(tbl, W("tblPr"))
    if table_style_id:
        etree.SubElement(tblPr, W("tblStyle"), {W("val"): table_style_id})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "5000", W("type"): "pct"})
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblLook"), {
            W("val"): "04A0",
            W("firstRow"): "1",
            W("lastRow"): "0",
            W("firstColumn"): "0",
            W("lastColumn"): "0",
            W("noHBand"): "1",
            W("noVBand"): "1",
        })
        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))
    else:
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "5000", W("type"): "pct"})

        tblBorders = etree.SubElement(tblPr, W("tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH"):
            etree.SubElement(tblBorders, W(side), {
                W("val"): "single", W("sz"): "6", W("space"): "0", W("color"): pal["border"]
            })
        etree.SubElement(tblBorders, W("insideV"), {W("val"): "none"})

        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))

    # --- Row 1: Colored title bar ---
    tr_title = etree.SubElement(tbl, W("tr"))
    if table_style_id:
        trPr = etree.SubElement(tr_title, W("trPr"))
        etree.SubElement(trPr, W("tblHeader"))
    tc_title = etree.SubElement(tr_title, W("tc"))
    tcPr_t = etree.SubElement(tc_title, W("tcPr"))
    etree.SubElement(tcPr_t, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_t, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["title_bg"]})
        _add_cell_margins(tcPr_t, top=70, bottom=70, left=140, right=140)

    if title_paras:
        for tp in title_paras:
            if apply_rtl and tp.tag == W("p"):
                _ensure_para_bidi(tp)
            if not table_style_id:
                for r_el in tp.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    etree.SubElement(rpr, W("b"))
                    etree.SubElement(rpr, W("bCs"))
                    for oc in rpr.findall(W("color")):
                        rpr.remove(oc)
                    etree.SubElement(rpr, W("color"), {W("val"): pal["title_text"]})
            tc_title.append(tp)
    else:
        p_empty_t = etree.SubElement(tc_title, W("p"))
        if apply_rtl:
            _ensure_para_bidi(p_empty_t)

    # --- Row 2: Tinted body ---
    tr_body = etree.SubElement(tbl, W("tr"))
    tc_body = etree.SubElement(tr_body, W("tc"))
    tcPr_b = etree.SubElement(tc_body, W("tcPr"))
    etree.SubElement(tcPr_b, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_b, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["bg"]})
        _add_cell_margins(tcPr_b, top=90, bottom=90, left=140, right=140)

    if body_paras:
        for bp in body_paras:
            if apply_rtl and bp.tag == W("p"):
                _ensure_para_bidi(bp)
            tc_body.append(bp)
    else:
        p_empty = etree.SubElement(tc_body, W("p"))
        if apply_rtl:
            _ensure_para_bidi(p_empty)

    return tbl


def patch_review_docx_xml(doc_xml: str,
                          apply_rtl: bool = False,
                          available_styles: Optional[Dict] = None) -> str:
    """Post-process document.xml to convert Olympiad Review markers into styled callout boxes."""
    root = parse_xml(doc_xml)
    body = root.find(W("body"))
    if body is None:
        return doc_xml

    avail = available_styles or {}
    has_title_style = WORD_STYLE_TITLE in avail
    has_subtitle_style = WORD_STYLE_SUBTITLE in avail

    new_children = []
    in_box = False
    box_phase = "title"  # "title" or "body"
    cur_env = "summarybox"
    cur_title_paras: List[etree._Element] = []
    cur_body_paras: List[etree._Element] = []

    for child in list(body):
        text = "".join((t.text or "") for t in child.iter(W("t")))

        # Review title
        if MARKER_REV_TITLE in text:
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = t_el.text.replace(MARKER_REV_TITLE, "").strip()
            ppr = child.find(W("pPr"))
            if ppr is None:
                ppr = etree.Element(W("pPr"))
                child.insert(0, ppr)
            for tag in (W("pStyle"), W("jc"), W("outlineLvl"), W("pBdr"), W("spacing"), W("numPr")):
                for old_el in ppr.findall(tag):
                    ppr.remove(old_el)
            if has_title_style:
                etree.SubElement(ppr, W("pStyle"), {W("val"): WORD_STYLE_TITLE})
                if apply_rtl and ppr.find(W("bidi")) is None:
                    etree.SubElement(ppr, W("bidi"))
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is not None:
                        for tag in (W("b"), W("bCs"), W("sz"), W("szCs"), W("color")):
                            for old_el in rpr.findall(tag):
                                rpr.remove(old_el)
            else:
                etree.SubElement(ppr, W("jc"), {W("val"): "center"})
                etree.SubElement(ppr, W("outlineLvl"), {W("val"): "9"})
                etree.SubElement(ppr, W("spacing"), {W("before"): "0", W("after"): "80"})
                pbdr = etree.SubElement(ppr, W("pBdr"))
                etree.SubElement(pbdr, W("bottom"), {W("val"): "single", W("sz"): "8", W("space"): "6", W("color"): COLOR_TITLE_BLUE})
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    for tag in (W("b"), W("bCs"), W("sz"), W("szCs"), W("color")):
                        for old_el in rpr.findall(tag):
                            rpr.remove(old_el)
                    etree.SubElement(rpr, W("b"))
                    etree.SubElement(rpr, W("bCs"))
                    etree.SubElement(rpr, W("sz"), {W("val"): "44"})
                    etree.SubElement(rpr, W("szCs"), {W("val"): "44"})
                    etree.SubElement(rpr, W("color"), {W("val"): COLOR_TITLE_BLUE})
            new_children.append(child)
            continue

        # Review subtitle
        if MARKER_REV_SUBTITLE in text:
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = t_el.text.replace(MARKER_REV_SUBTITLE, "").strip()
            ppr = child.find(W("pPr"))
            if ppr is None:
                ppr = etree.Element(W("pPr"))
                child.insert(0, ppr)
            for tag in (W("pStyle"), W("jc"), W("spacing"), W("outlineLvl")):
                for ojc in ppr.findall(tag):
                    ppr.remove(ojc)
            if has_subtitle_style:
                etree.SubElement(ppr, W("pStyle"), {W("val"): WORD_STYLE_SUBTITLE})
                if apply_rtl and ppr.find(W("bidi")) is None:
                    etree.SubElement(ppr, W("bidi"))
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is not None:
                        for tag in (W("i"), W("iCs"), W("sz"), W("szCs"), W("color")):
                            for oc in rpr.findall(tag):
                                rpr.remove(oc)
            else:
                etree.SubElement(ppr, W("jc"), {W("val"): "center"})
                etree.SubElement(ppr, W("spacing"), {W("before"): "0", W("after"): "160"})
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    if not apply_rtl:
                        etree.SubElement(rpr, W("i"))
                    for tag in (W("sz"), W("szCs"), W("color")):
                        for oc in rpr.findall(tag):
                            rpr.remove(oc)
                    etree.SubElement(rpr, W("sz"), {W("val"): "24"})
                    etree.SubElement(rpr, W("szCs"), {W("val"): "24"})
                    etree.SubElement(rpr, W("color"), {W("val"): COLOR_SUBTITLE_GRAY})
            new_children.append(child)
            continue

        # Box start
        m_bs = re.search(rf"{MARKER_BOX_START}_([a-z]+)X", text)
        if m_bs:
            in_box = True
            box_phase = "title"
            cur_env = m_bs.group(1)
            cur_title_paras = []
            cur_body_paras = []
            continue

        if in_box:
            if MARKER_BOX_BODY in text:
                box_phase = "body"
                continue
            if MARKER_BOX_END in text:
                in_box = False
                cand_style = REVIEW_BOX_WORD_STYLES.get(cur_env)
                tbl_style_id = cand_style if (cand_style and cand_style in avail) else None
                tbl = _build_review_box_table(
                    cur_env, cur_title_paras, cur_body_paras, apply_rtl,
                    table_style_id=tbl_style_id,
                )
                new_children.append(tbl)
                continue
            if box_phase == "title":
                cur_title_paras.append(child)
            else:
                cur_body_paras.append(child)
            continue

        new_children.append(child)

    body.clear()
    for el in new_children:
        body.append(el)

    return serialize_xml(root).decode("utf-8")
