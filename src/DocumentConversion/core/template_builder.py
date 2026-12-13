"""
OOXML Template & Word Building Blocks (.dotx) Builder.

Constructs and updates:
1. Named Word Table Styles, Paragraph Styles, Character Styles, and EquationNumbered
   style inside the bundled templates (`templates/template_*.docx`), keeping all
   styles visible in Word's Styles / Table Design galleries so users can recolor
   or restyle boxes, titles, and rubrics directly in Word with zero code edits.
2. Tokenized headers (`{{TITLE}}`, `{{ORG}}`, `{{QPREFIX}}`, etc.) in Olympiad
   templates so user header/footer edits persist across conversions.
3. Companion Word Building Blocks template (`templates/DocumentConversion_BuildingBlocks.dotx`)
   and `docconv install-word-blocks` installer so users can insert pre-styled Review
   boxes, IPhO Question Boxes, Marking Scheme Rubrics, and Numbered Equations in
   1 click inside Microsoft Word.
"""

import os
import shutil
import uuid
import zipfile
from typing import Dict, List, Optional

from lxml import etree

from ..config import (
    TEMPLATES_DIR,
    W,
    M,
    COLORS,
    IPHO_BLUE,
    IPHO_QBOX_BG,
    IPHO_UNASSIGNED_RED,
    RUBRIC_PALETTES,
    REVIEW_BOX_PALETTES,
)
from .docx_utils import parse_xml, serialize_xml
from ..custom_styles.review.styles import (
    WORD_STYLE_TITLE as REV_STYLE_TITLE,
    WORD_STYLE_SUBTITLE as REV_STYLE_SUBTITLE,
    REVIEW_BOX_WORD_STYLES,
    COLOR_TITLE_BLUE as REV_COLOR_TITLE,
    COLOR_SUBTITLE_GRAY as REV_COLOR_SUBTITLE,
)
from ..custom_styles.ipho.styles import (
    WORD_STYLE_TITLE as IPHO_STYLE_TITLE,
    WORD_STYLE_PART as IPHO_STYLE_PART,
    WORD_STYLE_SOLUTION as IPHO_STYLE_SOLUTION,
    WORD_TBL_STYLE_QBOX,
    WORD_TBL_STYLE_RUBRIC,
    WORD_STYLE_RUBRIC_SEC,
    WORD_STYLE_UNASSIGNED_PTS,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

BUILDING_BLOCKS_FILENAME = "DocumentConversion_BuildingBlocks.dotx"


# ---------------------------------------------------------------------------
# Low-level OOXML <w:style> helpers (strict OpenXML child order)
# ---------------------------------------------------------------------------

def detect_default_table_style(styles_root: etree._Element) -> str:
    """Return the styleId of the default table style in styles.xml (fallback: TableNormal)."""
    for st in styles_root.findall(W("style")):
        if st.get(W("type")) == "table" and st.get(W("default")) == "1":
            sid = st.get(W("styleId"))
            if sid:
                return sid
    for candidate in ("TableNormal", "NormalTable"):
        for st in styles_root.findall(W("style")):
            if st.get(W("type")) == "table" and st.get(W("styleId")) == candidate:
                return candidate
    return "TableNormal"


def upsert_style(styles_root: etree._Element, new_style: etree._Element) -> None:
    """Insert or replace <w:style w:styleId="..."> cleanly."""
    sid = new_style.get(W("styleId"))
    existing = [st for st in styles_root.findall(W("style")) if st.get(W("styleId")) == sid]
    if existing:
        idx = list(styles_root).index(existing[0])
        for old in existing:
            styles_root.remove(old)
        styles_root.insert(idx, new_style)
    else:
        styles_root.append(new_style)


def _add_rpr(parent: etree._Element, *, bold: bool = False, italic: bool = False,
             color: Optional[str] = None, sz_half_pt: Optional[int] = None,
             rtl: Optional[bool] = None) -> etree._Element:
    rpr = etree.SubElement(parent, W("rPr"))
    if bold:
        etree.SubElement(rpr, W("b"))
        etree.SubElement(rpr, W("bCs"))
    if italic:
        etree.SubElement(rpr, W("i"))
        etree.SubElement(rpr, W("iCs"))
    if color:
        etree.SubElement(rpr, W("color"), {W("val"): color})
    if sz_half_pt is not None:
        etree.SubElement(rpr, W("sz"), {W("val"): str(sz_half_pt)})
        etree.SubElement(rpr, W("szCs"), {W("val"): str(sz_half_pt)})
    if rtl is True:
        etree.SubElement(rpr, W("rtl"))
    elif rtl is False:
        etree.SubElement(rpr, W("rtl"), {W("val"): "0"})
    return rpr


def _make_paragraph_style(style_id: str,
                          name: str,
                          *,
                          based_on: str = "Normal",
                          next_style: str = "Normal",
                          ui_priority: int = 10,
                          qformat: bool = True,
                          jc: Optional[str] = None,
                          spacing: Optional[Dict[str, str]] = None,
                          bidi: Optional[bool] = None,
                          num_zero: bool = False,
                          outline_lvl: Optional[int] = None,
                          bottom_border_color: Optional[str] = None,
                          bottom_border_sz: str = "8",
                          shd_fill: Optional[str] = None,
                          bold: bool = False,
                          italic: bool = False,
                          color: Optional[str] = None,
                          sz_half_pt: Optional[int] = None) -> etree._Element:
    st = etree.Element(W("style"), {
        W("type"): "paragraph",
        W("customStyle"): "1",
        W("styleId"): style_id,
    })
    etree.SubElement(st, W("name"), {W("val"): name})
    if based_on:
        etree.SubElement(st, W("basedOn"), {W("val"): based_on})
    if next_style:
        etree.SubElement(st, W("next"), {W("val"): next_style})
    etree.SubElement(st, W("uiPriority"), {W("val"): str(ui_priority)})
    if qformat:
        etree.SubElement(st, W("qFormat"))

    # Strict <w:pPr> child order: numPr -> pBdr -> shd -> bidi -> spacing -> jc -> outlineLvl
    has_ppr = any([num_zero, bottom_border_color, shd_fill, bidi is not None, spacing, jc, outline_lvl is not None])
    if has_ppr:
        ppr = etree.SubElement(st, W("pPr"))
        if num_zero:
            num_pr = etree.SubElement(ppr, W("numPr"))
            etree.SubElement(num_pr, W("ilvl"), {W("val"): "0"})
            etree.SubElement(num_pr, W("numId"), {W("val"): "0"})
        if bottom_border_color:
            pbdr = etree.SubElement(ppr, W("pBdr"))
            etree.SubElement(pbdr, W("bottom"), {
                W("val"): "single",
                W("sz"): bottom_border_sz,
                W("space"): "6",
                W("color"): bottom_border_color,
            })
        if shd_fill:
            etree.SubElement(ppr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): shd_fill})
        if bidi is True:
            etree.SubElement(ppr, W("bidi"))
        elif bidi is False:
            etree.SubElement(ppr, W("bidi"), {W("val"): "0"})
        if spacing:
            etree.SubElement(ppr, W("spacing"), {W(k): str(v) for k, v in spacing.items()})
        if jc:
            etree.SubElement(ppr, W("jc"), {W("val"): jc})
        if outline_lvl is not None:
            etree.SubElement(ppr, W("outlineLvl"), {W("val"): str(outline_lvl)})

    if any([bold, italic, color, sz_half_pt is not None]):
        _add_rpr(st, bold=bold, italic=italic, color=color, sz_half_pt=sz_half_pt)

    return st


def _make_character_style(style_id: str,
                          name: str,
                          *,
                          based_on: str = "DefaultParagraphFont",
                          ui_priority: int = 20,
                          bold: bool = False,
                          italic: bool = False,
                          color: Optional[str] = None,
                          sz_half_pt: Optional[int] = None) -> etree._Element:
    st = etree.Element(W("style"), {
        W("type"): "character",
        W("customStyle"): "1",
        W("styleId"): style_id,
    })
    etree.SubElement(st, W("name"), {W("val"): name})
    if based_on:
        etree.SubElement(st, W("basedOn"), {W("val"): based_on})
    etree.SubElement(st, W("uiPriority"), {W("val"): str(ui_priority)})
    etree.SubElement(st, W("qFormat"))
    _add_rpr(st, bold=bold, italic=italic, color=color, sz_half_pt=sz_half_pt)
    return st


def _make_two_row_box_table_style(style_id: str,
                                   name: str,
                                   *,
                                   border_color: str,
                                   title_bg: str,
                                   body_bg: str,
                                   title_text: str = "FFFFFF",
                                   border_sz: str = "6",
                                   based_on: str = "TableNormal",
                                   ui_priority: int = 12) -> etree._Element:
    """Build a reusable 2-row callout box Word Table Style (<w:style w:type="table">).

    - Outline & horizontal divider defined by `border_color` (`border_sz`).
    - Body row cells inherit `tcPr/shd fill=body_bg`.
    - Row 1 (`firstRow` conditional formatting) gets `title_bg` shading & bold `title_text`.
    """
    st = etree.Element(W("style"), {
        W("type"): "table",
        W("customStyle"): "1",
        W("styleId"): style_id,
    })
    etree.SubElement(st, W("name"), {W("val"): name})
    etree.SubElement(st, W("basedOn"), {W("val"): based_on})
    etree.SubElement(st, W("uiPriority"), {W("val"): str(ui_priority)})
    etree.SubElement(st, W("qFormat"))

    # Default table properties
    tblPr = etree.SubElement(st, W("tblPr"))
    tblBorders = etree.SubElement(tblPr, W("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH"):
        etree.SubElement(tblBorders, W(side), {
            W("val"): "single",
            W("sz"): border_sz,
            W("space"): "0",
            W("color"): border_color,
        })
    etree.SubElement(tblBorders, W("insideV"), {W("val"): "none"})

    tblCellMar = etree.SubElement(tblPr, W("tblCellMar"))
    for side, val in (("top", "80"), ("left", "140"), ("bottom", "80"), ("right", "140")):
        etree.SubElement(tblCellMar, W(side), {W("w"): val, W("type"): "dxa"})

    # Default cell fill (applies to body row)
    tcPr = etree.SubElement(st, W("tcPr"))
    etree.SubElement(tcPr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): body_bg})

    # Conditional formatting: firstRow = colored title header bar
    first_row = etree.SubElement(st, W("tblStylePr"), {W("type"): "firstRow"})
    _add_rpr(first_row, bold=True, color=title_text)
    fr_tcPr = etree.SubElement(first_row, W("tcPr"))
    etree.SubElement(fr_tcPr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): title_bg})

    return st


def make_equation_numbered_style() -> etree._Element:
    """Create the shared `EquationNumbered` paragraph style."""
    return _make_paragraph_style(
        "EquationNumbered",
        "Equation Numbered",
        based_on="Normal",
        next_style="Normal",
        ui_priority=15,
        qformat=True,
        jc="left",
        spacing={"before": "100", "after": "100"},
        bidi=False,
    )


def build_review_styles(based_on_table: str = "TableNormal", apply_rtl: bool = False) -> List[etree._Element]:
    """Return all Word styles for the Olympiad Review templates."""
    styles: List[etree._Element] = [
        make_equation_numbered_style(),
        _make_paragraph_style(
            REV_STYLE_TITLE,
            "Review Title",
            based_on="Normal",
            next_style=REV_STYLE_SUBTITLE,
            ui_priority=5,
            qformat=True,
            jc="center",
            spacing={"before": "0", "after": "80"},
            bidi=apply_rtl,
            num_zero=True,
            outline_lvl=9,
            bottom_border_color=REV_COLOR_TITLE,
            bottom_border_sz="8",
            bold=True,
            color=REV_COLOR_TITLE,
            sz_half_pt=44,
        ),
        _make_paragraph_style(
            REV_STYLE_SUBTITLE,
            "Review Subtitle",
            based_on="Normal",
            next_style="Normal",
            ui_priority=6,
            qformat=True,
            jc="center",
            spacing={"before": "0", "after": "160"},
            bidi=apply_rtl,
            num_zero=True,
            outline_lvl=9,
            italic=(not apply_rtl),
            color=REV_COLOR_SUBTITLE,
            sz_half_pt=24,
        ),
    ]

    nice_names = {
        "summarybox": "Review Summary Box",
        "examplebox": "Review Example Box",
        "ideabox": "Review Idea Box",
        "remarkbox": "Review Remark Box",
        "warningbox": "Review Warning Box",
    }
    for idx, (env_name, sid) in enumerate(REVIEW_BOX_WORD_STYLES.items()):
        pal = REVIEW_BOX_PALETTES[env_name]
        styles.append(
            _make_two_row_box_table_style(
                sid,
                nice_names.get(env_name, sid),
                border_color=pal["border"],
                title_bg=pal["title_bg"],
                body_bg=pal["bg"],
                title_text=pal["title_text"],
                border_sz="6",
                based_on=based_on_table,
                ui_priority=10 + idx,
            )
        )
    return styles


def build_ipho_styles(based_on_table: str = "TableNormal", apply_rtl: bool = True) -> List[etree._Element]:
    """Return all Word styles for the IPhO templates."""
    styles: List[etree._Element] = [
        make_equation_numbered_style(),
        _make_paragraph_style(
            IPHO_STYLE_TITLE,
            "IPhO Title",
            based_on="Heading1",
            next_style="Normal",
            ui_priority=5,
            qformat=True,
            jc="center",
            spacing={"before": "120", "after": "160"},
            bidi=apply_rtl,
            num_zero=True,
            bold=True,
            color=IPHO_BLUE,
            sz_half_pt=32,
        ),
        _make_paragraph_style(
            IPHO_STYLE_PART,
            "IPhO Part",
            based_on="Heading2",
            next_style="Normal",
            ui_priority=6,
            qformat=True,
            spacing={"before": "160", "after": "80"},
            bidi=apply_rtl,
            num_zero=True,
            bold=True,
            color=IPHO_BLUE,
            sz_half_pt=26,
        ),
        _make_paragraph_style(
            IPHO_STYLE_SOLUTION,
            "IPhO Solution",
            based_on="Heading3",
            next_style="Normal",
            ui_priority=7,
            qformat=True,
            spacing={"before": "140", "after": "60"},
            bidi=apply_rtl,
            num_zero=True,
            bold=True,
            color=IPHO_BLUE,
            sz_half_pt=22,
        ),
        _make_character_style(
            WORD_STYLE_UNASSIGNED_PTS,
            "IPhO Unassigned Points",
            ui_priority=20,
            bold=True,
            color=IPHO_UNASSIGNED_RED,
        ),
    ]

    # QBox Table Style
    qbox_st = etree.Element(W("style"), {
        W("type"): "table",
        W("customStyle"): "1",
        W("styleId"): WORD_TBL_STYLE_QBOX,
    })
    etree.SubElement(qbox_st, W("name"), {W("val"): "IPhO Question Box Table"})
    etree.SubElement(qbox_st, W("basedOn"), {W("val"): based_on_table})
    etree.SubElement(qbox_st, W("uiPriority"), {W("val"): "11"})
    etree.SubElement(qbox_st, W("qFormat"))
    qtblPr = etree.SubElement(qbox_st, W("tblPr"))
    qbdr = etree.SubElement(qtblPr, W("tblBorders"))
    for side in ("top", "left", "bottom", "right"):
        etree.SubElement(qbdr, W(side), {W("val"): "single", W("sz"): "6", W("space"): "0", W("color"): IPHO_BLUE})
    for side in ("insideH", "insideV"):
        etree.SubElement(qbdr, W(side), {W("val"): "none"})
    qmar = etree.SubElement(qtblPr, W("tblCellMar"))
    for side, val in (("top", "80"), ("left", "120"), ("bottom", "80"), ("right", "120")):
        etree.SubElement(qmar, W(side), {W("w"): val, W("type"): "dxa"})
    qtcPr = etree.SubElement(qbox_st, W("tcPr"))
    etree.SubElement(qtcPr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): IPHO_QBOX_BG})
    etree.SubElement(qtcPr, W("vAlign"), {W("val"): "center"})

    # First column: Blue bold question label (e.g. A.1)
    q_first = etree.SubElement(qbox_st, W("tblStylePr"), {W("type"): "firstCol"})
    _add_rpr(q_first, bold=True, color=IPHO_BLUE)
    # Last column: Bold points label
    q_last = etree.SubElement(qbox_st, W("tblStylePr"), {W("type"): "lastCol"})
    _add_rpr(q_last, bold=True)
    styles.append(qbox_st)

    # Rubric Table Styles + Rubric Section Paragraph Styles
    for idx, (cname, pal) in enumerate(RUBRIC_PALETTES.items()):
        rtbl_id = WORD_TBL_STYLE_RUBRIC[cname]
        r_st = etree.Element(W("style"), {
            W("type"): "table",
            W("customStyle"): "1",
            W("styleId"): rtbl_id,
        })
        etree.SubElement(r_st, W("name"), {W("val"): f"IPhO Rubric ({cname.title()})"})
        etree.SubElement(r_st, W("basedOn"), {W("val"): based_on_table})
        etree.SubElement(r_st, W("uiPriority"), {W("val"): str(12 + idx)})
        etree.SubElement(r_st, W("qFormat"))
        rtblPr = etree.SubElement(r_st, W("tblPr"))
        rbdr = etree.SubElement(rtblPr, W("tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            etree.SubElement(rbdr, W(side), {
                W("val"): "single", W("sz"): "6", W("space"): "0", W("color"): pal["border"]
            })
        rmar = etree.SubElement(rtblPr, W("tblCellMar"))
        for side, val in (("top", "50"), ("left", "100"), ("bottom", "50"), ("right", "100")):
            etree.SubElement(rmar, W(side), {W("w"): val, W("type"): "dxa"})
        rtcPr = etree.SubElement(r_st, W("tcPr"))
        etree.SubElement(rtcPr, W("vAlign"), {W("val"): "center"})

        r_fr = etree.SubElement(r_st, W("tblStylePr"), {W("type"): "firstRow"})
        _add_rpr(r_fr, bold=True, color=pal["header_text"])
        r_fr_tc = etree.SubElement(r_fr, W("tcPr"))
        etree.SubElement(r_fr_tc, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["header_bg"]})
        styles.append(r_st)

        sec_id = WORD_STYLE_RUBRIC_SEC[cname]
        styles.append(
            _make_paragraph_style(
                sec_id,
                f"IPhO Rubric Section ({cname.title()})",
                based_on="Normal",
                next_style="Normal",
                ui_priority=25 + idx,
                qformat=False,
                jc="center",
                bidi=apply_rtl,
                shd_fill=pal["sec_bg"],
                bold=True,
                color=pal["border"],
            )
        )

    return styles


# ---------------------------------------------------------------------------
# Updating bundled .docx templates in-place
# ---------------------------------------------------------------------------

def _patch_template_docx(docx_path: str,
                         new_styles: List[etree._Element],
                         header_xml_bytes: Optional[bytes] = None,
                         footer_xml_bytes: Optional[bytes] = None) -> None:
    """Update word/styles.xml (and optionally header1.xml/footer1.xml) in a .docx template."""
    tmp_path = docx_path + ".tmp.docx"
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            styles_root = parse_xml(zin.read("word/styles.xml"))
            base_tbl = detect_default_table_style(styles_root)
            for st in new_styles:
                based = st.find(W("basedOn"))
                if st.get(W("type")) == "table" and based is not None:
                    based.set(W("val"), base_tbl)
                upsert_style(styles_root, st)
            new_styles_bytes = serialize_xml(styles_root)

            names = zin.namelist()
            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in names:
                    if item == "word/styles.xml":
                        zout.writestr(item, new_styles_bytes)
                    elif item == "word/header1.xml" and header_xml_bytes is not None:
                        zout.writestr(item, header_xml_bytes)
                    elif item == "word/footer1.xml" and footer_xml_bytes is not None:
                        zout.writestr(item, footer_xml_bytes)
                    else:
                        zout.writestr(item, zin.read(item))
                if header_xml_bytes is not None and "word/header1.xml" not in names:
                    zout.writestr("word/header1.xml", header_xml_bytes)
                if footer_xml_bytes is not None and "word/footer1.xml" not in names:
                    zout.writestr("word/footer1.xml", footer_xml_bytes)
        os.replace(tmp_path, docx_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        raise


# ---------------------------------------------------------------------------
# Building Blocks (.dotx) generator + Word STARTUP installer
# ---------------------------------------------------------------------------

def _mk_glossary_para(text: str = "", *, style_id: Optional[str] = None,
                      apply_rtl: bool = False, bold: bool = False,
                      jc: Optional[str] = None, rtl_run: Optional[bool] = None) -> etree._Element:
    p = etree.Element(W("p"))
    ppr = etree.SubElement(p, W("pPr"))
    if style_id:
        etree.SubElement(ppr, W("pStyle"), {W("val"): style_id})
    if apply_rtl:
        etree.SubElement(ppr, W("bidi"))
    if jc:
        etree.SubElement(ppr, W("jc"), {W("val"): jc})
    if text:
        r = etree.SubElement(p, W("r"))
        use_rtl = apply_rtl if rtl_run is None else rtl_run
        if bold or use_rtl:
            rpr = etree.SubElement(r, W("rPr"))
            if bold:
                etree.SubElement(rpr, W("b"))
                etree.SubElement(rpr, W("bCs"))
            if use_rtl:
                etree.SubElement(rpr, W("rtl"))
        t = etree.SubElement(r, W("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
    return p


def _build_numbered_equation_block() -> etree._Element:
    """Build a ready-to-edit numbered equation paragraph using ptab + OMML + SEQ Equation."""
    p = etree.Element(W("p"))
    ppr = etree.SubElement(p, W("pPr"))
    etree.SubElement(ppr, W("pStyle"), {W("val"): "EquationNumbered"})
    etree.SubElement(ppr, W("bidi"), {W("val"): "0"})
    etree.SubElement(ppr, W("jc"), {W("val"): "left"})

    # Center positional tab
    r_c = etree.SubElement(p, W("r"))
    etree.SubElement(r_c, W("ptab"), {W("alignment"): "center", W("relativeTo"): "margin", W("leader"): "none"})

    # Sample editable OMML equation: E = mc^2
    omath = etree.SubElement(p, M("oMath"))
    mr = etree.SubElement(omath, M("r"))
    mr_rpr = etree.SubElement(mr, W("rPr"))
    etree.SubElement(mr_rpr, W("rFonts"), {W("ascii"): "Cambria Math", W("hAnsi"): "Cambria Math"})
    etree.SubElement(mr, M("t")).text = "E = mc"
    ssup = etree.SubElement(omath, M("sSup"))
    sup_e = etree.SubElement(ssup, M("e"))
    mr_m = etree.SubElement(sup_e, M("r"))
    etree.SubElement(mr_m, M("t")).text = "c"
    sup_val = etree.SubElement(ssup, M("sup"))
    mr_2 = etree.SubElement(sup_val, M("r"))
    etree.SubElement(mr_2, M("t")).text = "2"
    # Keep OMML clean: simple E = mc^2 where superscript attaches to c -> let's replace with E = and sSup(c, 2)
    omath.clear()
    mr1 = etree.SubElement(omath, M("r"))
    etree.SubElement(mr1, M("t")).text = "E = m"
    ssup2 = etree.SubElement(omath, M("sSup"))
    e2 = etree.SubElement(ssup2, M("e"))
    mr_c = etree.SubElement(e2, M("r"))
    etree.SubElement(mr_c, M("t")).text = "c"
    sup2 = etree.SubElement(ssup2, M("sup"))
    mr_two = etree.SubElement(sup2, M("r"))
    etree.SubElement(mr_two, M("t")).text = "2"

    # Right positional tab
    r_r = etree.SubElement(p, W("r"))
    etree.SubElement(r_r, W("ptab"), {W("alignment"): "right", W("relativeTo"): "margin", W("leader"): "none"})

    def _ltr_rpr(parent_r):
        rpr = etree.SubElement(parent_r, W("rPr"))
        etree.SubElement(rpr, W("rtl"), {W("val"): "0"})
        return rpr

    r_op = etree.SubElement(p, W("r"))
    _ltr_rpr(r_op)
    t_op = etree.SubElement(r_op, W("t"))
    t_op.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_op.text = "("

    for ftype in ("begin", "separate", "end"):
        if ftype == "separate":
            r_ins = etree.SubElement(p, W("r"))
            _ltr_rpr(r_ins)
            it = etree.SubElement(r_ins, W("instrText"))
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = " SEQ Equation \\* ARABIC "
        r_fc = etree.SubElement(p, W("r"))
        _ltr_rpr(r_fc)
        etree.SubElement(r_fc, W("fldChar"), {W("fldCharType"): ftype})
        if ftype == "separate":
            r_val = etree.SubElement(p, W("r"))
            _ltr_rpr(r_val)
            etree.SubElement(r_val, W("t")).text = "1"

    r_cl = etree.SubElement(p, W("r"))
    _ltr_rpr(r_cl)
    etree.SubElement(r_cl, W("t")).text = ")"
    return p


def _build_review_box_block(env_name: str, style_id: str, apply_rtl: bool) -> etree._Element:
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblStyle"), {W("val"): style_id})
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
        etree.SubElement(tblPr, W("bidiVisual"))

    pal = REVIEW_BOX_PALETTES[env_name]
    if apply_rtl:
        prefix = pal["he_prefix"]
        title_txt = f"{prefix} 1: כותרת" if prefix else "סיכום"
        body_txt = "כתבו כאן את תוכן התיבה..."
    else:
        prefix = pal["en_prefix"]
        title_txt = f"{prefix} 1: Title" if prefix else "Key Summary"
        body_txt = "Write box content here..."

    tr1 = etree.SubElement(tbl, W("tr"))
    trPr1 = etree.SubElement(tr1, W("trPr"))
    etree.SubElement(trPr1, W("tblHeader"))
    tc1 = etree.SubElement(tr1, W("tc"))
    tcPr1 = etree.SubElement(tc1, W("tcPr"))
    etree.SubElement(tcPr1, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    tc1.append(_mk_glossary_para(title_txt, apply_rtl=apply_rtl, bold=True))

    tr2 = etree.SubElement(tbl, W("tr"))
    tc2 = etree.SubElement(tr2, W("tc"))
    tcPr2 = etree.SubElement(tc2, W("tcPr"))
    etree.SubElement(tcPr2, W("tcW"), {W("w"): "5000", W("type"): "pct"})
    tc2.append(_mk_glossary_para(body_txt, apply_rtl=apply_rtl))
    return tbl


def _build_ipho_qbox_block(apply_rtl: bool) -> etree._Element:
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblStyle"), {W("val"): WORD_TBL_STYLE_QBOX})
    etree.SubElement(tblPr, W("tblW"), {W("w"): "5000", W("type"): "pct"})
    etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
    etree.SubElement(tblPr, W("tblLook"), {
        W("val"): "0660",
        W("firstRow"): "0",
        W("lastRow"): "0",
        W("firstColumn"): "1",
        W("lastColumn"): "1",
        W("noHBand"): "1",
        W("noVBand"): "1",
    })
    if apply_rtl:
        etree.SubElement(tblPr, W("bidiVisual"))

    tr = etree.SubElement(tbl, W("tr"))
    tc_lbl = etree.SubElement(tr, W("tc"))
    etree.SubElement(etree.SubElement(tc_lbl, W("tcPr")), W("tcW"), {W("w"): "600", W("type"): "pct"})
    tc_lbl.append(_mk_glossary_para("A.1", apply_rtl=False, bold=True, jc="right" if apply_rtl else "left", rtl_run=False))

    tc_body = etree.SubElement(tr, W("tc"))
    etree.SubElement(etree.SubElement(tc_body, W("tcPr")), W("tcW"), {W("w"): "3650", W("type"): "pct"})
    tc_body.append(_mk_glossary_para("כתבו כאן את נוסח השאלה..." if apply_rtl else "Write question text here...", apply_rtl=apply_rtl))

    tc_pts = etree.SubElement(tr, W("tc"))
    etree.SubElement(etree.SubElement(tc_pts, W("tcPr")), W("tcW"), {W("w"): "750", W("type"): "pct"})
    tc_pts.append(_mk_glossary_para("1.0 נק'" if apply_rtl else "1.0 pts", apply_rtl=apply_rtl, bold=True, jc="left" if apply_rtl else "right"))
    return tbl


def _build_ipho_rubric_block(apply_rtl: bool, color_name: str = "red") -> etree._Element:
    pal = RUBRIC_PALETTES[color_name]
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblStyle"), {W("val"): WORD_TBL_STYLE_RUBRIC[color_name]})
    etree.SubElement(tblPr, W("tblW"), {W("w"): "4000", W("type"): "pct"})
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
        etree.SubElement(tblPr, W("bidiVisual"))

    # Header row
    tr_h = etree.SubElement(tbl, W("tr"))
    etree.SubElement(etree.SubElement(tr_h, W("trPr")), W("tblHeader"))
    tc_h1 = etree.SubElement(tr_h, W("tc"))
    etree.SubElement(etree.SubElement(tc_h1, W("tcPr")), W("tcW"), {W("w"): "4100", W("type"): "pct"})
    tc_h1.append(_mk_glossary_para("מחוון סעיף A.1" if apply_rtl else "Marking Scheme A.1", apply_rtl=apply_rtl, bold=True))

    tc_h2 = etree.SubElement(tr_h, W("tc"))
    etree.SubElement(etree.SubElement(tc_h2, W("tcPr")), W("tcW"), {W("w"): "900", W("type"): "pct"})
    tc_h2.append(_mk_glossary_para("נקודות" if apply_rtl else "Points", apply_rtl=apply_rtl, bold=True, jc="center"))

    # Section row
    tr_s = etree.SubElement(tbl, W("tr"))
    tc_s = etree.SubElement(tr_s, W("tc"))
    tcPr_s = etree.SubElement(tc_s, W("tcPr"))
    etree.SubElement(tcPr_s, W("gridSpan"), {W("val"): "2"})
    etree.SubElement(tcPr_s, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["sec_bg"]})
    tc_s.append(_mk_glossary_para(
        "שיטה א'" if apply_rtl else "Method 1",
        style_id=WORD_STYLE_RUBRIC_SEC[color_name],
        apply_rtl=apply_rtl,
    ))

    # Sample item row
    tr_i = etree.SubElement(tbl, W("tr"))
    tc_i1 = etree.SubElement(tr_i, W("tc"))
    etree.SubElement(etree.SubElement(tc_i1, W("tcPr")), W("tcW"), {W("w"): "4100", W("type"): "pct"})
    tc_i1.append(_mk_glossary_para("קריטריון ניקוד..." if apply_rtl else "Grading criterion...", apply_rtl=apply_rtl))

    tc_i2 = etree.SubElement(tr_i, W("tc"))
    etree.SubElement(etree.SubElement(tc_i2, W("tcPr")), W("tcW"), {W("w"): "900", W("type"): "pct"})
    tc_i2.append(_mk_glossary_para("0.5", apply_rtl=False, bold=True, jc="center", rtl_run=False))
    return tbl


def _build_seq_caption_para(seq_type: str, prefix: str, suffix_text: str,
                            style_id: str, apply_rtl: bool) -> etree._Element:
    """Build an ImageCaption / TableCaption paragraph with a native SEQ field."""
    p = etree.Element(W("p"))
    ppr = etree.SubElement(p, W("pPr"))
    etree.SubElement(ppr, W("pStyle"), {W("val"): style_id})
    etree.SubElement(ppr, W("jc"), {W("val"): "center"})
    if apply_rtl:
        etree.SubElement(ppr, W("bidi"))

    def _add_run(txt: str):
        r = etree.SubElement(p, W("r"))
        if apply_rtl:
            etree.SubElement(etree.SubElement(r, W("rPr")), W("rtl"))
        t = etree.SubElement(r, W("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = txt

    _add_run(prefix)

    fld = etree.SubElement(p, W("fldSimple"), {W("instr"): f" SEQ {seq_type} \\* ARABIC "})
    r_fld = etree.SubElement(fld, W("r"))
    rpr_fld = etree.SubElement(r_fld, W("rPr"))
    if apply_rtl:
        etree.SubElement(rpr_fld, W("rtl"))
    etree.SubElement(rpr_fld, W("noProof"))
    etree.SubElement(r_fld, W("t")).text = "1"

    _add_run(f": {suffix_text}")
    return p


def _build_figure_caption_block(apply_rtl: bool) -> List[etree._Element]:
    """Return [centered placeholder para, Figure SEQ caption para] for 1-click insertion."""
    placeholder = _mk_glossary_para(
        "[הדביקו כאן תמונה / תרשים]" if apply_rtl else "[Paste Figure / Image Here]",
        apply_rtl=apply_rtl,
        jc="center",
    )
    cap = _build_seq_caption_para(
        "Figure",
        "איור " if apply_rtl else "Figure ",
        "תיאור האיור." if apply_rtl else "Figure caption.",
        "ImageCaption",
        apply_rtl,
    )
    return [placeholder, cap]


def _build_table_caption_block(apply_rtl: bool) -> List[etree._Element]:
    """Return [Table SEQ caption para, 2x2 starter table, trailing spacer para]."""
    cap = _build_seq_caption_para(
        "Table",
        "טבלה " if apply_rtl else "Table ",
        "כותרת הטבלה." if apply_rtl else "Table caption.",
        "TableCaption",
        apply_rtl,
    )
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblW"), {W("w"): "4500", W("type"): "pct"})
    etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
    bdrs = etree.SubElement(tblPr, W("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        etree.SubElement(bdrs, W(side), {W("val"): "single", W("sz"): "4", W("space"): "0", W("color"): "auto"})
    if apply_rtl:
        etree.SubElement(tblPr, W("bidiVisual"))

    headers = ("עמודה א", "עמודה ב") if apply_rtl else ("Column 1", "Column 2")
    tr1 = etree.SubElement(tbl, W("tr"))
    etree.SubElement(etree.SubElement(tr1, W("trPr")), W("tblHeader"))
    for hdr_txt in headers:
        tc = etree.SubElement(tr1, W("tc"))
        etree.SubElement(etree.SubElement(tc, W("tcPr")), W("tcW"), {W("w"): "2250", W("type"): "pct"})
        tc.append(_mk_glossary_para(hdr_txt, apply_rtl=apply_rtl, bold=True, jc="center"))

    tr2 = etree.SubElement(tbl, W("tr"))
    for _ in headers:
        tc = etree.SubElement(tr2, W("tc"))
        etree.SubElement(etree.SubElement(tc, W("tcPr")), W("tcW"), {W("w"): "2250", W("type"): "pct"})
        tc.append(_mk_glossary_para("ערך" if apply_rtl else "Value", apply_rtl=apply_rtl, jc="center"))

    return [cap, tbl, _mk_glossary_para()]


def _build_custom_yaml_box_block(bspec, apply_rtl: bool) -> etree._Element:
    """Build a starter 2-row 1-col table for a declarative custom YAML box."""
    tbl = etree.Element(W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblStyle"), {W("val"): bspec.word_table_style})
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
        etree.SubElement(tblPr, W("bidiVisual"))

    pref = bspec.title_prefix_he if apply_rtl else bspec.title_prefix_en
    if apply_rtl:
        title_txt = f"{pref} 1: כותרת" if pref else "כותרת"
        body_txt = "תוכן התיבה..."
    else:
        title_txt = f"{pref} 1: Title" if pref else "Title"
        body_txt = "Box content..."

    tr1 = etree.SubElement(tbl, W("tr"))
    etree.SubElement(etree.SubElement(tr1, W("trPr")), W("tblHeader"))
    tc1 = etree.SubElement(tr1, W("tc"))
    etree.SubElement(etree.SubElement(tc1, W("tcPr")), W("tcW"), {W("w"): "5000", W("type"): "pct"})
    tc1.append(_mk_glossary_para(title_txt, apply_rtl=apply_rtl, bold=True))

    tr2 = etree.SubElement(tbl, W("tr"))
    tc2 = etree.SubElement(tr2, W("tc"))
    etree.SubElement(etree.SubElement(tc2, W("tcPr")), W("tcW"), {W("w"): "5000", W("type"): "pct"})
    tc2.append(_mk_glossary_para(body_txt, apply_rtl=apply_rtl))
    return tbl


def _harvest_styles_from_docx(docx_path: str,
                              target_styles_root: etree._Element,
                              base_tbl_style: str,
                              prefix_filter=None,
                              exact_ids=None) -> int:
    """Copy matching <w:style> definitions from an edited .docx template into `target_styles_root`."""
    if not docx_path or not os.path.isfile(docx_path):
        return 0
    copied = 0
    try:
        with zipfile.ZipFile(docx_path, "r") as z:
            if "word/styles.xml" not in z.namelist():
                return 0
            src_root = parse_xml(z.read("word/styles.xml"))
            for st in src_root.findall(W("style")):
                sid = st.get(W("styleId")) or ""
                if not sid:
                    continue
                matched = False
                if exact_ids and sid in exact_ids:
                    matched = True
                elif prefix_filter and any(sid.startswith(p) for p in prefix_filter):
                    matched = True
                if not matched:
                    continue
                clone = st.__copy__()
                if clone.get(W("type")) == "table":
                    based = clone.find(W("basedOn"))
                    if based is not None:
                        based.set(W("val"), base_tbl_style)
                upsert_style(target_styles_root, clone)
                copied += 1
    except Exception:
        pass
    return copied


def _make_doc_part(name: str, gallery: str, body_elements: List[etree._Element], *,
                   behavior: str = "content", description: str = "") -> etree._Element:
    dp = etree.Element(W("docPart"))
    dpPr = etree.SubElement(dp, W("docPartPr"))
    etree.SubElement(dpPr, W("name"), {W("val"): name})
    cat = etree.SubElement(dpPr, W("category"))
    etree.SubElement(cat, W("name"), {W("val"): "DocumentConversion"})
    etree.SubElement(cat, W("gallery"), {W("val"): gallery})
    behs = etree.SubElement(dpPr, W("behaviors"))
    etree.SubElement(behs, W("behavior"), {W("val"): behavior})
    if description:
        etree.SubElement(dpPr, W("description"), {W("val"): description})
    guid_val = "{" + str(uuid.uuid5(uuid.NAMESPACE_DNS, f"DocumentConversion.{gallery}.{name}")).upper() + "}"
    etree.SubElement(dpPr, W("guid"), {W("val"): guid_val})

    dpBody = etree.SubElement(dp, W("docPartBody"))
    for el in body_elements:
        dpBody.append(el)
    return dp


def build_building_blocks_dotx(output_path: Optional[str] = None,
                               extra_style_dirs: Optional[List[str]] = None,
                               template_dir: Optional[str] = None) -> str:
    """Create `templates/DocumentConversion_BuildingBlocks.dotx` with 1-click Quick Parts & Quick Tables.

    Harvests live style definitions from the current `.docx` templates in `template_dir`
    (default `TEMPLATES_DIR`) AND any declarative custom YAML styles (`styles/*.yaml` or
    `extra_style_dirs`) so user template edits & custom boxes carry directly into Word's
    Quick Tables and Quick Parts galleries.
    """
    tdir = template_dir or TEMPLATES_DIR
    target = output_path or os.path.join(tdir, BUILDING_BLOCKS_FILENAME)
    base_docx = os.path.join(tdir, "template_english.docx")
    if not os.path.isfile(base_docx):
        base_docx = os.path.join(TEMPLATES_DIR, "template_english.docx")
    if not os.path.isfile(base_docx):
        raise FileNotFoundError(f"Base template not found: {base_docx}")

    os.makedirs(os.path.dirname(os.path.abspath(target)), exist_ok=True)
    tmp_path = target + ".tmp.dotx"

    try:
        with zipfile.ZipFile(base_docx, "r") as zin:
            styles_root = parse_xml(zin.read("word/styles.xml"))
            base_tbl = detect_default_table_style(styles_root)

            # 1. Seed stock Review + IPhO + EquationNumbered styles as fallbacks
            for st in build_review_styles(base_tbl, apply_rtl=False) + build_ipho_styles(base_tbl, apply_rtl=True):
                upsert_style(styles_root, st)

            # 2. Overlay live user-edited styles from the active .docx templates
            for fname, prefixes in (
                ("template_review_hebrew.docx", ("Review_",)),
                ("template_review_english.docx", ("Review_",)),
                ("template_ipho_hebrew.docx", ("IPhO_",)),
                ("template_hebrew.docx", None),
                ("template_english.docx", None),
            ):
                _harvest_styles_from_docx(
                    os.path.join(tdir, fname),
                    styles_root,
                    base_tbl,
                    prefix_filter=prefixes,
                    exact_ids={"EquationNumbered"},
                )

            # 3. Discover custom YAML styles and harvest or synthesize their styles
            from ..custom_styles.yaml_loader import discover_custom_styles
            from .templates import resolve_template_path
            custom_styles = discover_custom_styles(extra_dirs=extra_style_dirs)
            existing_sids = {st.get(W("styleId")) for st in styles_root.findall(W("style")) if st.get(W("styleId"))}

            for cname, cspec in custom_styles.items():
                wanted_ids = {b.word_table_style for b in cspec.boxes} | {p.word_style for p in cspec.paragraphs}
                spec_dir = os.path.dirname(cspec.source_path) if cspec.source_path else None
                cand_tpls = []
                if cspec.template:
                    if "{lang}" in cspec.template:
                        for lsuf in ("english", "hebrew"):
                            cand_tpls.append(cspec.template.format(lang=lsuf))
                    else:
                        cand_tpls.append(cspec.template)
                for cand_name in cand_tpls:
                    for sdir in [tdir, spec_dir, TEMPLATES_DIR]:
                        if not sdir:
                            continue
                        p = os.path.join(sdir, cand_name) if os.path.isfile(os.path.join(sdir, cand_name)) else resolve_template_path(cand_name, sdir)
                        if p and os.path.isfile(p):
                            _harvest_styles_from_docx(p, styles_root, base_tbl, exact_ids=wanted_ids)
                existing_sids = {st.get(W("styleId")) for st in styles_root.findall(W("style")) if st.get(W("styleId"))}
                for bspec in cspec.boxes:
                    if bspec.word_table_style not in existing_sids:
                        upsert_style(
                            styles_root,
                            _make_two_row_box_table_style(
                                bspec.word_table_style,
                                f"{cname.title()} {bspec.latex_env}",
                                border_color=bspec.fallback_border,
                                title_bg=bspec.fallback_title_bg,
                                body_bg=bspec.fallback_body_bg,
                                title_text=bspec.fallback_title_text,
                                based_on=base_tbl,
                            ),
                        )
                        existing_sids.add(bspec.word_table_style)

            merged_styles_bytes = serialize_xml(styles_root)

            # Build glossary/document.xml
            gloss = etree.Element(W("glossaryDocument"), nsmap={"w": W_NS, "m": M_NS})
            doc_parts = etree.SubElement(gloss, W("docParts"))

            # Equations (appear in Insert -> Equation AND Quick Parts / AutoText)
            doc_parts.append(_make_doc_part(
                "Numbered Equation",
                "eq",
                [_build_numbered_equation_block()],
                behavior="p",
                description="Centered equation with right-aligned automatic SEQ Equation number",
            ))
            doc_parts.append(_make_doc_part(
                "Numbered Equation (Quick Part)",
                "docParts",
                [_build_numbered_equation_block()],
                behavior="p",
                description="Centered equation with right-aligned automatic SEQ Equation number",
            ))

            # Figure & Table Caption helpers
            doc_parts.append(_make_doc_part(
                "Figure + Caption (English)",
                "docParts",
                _build_figure_caption_block(apply_rtl=False),
                description="Centered figure placeholder with dynamic SEQ Figure caption",
            ))
            doc_parts.append(_make_doc_part(
                "Figure + Caption (Hebrew)",
                "docParts",
                _build_figure_caption_block(apply_rtl=True),
                description="Centered RTL figure placeholder with dynamic SEQ Figure caption",
            ))
            doc_parts.append(_make_doc_part(
                "Table + Caption (English)",
                "tbls",
                _build_table_caption_block(apply_rtl=False),
                description="Dynamic SEQ Table caption with starter 2x2 table",
            ))
            doc_parts.append(_make_doc_part(
                "Table + Caption (Hebrew)",
                "tbls",
                _build_table_caption_block(apply_rtl=True),
                description="Dynamic RTL SEQ Table caption with starter 2x2 table",
            ))

            # IPhO Question Boxes & Rubrics (Red, Blue, Gray)
            doc_parts.append(_make_doc_part(
                "IPhO Question Box (Hebrew)",
                "tbls",
                [_build_ipho_qbox_block(apply_rtl=True), _mk_glossary_para()],
                description="3-column RTL IPhO Question Box",
            ))
            doc_parts.append(_make_doc_part(
                "IPhO Question Box (English)",
                "tbls",
                [_build_ipho_qbox_block(apply_rtl=False), _mk_glossary_para()],
                description="3-column LTR IPhO Question Box",
            ))
            for r_color, r_label in (("red", ""), ("blue", " - Blue"), ("gray", " - Gray")):
                doc_parts.append(_make_doc_part(
                    f"IPhO Marking Scheme{r_label} (Hebrew)",
                    "tbls",
                    [_build_ipho_rubric_block(apply_rtl=True, color_name=r_color), _mk_glossary_para()],
                    description=f"2-column RTL IPhO Marking Scheme rubric ({r_color})",
                ))
                doc_parts.append(_make_doc_part(
                    f"IPhO Marking Scheme{r_label} (English)",
                    "tbls",
                    [_build_ipho_rubric_block(apply_rtl=False, color_name=r_color), _mk_glossary_para()],
                    description=f"2-column LTR IPhO Marking Scheme rubric ({r_color})",
                ))

            # All 5 Review Boxes (LTR + RTL Hebrew)
            labels = {
                "summarybox": "Review - Summary Box",
                "examplebox": "Review - Example Box",
                "ideabox": "Review - Idea Box",
                "remarkbox": "Review - Remark Box",
                "warningbox": "Review - Warning Box",
            }
            for env_name, sid in REVIEW_BOX_WORD_STYLES.items():
                lbl = labels[env_name]
                doc_parts.append(_make_doc_part(
                    lbl,
                    "tbls",
                    [_build_review_box_block(env_name, sid, apply_rtl=False), _mk_glossary_para()],
                    description=f"Olympiad Review {env_name} (LTR)",
                ))
                doc_parts.append(_make_doc_part(
                    f"{lbl} (Hebrew)",
                    "tbls",
                    [_build_review_box_block(env_name, sid, apply_rtl=True), _mk_glossary_para()],
                    description=f"Olympiad Review {env_name} (RTL Hebrew)",
                ))

            # Custom YAML style boxes
            for cname, cspec in custom_styles.items():
                for bspec in cspec.boxes:
                    if bspec.title_prefix_en or not bspec.title_prefix_he:
                        doc_parts.append(_make_doc_part(
                            f"{cname.title()} - {bspec.latex_env}",
                            "tbls",
                            [_build_custom_yaml_box_block(bspec, apply_rtl=False), _mk_glossary_para()],
                            description=f"Custom style {cname}: {bspec.latex_env} (LTR)",
                        ))
                    if bspec.title_prefix_he:
                        doc_parts.append(_make_doc_part(
                            f"{cname.title()} - {bspec.latex_env} (Hebrew)",
                            "tbls",
                            [_build_custom_yaml_box_block(bspec, apply_rtl=True), _mk_glossary_para()],
                            description=f"Custom style {cname}: {bspec.latex_env} (RTL Hebrew)",
                        ))

            glossary_doc_bytes = serialize_xml(gloss)

            # Minimal clean body for the .dotx main document
            doc_root = parse_xml(zin.read("word/document.xml"))
            body = doc_root.find(W("body"))
            sect_pr = body.find(W("sectPr")) if body is not None else None
            if body is not None:
                body.clear()
                body.append(_mk_glossary_para(
                    "DocumentConversion Word Building Blocks template. "
                    "Place in %APPDATA%\\Microsoft\\Word\\STARTUP\\ to enable 1-click Quick Parts, "
                    "Quick Tables, and Numbered Equations in all Word documents."
                ))
                if sect_pr is not None:
                    body.append(sect_pr)
            doc_bytes = serialize_xml(doc_root)

            # Update [Content_Types].xml for .dotx + glossary parts
            ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
            ct_ns = ct_root.tag.split("}")[0].strip("{")
            dotx_main_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
            glossary_doc_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml"
            styles_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"

            found_parts = set()
            for ov in ct_root.findall(f"{{{ct_ns}}}Override"):
                pname = ov.get("PartName")
                found_parts.add(pname)
                if pname == "/word/document.xml":
                    ov.set("ContentType", dotx_main_ct)
            if "/word/glossary/document.xml" not in found_parts:
                etree.SubElement(ct_root, f"{{{ct_ns}}}Override", {
                    "PartName": "/word/glossary/document.xml",
                    "ContentType": glossary_doc_ct,
                })
            if "/word/glossary/styles.xml" not in found_parts:
                etree.SubElement(ct_root, f"{{{ct_ns}}}Override", {
                    "PartName": "/word/glossary/styles.xml",
                    "ContentType": styles_ct,
                })
            ct_bytes = etree.tostring(ct_root, xml_declaration=True, encoding="utf-8", standalone=True)

            # Update word/_rels/document.xml.rels to reference glossary/document.xml
            rels_root = etree.fromstring(zin.read("word/_rels/document.xml.rels"))
            rel_ns = rels_root.tag.split("}")[0].strip("{")
            existing_rids = {r.get("Id") for r in rels_root}
            gloss_rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument"
            if not any(r.get("Type") == gloss_rel_type for r in rels_root):
                idx = 1
                while f"rId{idx}" in existing_rids:
                    idx += 1
                etree.SubElement(rels_root, f"{{{rel_ns}}}Relationship", {
                    "Id": f"rId{idx}",
                    "Type": gloss_rel_type,
                    "Target": "glossary/document.xml",
                })
            rels_bytes = etree.tostring(rels_root, xml_declaration=True, encoding="utf-8", standalone=True)

            # Create word/glossary/_rels/document.xml.rels -> styles.xml
            gloss_rels_root = etree.Element("Relationships", nsmap={None: REL_NS})
            etree.SubElement(gloss_rels_root, "Relationship", {
                "Id": "rId1",
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
                "Target": "styles.xml",
            })
            gloss_rels_bytes = etree.tostring(gloss_rels_root, xml_declaration=True, encoding="utf-8", standalone=True)

            with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.namelist():
                    if item == "word/styles.xml":
                        zout.writestr(item, merged_styles_bytes)
                    elif item == "word/document.xml":
                        zout.writestr(item, doc_bytes)
                    elif item == "[Content_Types].xml":
                        zout.writestr(item, ct_bytes)
                    elif item == "word/_rels/document.xml.rels":
                        zout.writestr(item, rels_bytes)
                    else:
                        zout.writestr(item, zin.read(item))
                zout.writestr("word/glossary/document.xml", glossary_doc_bytes)
                zout.writestr("word/glossary/styles.xml", merged_styles_bytes)
                zout.writestr("word/glossary/_rels/document.xml.rels", gloss_rels_bytes)

        os.replace(tmp_path, target)
        return target
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.unlink(tmp_path)
            except OSError:
                pass
        raise


def get_word_startup_dir() -> str:
    """Return the default Microsoft Word STARTUP directory on Windows."""
    appdata = os.environ.get("APPDATA") or os.path.expanduser(r"~\AppData\Roaming")
    return os.path.join(appdata, "Microsoft", "Word", "STARTUP")


def install_word_building_blocks(target_dir: Optional[str] = None, uninstall: bool = False) -> str:
    """Install (or uninstall) DocumentConversion_BuildingBlocks.dotx into Word's STARTUP folder."""
    startup_dir = target_dir or get_word_startup_dir()
    dest = os.path.join(startup_dir, BUILDING_BLOCKS_FILENAME)

    if uninstall:
        if os.path.isfile(dest):
            os.unlink(dest)
        return dest

    src = os.path.join(TEMPLATES_DIR, BUILDING_BLOCKS_FILENAME)
    if not os.path.isfile(src):
        build_building_blocks_dotx(src)
    os.makedirs(startup_dir, exist_ok=True)
    shutil.copy2(src, dest)
    return dest


def sync_word_building_blocks(extra_style_dirs: Optional[List[str]] = None,
                              template_dir: Optional[str] = None,
                              output_path: Optional[str] = None,
                              target_dir: Optional[str] = None,
                              force_install: bool = False,
                              install_if_present: bool = True) -> Dict[str, object]:
    """Sync edits from existing `.docx` templates and YAML custom styles into `.dotx`.

    Unlike `rebuild_all_templates()`, this does NOT overwrite user edits inside
    `templates/template_*.docx` — it reads their live styles into
    `DocumentConversion_BuildingBlocks.dotx` and updates Word's STARTUP copy if installed
    (or when `force_install=True`).
    """
    dotx_path = build_building_blocks_dotx(
        output_path=output_path,
        extra_style_dirs=extra_style_dirs,
        template_dir=template_dir,
    )
    with zipfile.ZipFile(dotx_path, "r") as z:
        g_root = parse_xml(z.read("word/glossary/document.xml"))
        block_count = len(list(g_root.iter(W("docPart"))))

    startup_dir = target_dir or get_word_startup_dir()
    dest = os.path.join(startup_dir, BUILDING_BLOCKS_FILENAME)
    installed_path = None
    if force_install or (install_if_present and os.path.isfile(dest)):
        os.makedirs(startup_dir, exist_ok=True)
        shutil.copy2(dotx_path, dest)
        installed_path = dest

    return {
        "dotx_path": dotx_path,
        "installed_path": installed_path,
        "block_count": block_count,
    }


def rebuild_all_templates() -> List[str]:
    """Update all 5 bundled .docx templates and rebuild DocumentConversion_BuildingBlocks.dotx."""
    from ..converters.tex2docx.postprocessor import build_ipho_header_xml, build_review_header_xml

    updated: List[str] = []

    # 1. General templates: add EquationNumbered style
    for fname in ("template_english.docx", "template_hebrew.docx"):
        p = os.path.join(TEMPLATES_DIR, fname)
        if os.path.isfile(p):
            _patch_template_docx(p, [make_equation_numbered_style()])
            updated.append(p)

    # 2. IPhO Hebrew template: named paragraph, char & table styles + tokenized header
    ipho_p = os.path.join(TEMPLATES_DIR, "template_ipho_hebrew.docx")
    if os.path.isfile(ipho_p):
        ipho_hdr = build_ipho_header_xml(
            {
                "qprefix": "{{QPREFIX}}",
                "qnumber": "{{QNUMBER}}",
                "languagever": "{{LANGUAGEVER}}",
                "examtype": "{{EXAMTYPE}}",
                "olympiadname": "{{OLYMPIADNAME}}",
            },
            apply_rtl=True,
        )
        _patch_template_docx(ipho_p, build_ipho_styles(apply_rtl=True), header_xml_bytes=ipho_hdr)
        updated.append(ipho_p)

    # 3. Review templates (English & Hebrew): named Review styles + tokenized headers
    for fname, rtl in (("template_review_english.docx", False), ("template_review_hebrew.docx", True)):
        rp = os.path.join(TEMPLATES_DIR, fname)
        if os.path.isfile(rp):
            rev_hdr = build_review_header_xml({"org": "{{ORG}}", "title": "{{TITLE}}"}, apply_rtl=rtl)
            _patch_template_docx(rp, build_review_styles(apply_rtl=rtl), header_xml_bytes=rev_hdr)
            updated.append(rp)

    # 4. Companion Building Blocks .dotx
    dotx_p = build_building_blocks_dotx(os.path.join(TEMPLATES_DIR, BUILDING_BLOCKS_FILENAME))
    updated.append(dotx_p)
    return updated
