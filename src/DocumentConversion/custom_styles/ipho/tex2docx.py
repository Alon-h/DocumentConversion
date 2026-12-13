"""
IPhO LaTeX -> Word (DOCX) transformation handlers (v1.1).

Supports:
- \\iphoTitle, \\iphoPart, \\iphoqbox, \\begin{iphoqblock}, \\begin{iphoSolution}
- v1.1 Marking Scheme / Rubric tables (\\begin{iphomarkingscheme},
  \\iphomarkitem, \\iphomarkrow, \\iphomarksection, \\setrubriccolor{red|blue|gray})
- Balanced-brace parsing so nested math (\\frac{}{}, etc.) works reliably
- Proper cell margins (tcMar), RTL/LTR column ordering, and <w:bidi/> on Hebrew QBox bodies
"""

import re
from typing import Dict, List, Tuple, Optional
from lxml import etree

from ...config import W
from .styles import (
    COLOR_IPHO_BLUE, COLOR_QBOX_BG, COLOR_UNASSIGNED_RED,
    WORD_STYLE_TITLE, WORD_STYLE_PART, WORD_STYLE_SOLUTION,
    WORD_TBL_STYLE_QBOX, WORD_TBL_STYLE_RUBRIC, WORD_STYLE_RUBRIC_SEC,
    WORD_STYLE_UNASSIGNED_PTS,
    get_rubric_palette, parse_points, format_points_label, format_part_points,
    part_number_to_letter,
)
from ...core.docx_utils import parse_xml, serialize_xml, get_max_existing_bookmark_id
from ...core.tex_utils import extract_balanced_group, parse_latex_command_args

# ---------------------------------------------------------------------------
# Header metadata extraction & Preprocessing markers
# ---------------------------------------------------------------------------
MARKER_TITLE_START = "IPHOTITLESTART"
MARKER_TITLE_END = "IPHOTITLEEND"
MARKER_PART_PREFIX = "IPHOPARTMARKER"
MARKER_QBOX_START = "IPHOQBOXSTART"
MARKER_QBOX_END = "IPHOQBOXEND"
MARKER_SOL_PREFIX = "IPHOSOLMARKER"
MARKER_RUBRIC_START = "IPHORUBRICSTART"
MARKER_RUBRIC_SEC = "IPHORUBRICSEC"
MARKER_RUBRIC_ITEM = "IPHORUBRICITEM"
MARKER_RUBRIC_END = "IPHORUBRICEND"


def extract_ipho_header_metadata(tex: str) -> dict:
    """Extract \\qprefix, \\qnumber, \\examtype, \\olympiadname, \\languagever from raw LaTeX."""
    meta = {
        "qprefix": "Q",
        "qnumber": "1",
        "examtype": "תאוריה",
        "olympiadname": "האולימפיאדה הישראלית לפיזיקה",
        "languagever": "עברית",
    }
    for key in ("qprefix", "qnumber", "examtype", "olympiadname", "languagever"):
        m = re.search(rf"\\{key}\s*\{{", tex)
        if m:
            grp = extract_balanced_group(tex, m.end() - 1, "{", "}")
            if grp:
                meta[key] = grp[0].strip()
    return meta


def _iter_ipho_events(body: str):
    """Scan LaTeX body sequentially using balanced-brace parsing for all IPhO constructs.

    Yields tuples: (kind, start, end, data_dict)
    """
    token_re = re.compile(
        r"\\(iphoTitle|iphoPart|iphoqbox|setrubriccolor)(?![A-Za-z@])"
        r"|\\begin\{(iphoqblock|iphoSolution|iphomarkingscheme)\}"
    )
    i = 0
    n = len(body)
    while i < n:
        m = token_re.search(body, i)
        if not m:
            break
        cmd = m.group(1)
        env = m.group(2)

        if cmd == "setrubriccolor":
            parsed = parse_latex_command_args(body, m.end(), num_mandatory=1)
            if parsed:
                _, args, end = parsed
                yield ("rubriccolor", m.start(), end, {"color": args[0].strip()})
                i = end
                continue

        elif cmd == "iphoTitle":
            parsed = parse_latex_command_args(body, m.end(), num_mandatory=1, allow_optional=True)
            if parsed:
                opt, args, end = parsed
                yield ("title", m.start(), end, {"num": opt or "", "text": args[0].strip()})
                i = end
                continue

        elif cmd == "iphoPart":
            parsed = parse_latex_command_args(body, m.end(), num_mandatory=1)
            if parsed:
                _, args, end = parsed
                yield ("part", m.start(), end, {"text": args[0].strip()})
                i = end
                continue

        elif cmd == "iphoqbox":
            parsed = parse_latex_command_args(body, m.end(), num_mandatory=2, allow_optional=True)
            if parsed:
                opt, args, end = parsed
                yield ("qbox", m.start(), end, {"lbl": opt, "pts": args[0].strip(), "content": args[1].strip()})
                i = end
                continue

        elif env == "iphoqblock":
            parsed = parse_latex_command_args(body, m.end(), num_mandatory=1, allow_optional=True)
            end_tag = r"\end{iphoqblock}"
            if parsed:
                opt, args, after_args = parsed
                end_idx = body.find(end_tag, after_args)
                if end_idx != -1:
                    yield ("qblock", m.start(), end_idx + len(end_tag), {
                        "lbl": opt,
                        "pts": args[0].strip(),
                        "content": body[after_args:end_idx].strip(),
                    })
                    i = end_idx + len(end_tag)
                    continue

        elif env == "iphoSolution":
            end_tag = r"\end{iphoSolution}"
            end_idx = body.find(end_tag, m.end())
            if end_idx != -1:
                yield ("solution", m.start(), end_idx + len(end_tag), {
                    "content": body[m.end():end_idx].strip(),
                })
                i = end_idx + len(end_tag)
                continue

        elif env == "iphomarkingscheme":
            # Optional title argument [custom title]
            j = m.end()
            while j < n and body[j] in " \t\r\n":
                j += 1
            opt_title = None
            if j < n and body[j] == "[":
                grp = extract_balanced_group(body, j, "[", "]")
                if grp:
                    opt_title, j = grp
            end_tag = r"\end{iphomarkingscheme}"
            end_idx = body.find(end_tag, j)
            if end_idx != -1:
                yield ("marking", m.start(), end_idx + len(end_tag), {
                    "title": opt_title,
                    "content": body[j:end_idx].strip(),
                })
                i = end_idx + len(end_tag)
                continue

        i = m.end()


def _parse_rubric_rows(content: str) -> List[Tuple[str, str, str]]:
    """Parse \\iphomarksection{title}, \\iphomarkitem{crit}{pts}, and \\iphomarkrow{pts}{crit}."""
    rows: List[Tuple[str, str, str]] = []
    pat = re.compile(r"\\(iphomarksection|iphomarkitem|iphomarkrow)(?![A-Za-z@])")
    i = 0
    while i < len(content):
        m = pat.search(content, i)
        if not m:
            break
        cmd = m.group(1)
        if cmd == "iphomarksection":
            parsed = parse_latex_command_args(content, m.end(), num_mandatory=1)
            if parsed:
                _, args, end = parsed
                rows.append(("sec", args[0].strip(), ""))
                i = end
                continue
        elif cmd == "iphomarkitem":
            parsed = parse_latex_command_args(content, m.end(), num_mandatory=2)
            if parsed:
                _, args, end = parsed
                rows.append(("item", args[0].strip(), args[1].strip()))
                i = end
                continue
        elif cmd == "iphomarkrow":
            parsed = parse_latex_command_args(content, m.end(), num_mandatory=2)
            if parsed:
                _, args, end = parsed
                # LyX swaps argument order: \iphomarkrow{pts}{crit}
                rows.append(("item", args[1].strip(), args[0].strip()))
                i = end
                continue
        i = m.end()
    return rows


def preprocess_ipho_tex(tex: str, lang: str = "hebrew") -> str:
    """Preprocess IPhO LaTeX commands into Pandoc-safe markers using balanced-brace parsing."""
    is_heb = (lang or "hebrew").lower() == "hebrew"

    # Extract document-wide rubric color if set in preamble
    rubric_color = "red"
    preamble = tex.split(r"\begin{document}", 1)[0] if r"\begin{document}" in tex else ""
    m_rc = re.search(r"\\setrubriccolor\{([^}]+)\}", preamble)
    if m_rc:
        rubric_color = m_rc.group(1).strip().lower()

    events = list(_iter_ipho_events(tex))

    # Pass 1: compute part totals, exam total, and deterministic point bookmark names
    exam_total = 0.0
    part_points: List[float] = []
    part_bkmk_lists: List[List[str]] = []
    cur_part_pts = 0.0
    cur_part_bkmks: List[str] = []
    part_seen = False
    p_cnt = 0
    q_cnt = 0
    cur_letter = "A"

    for kind, _s, _e, data in events:
        if kind == "part":
            if part_seen:
                part_points.append(cur_part_pts)
                part_bkmk_lists.append(cur_part_bkmks)
            part_seen = True
            p_cnt += 1
            q_cnt = 0
            cur_letter = part_number_to_letter(p_cnt)
            cur_part_pts = 0.0
            cur_part_bkmks = []
        elif kind in ("qbox", "qblock"):
            pts_val, _ = parse_points(data["pts"])
            cur_part_pts += pts_val
            exam_total += pts_val
            if data["lbl"]:
                safe_lbl = re.sub(r"[^A-Za-z0-9]", "_", data["lbl"].strip())
                q_bm = f"PTS_{safe_lbl}"
            else:
                q_cnt += 1
                q_bm = f"PTS_{cur_letter}_{q_cnt}"
            cur_part_bkmks.append(q_bm)
    if part_seen:
        part_points.append(cur_part_pts)
        part_bkmk_lists.append(cur_part_bkmks)

    part_total_bkmks = [f"PART_PTS_{part_number_to_letter(i + 1)}" for i in range(len(part_points))]

    # Pass 2: replace each event sequentially
    out: List[str] = []
    last_pos = 0
    part_idx = 0
    q_idx = 0
    current_part_letter = "A"
    current_q_label = "A.1"

    for kind, start, end, data in events:
        if start < last_pos:
            continue
        out.append(tex[last_pos:start])

        if kind == "rubriccolor":
            rubric_color = data["color"].lower()

        elif kind == "title":
            title_text = data["text"]
            pts_disp = format_part_points(exam_total, lang)
            full_title = f"{title_text} ({pts_disp})" if (exam_total > 0 or part_total_bkmks) else title_text
            sum_expr = "+".join(part_total_bkmks)
            formula_tok = f" PTSFORMULA_EXAM_{sum_expr}_VAL_{exam_total:g}X" if sum_expr else ""
            out.append(f"\n\n\\section*{{{MARKER_TITLE_START} {full_title} {MARKER_TITLE_END}{formula_tok}}}\n\n")

        elif kind == "part":
            part_idx += 1
            q_idx = 0
            current_part_letter = part_number_to_letter(part_idx)
            total_pts = part_points[part_idx - 1] if (part_idx - 1 < len(part_points)) else 0.0
            pts_str = format_part_points(total_pts, lang)
            heading_text = (
                f"חלק {current_part_letter} - {data['text']} ({pts_str})"
                if is_heb else
                f"Part {current_part_letter} - {data['text']} ({pts_str})"
            )
            bkmks_for_part = part_bkmk_lists[part_idx - 1] if (part_idx - 1 < len(part_bkmk_lists)) else []
            part_bm = part_total_bkmks[part_idx - 1] if (part_idx - 1 < len(part_total_bkmks)) else f"PART_PTS_{current_part_letter}"
            sum_expr = "+".join(bkmks_for_part)
            formula_tok = f" PTSFORMULA_{part_bm}_SUM_{sum_expr}_VAL_{total_pts:g}X" if sum_expr else ""
            out.append(f"\n\n\\subsection*{{{MARKER_PART_PREFIX}_{current_part_letter}X {heading_text}{formula_tok}}}\n\n")

        elif kind in ("qbox", "qblock"):
            if data["lbl"]:
                current_q_label = data["lbl"].strip()
                safe_lbl = re.sub(r"[^A-Za-z0-9]", "_", current_q_label)
                q_bm = f"PTS_{safe_lbl}"
            else:
                q_idx += 1
                current_q_label = f"{current_part_letter}.{q_idx}"
                q_bm = f"PTS_{current_part_letter}_{q_idx}"
            pts_val, pts_disp = parse_points(data["pts"])
            pts_label, is_red = format_points_label(pts_val, lang)
            red_flag = "1" if is_red else "0"
            marker_start = f"{MARKER_QBOX_START}_LBL_{current_q_label}_PTS_{pts_label}_RED_{red_flag}X QBOXBM_{q_bm}_RAW_{pts_disp}X"
            out.append(f"\n\n{marker_start}\n\n{data['content']}\n\n{MARKER_QBOX_END}\n\n")

        elif kind == "solution":
            header = (
                f"פתרון סעיף {current_q_label}:"
                if is_heb else
                f"Solution {current_q_label}:"
            )
            out.append(f"\n\n\\subsubsection*{{{MARKER_SOL_PREFIX} {header}}}\n\n{data['content']}\n\n")

        elif kind == "marking":
            default_title = (
                f"מחוון סעיף {current_q_label}"
                if is_heb else
                f"Marking Scheme {current_q_label}"
            )
            r_title = (data["title"] or default_title).strip()
            pts_hdr = "נקודות" if is_heb else "Points"
            rows = _parse_rubric_rows(data["content"])

            block_lines = [
                f"\n\n{MARKER_RUBRIC_START}_COLOR_{rubric_color}_PTSHDR_{pts_hdr}X",
                f"\n\n{r_title}\n\n",
            ]
            for rkind, rtext, rpts in rows:
                if rkind == "sec":
                    block_lines.append(f"\n\n{MARKER_RUBRIC_SEC} {rtext}\n\n")
                else:
                    block_lines.append(f"\n\n{MARKER_RUBRIC_ITEM}_PTS_{rpts}X\n\n{rtext}\n\n")
            block_lines.append(f"\n\n{MARKER_RUBRIC_END}\n\n")
            out.append("".join(block_lines))

        last_pos = end

    out.append(tex[last_pos:])
    return "".join(out)


# ---------------------------------------------------------------------------
# DOCX Post-processing: XML Table Builders
# ---------------------------------------------------------------------------

def _add_cell_margins(tcPr: etree._Element, top=80, bottom=80, left=120, right=120):
    tcMar = etree.SubElement(tcPr, W("tcMar"))
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = etree.SubElement(tcMar, W(side))
        el.set(W("w"), str(val))
        el.set(W("type"), "dxa")


def _ensure_para_bidi(p_elem: etree._Element):
    ppr = p_elem.find(W("pPr"))
    if ppr is None:
        ppr = etree.Element(W("pPr"))
        p_elem.insert(0, ppr)
    if ppr.find(W("bidi")) is None:
        etree.SubElement(ppr, W("bidi"))


def _build_qbox_table(paragraphs_xml: List[etree._Element],
                      lbl: str,
                      pts_label: str,
                      is_red: bool,
                      apply_rtl: bool,
                      pts_bkmk: Optional[str] = None,
                      raw_pts: Optional[str] = None,
                      bkmk_id: Optional[int] = None,
                      table_style_id: Optional[str] = None,
                      unassigned_char_style: Optional[str] = None) -> etree._Element:
    """Build a 1-row, 3-column styled IPhO Question Box table.

    Logical column order is [Label, Question Body, Points]:
    - In Hebrew RTL (bidiVisual present): Word renders Label on RIGHT, Body in CENTER,
      Points on LEFT (matching ipho_olympiad_style.sty!).
    - In English LTR (no bidiVisual): Word renders Label on LEFT, Body in CENTER,
      Points on RIGHT.
    """
    tbl = etree.Element(W("tbl"))

    tblPr = etree.SubElement(tbl, W("tblPr"))
    if table_style_id:
        etree.SubElement(tblPr, W("tblStyle"), {W("val"): table_style_id})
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
            tblPr.append(etree.Element(W("bidiVisual")))
    else:
        jc = etree.SubElement(tblPr, W("jc"))
        jc.set(W("val"), "center")

        tblW = etree.SubElement(tblPr, W("tblW"))
        tblW.set(W("w"), "5000")
        tblW.set(W("type"), "pct")

        shd = etree.SubElement(tblPr, W("shd"))
        shd.set(W("val"), "clear")
        shd.set(W("color"), "auto")
        shd.set(W("fill"), COLOR_QBOX_BG)

        tblBorders = etree.SubElement(tblPr, W("tblBorders"))
        for border_name in ("top", "left", "bottom", "right"):
            b = etree.SubElement(tblBorders, W(border_name))
            b.set(W("val"), "single")
            b.set(W("sz"), "6")
            b.set(W("space"), "0")
            b.set(W("color"), COLOR_IPHO_BLUE)
        for border_name in ("insideH", "insideV"):
            b = etree.SubElement(tblBorders, W(border_name))
            b.set(W("val"), "none")

        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))

    tr = etree.SubElement(tbl, W("tr"))

    # --- Logical Cell 1: Label (Renders RIGHT in RTL, LEFT in LTR) ---
    tc_lbl = etree.SubElement(tr, W("tc"))
    tcPr_lbl = etree.SubElement(tc_lbl, W("tcPr"))
    etree.SubElement(tcPr_lbl, W("tcW"), {W("w"): "600", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_lbl, W("vAlign"), {W("val"): "center"})
        _add_cell_margins(tcPr_lbl)

    p_lbl = etree.SubElement(tc_lbl, W("p"))
    pPr_lbl = etree.SubElement(p_lbl, W("pPr"))
    etree.SubElement(pPr_lbl, W("jc"), {W("val"): "right" if apply_rtl else "left"})
    r_lbl = etree.SubElement(p_lbl, W("r"))
    if not table_style_id:
        rPr_lbl = etree.SubElement(r_lbl, W("rPr"))
        etree.SubElement(rPr_lbl, W("b"))
        etree.SubElement(rPr_lbl, W("bCs"))
        etree.SubElement(rPr_lbl, W("color"), {W("val"): COLOR_IPHO_BLUE})
    t_lbl = etree.SubElement(r_lbl, W("t"))
    t_lbl.text = lbl

    # --- Logical Cell 2: Body (Center) ---
    tc_body = etree.SubElement(tr, W("tc"))
    tcPr_body = etree.SubElement(tc_body, W("tcPr"))
    etree.SubElement(tcPr_body, W("tcW"), {W("w"): "3650", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_body, W("vAlign"), {W("val"): "center"})
        _add_cell_margins(tcPr_body)

    if paragraphs_xml:
        for p in paragraphs_xml:
            if apply_rtl and p.tag == W("p"):
                _ensure_para_bidi(p)
            tc_body.append(p)
    else:
        empty_p = etree.SubElement(tc_body, W("p"))
        if apply_rtl:
            _ensure_para_bidi(empty_p)

    # --- Logical Cell 3: Points (Renders LEFT in RTL, RIGHT in LTR) ---
    tc_pts = etree.SubElement(tr, W("tc"))
    tcPr_pts = etree.SubElement(tc_pts, W("tcPr"))
    etree.SubElement(tcPr_pts, W("tcW"), {W("w"): "750", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_pts, W("vAlign"), {W("val"): "center"})
        _add_cell_margins(tcPr_pts)

    p_pts = etree.SubElement(tc_pts, W("p"))
    pPr_pts = etree.SubElement(p_pts, W("pPr"))
    if apply_rtl:
        etree.SubElement(pPr_pts, W("bidi"))
    etree.SubElement(pPr_pts, W("jc"), {W("val"): "left" if apply_rtl else "right"})

    def _mk_pts_rpr():
        if table_style_id:
            if is_red and unassigned_char_style:
                rpr = etree.Element(W("rPr"))
                etree.SubElement(rpr, W("rStyle"), {W("val"): unassigned_char_style})
                if apply_rtl:
                    etree.SubElement(rpr, W("rtl"))
                return rpr
            if is_red:
                rpr = etree.Element(W("rPr"))
                if apply_rtl:
                    etree.SubElement(rpr, W("rtl"))
                etree.SubElement(rpr, W("color"), {W("val"): COLOR_UNASSIGNED_RED})
                return rpr
            if apply_rtl:
                rpr = etree.Element(W("rPr"))
                etree.SubElement(rpr, W("rtl"))
                return rpr
            return None
        rpr = etree.Element(W("rPr"))
        etree.SubElement(rpr, W("b"))
        etree.SubElement(rpr, W("bCs"))
        if apply_rtl:
            etree.SubElement(rpr, W("rtl"))
        etree.SubElement(rpr, W("color"), {W("val"): COLOR_UNASSIGNED_RED if is_red else "000000"})
        return rpr

    if pts_bkmk and raw_pts is not None and bkmk_id is not None and pts_label.startswith(raw_pts):
        suffix = pts_label[len(raw_pts):]
        etree.SubElement(p_pts, W("bookmarkStart"), {W("id"): str(bkmk_id), W("name"): pts_bkmk})
        r_num = etree.SubElement(p_pts, W("r"))
        rpr_n = _mk_pts_rpr()
        if rpr_n is not None:
            r_num.append(rpr_n)
        t_num = etree.SubElement(r_num, W("t"))
        t_num.text = raw_pts
        etree.SubElement(p_pts, W("bookmarkEnd"), {W("id"): str(bkmk_id)})
        if suffix:
            r_suf = etree.SubElement(p_pts, W("r"))
            rpr_s = _mk_pts_rpr()
            if rpr_s is not None:
                r_suf.append(rpr_s)
            t_suf = etree.SubElement(r_suf, W("t"))
            t_suf.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_suf.text = suffix
    else:
        r_pts = etree.SubElement(p_pts, W("r"))
        rpr_p = _mk_pts_rpr()
        if rpr_p is not None:
            r_pts.append(rpr_p)
        t_pts = etree.SubElement(r_pts, W("t"))
        t_pts.text = pts_label

    return tbl


def _build_rubric_table(title_paras: List[etree._Element],
                        rows_data: List[Tuple[str, str, List[etree._Element]]],
                        pts_header: str,
                        color_name: str,
                        apply_rtl: bool,
                        table_style_id: Optional[str] = None,
                        sec_style_id: Optional[str] = None,
                        sec_shd_fill: Optional[str] = None) -> etree._Element:
    """Build a styled 2-column IPhO v1.1 Marking Scheme / Rubric table.

    Logical columns: [Criteria (82%), Points (18%)].
    With `bidiVisual` in RTL Hebrew, Criteria renders on the right and Points on the left.
    """
    pal = get_rubric_palette(color_name)
    tbl = etree.Element(W("tbl"))

    tblPr = etree.SubElement(tbl, W("tblPr"))
    if table_style_id:
        etree.SubElement(tblPr, W("tblStyle"), {W("val"): table_style_id})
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
            tblPr.append(etree.Element(W("bidiVisual")))
    else:
        etree.SubElement(tblPr, W("jc"), {W("val"): "center"})
        etree.SubElement(tblPr, W("tblW"), {W("w"): "4000", W("type"): "pct"})  # ~80% page width

        tblBorders = etree.SubElement(tblPr, W("tblBorders"))
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = etree.SubElement(tblBorders, W(side))
            b.set(W("val"), "single")
            b.set(W("sz"), "6")
            b.set(W("space"), "0")
            b.set(W("color"), pal["border"])

        if apply_rtl:
            tblPr.append(etree.Element(W("bidiVisual")))

    # --- Header row ---
    tr_hdr = etree.SubElement(tbl, W("tr"))
    trPr = etree.SubElement(tr_hdr, W("trPr"))
    etree.SubElement(trPr, W("tblHeader"))

    # Header cell 1: Rubric title
    tc_h1 = etree.SubElement(tr_hdr, W("tc"))
    tcPr_h1 = etree.SubElement(tc_h1, W("tcPr"))
    etree.SubElement(tcPr_h1, W("tcW"), {W("w"): "4100", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_h1, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["header_bg"]})
        etree.SubElement(tcPr_h1, W("vAlign"), {W("val"): "center"})
        _add_cell_margins(tcPr_h1, top=60, bottom=60, left=100, right=100)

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
                    etree.SubElement(rpr, W("color"), {W("val"): pal["header_text"]})
            tc_h1.append(tp)
    else:
        p_h1 = etree.SubElement(tc_h1, W("p"))
        if apply_rtl:
            _ensure_para_bidi(p_h1)

    # Header cell 2: Points header
    tc_h2 = etree.SubElement(tr_hdr, W("tc"))
    tcPr_h2 = etree.SubElement(tc_h2, W("tcPr"))
    etree.SubElement(tcPr_h2, W("tcW"), {W("w"): "900", W("type"): "pct"})
    if not table_style_id:
        etree.SubElement(tcPr_h2, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): pal["header_bg"]})
        etree.SubElement(tcPr_h2, W("vAlign"), {W("val"): "center"})
        _add_cell_margins(tcPr_h2, top=60, bottom=60, left=80, right=80)

    p_h2 = etree.SubElement(tc_h2, W("p"))
    pPr_h2 = etree.SubElement(p_h2, W("pPr"))
    if apply_rtl:
        etree.SubElement(pPr_h2, W("bidi"))
    etree.SubElement(pPr_h2, W("jc"), {W("val"): "center"})
    r_h2 = etree.SubElement(p_h2, W("r"))
    if table_style_id:
        if apply_rtl:
            rPr_h2 = etree.SubElement(r_h2, W("rPr"))
            etree.SubElement(rPr_h2, W("rtl"))
    else:
        rPr_h2 = etree.SubElement(r_h2, W("rPr"))
        etree.SubElement(rPr_h2, W("b"))
        etree.SubElement(rPr_h2, W("bCs"))
        if apply_rtl:
            etree.SubElement(rPr_h2, W("rtl"))
        etree.SubElement(rPr_h2, W("color"), {W("val"): pal["header_text"]})
    t_h2 = etree.SubElement(r_h2, W("t"))
    t_h2.text = pts_header

    # --- Data rows (sections & items) ---
    for rkind, pts_or_sec, paras in rows_data:
        tr = etree.SubElement(tbl, W("tr"))
        if rkind == "sec":
            tc = etree.SubElement(tr, W("tc"))
            tcPr = etree.SubElement(tc, W("tcPr"))
            etree.SubElement(tcPr, W("gridSpan"), {W("val"): "2"})
            fill_val = sec_shd_fill if (table_style_id and sec_shd_fill) else (pal["sec_bg"] if not table_style_id else None)
            if fill_val:
                etree.SubElement(tcPr, W("shd"), {W("val"): "clear", W("color"): "auto", W("fill"): fill_val})
            if not table_style_id:
                _add_cell_margins(tcPr, top=50, bottom=50, left=100, right=100)
            p_sec = etree.SubElement(tc, W("p"))
            pPr_sec = etree.SubElement(p_sec, W("pPr"))
            if sec_style_id:
                etree.SubElement(pPr_sec, W("pStyle"), {W("val"): sec_style_id})
                if apply_rtl:
                    etree.SubElement(pPr_sec, W("bidi"))
                r_sec = etree.SubElement(p_sec, W("r"))
                if apply_rtl:
                    rPr_sec = etree.SubElement(r_sec, W("rPr"))
                    etree.SubElement(rPr_sec, W("rtl"))
            else:
                if apply_rtl:
                    etree.SubElement(pPr_sec, W("bidi"))
                etree.SubElement(pPr_sec, W("jc"), {W("val"): "center"})
                r_sec = etree.SubElement(p_sec, W("r"))
                rPr_sec = etree.SubElement(r_sec, W("rPr"))
                etree.SubElement(rPr_sec, W("b"))
                etree.SubElement(rPr_sec, W("bCs"))
                if apply_rtl:
                    etree.SubElement(rPr_sec, W("rtl"))
                etree.SubElement(rPr_sec, W("color"), {W("val"): pal["border"]})
            t_sec = etree.SubElement(r_sec, W("t"))
            t_sec.text = pts_or_sec
        else:
            # Cell 1: criterion paragraphs
            tc_c = etree.SubElement(tr, W("tc"))
            tcPr_c = etree.SubElement(tc_c, W("tcPr"))
            etree.SubElement(tcPr_c, W("tcW"), {W("w"): "4100", W("type"): "pct"})
            if not table_style_id:
                etree.SubElement(tcPr_c, W("vAlign"), {W("val"): "center"})
                _add_cell_margins(tcPr_c, top=50, bottom=50, left=100, right=100)
            if paras:
                for p in paras:
                    if apply_rtl and p.tag == W("p"):
                        _ensure_para_bidi(p)
                    tc_c.append(p)
            else:
                p_empty = etree.SubElement(tc_c, W("p"))
                if apply_rtl:
                    _ensure_para_bidi(p_empty)

            # Cell 2: bold centered points
            tc_p = etree.SubElement(tr, W("tc"))
            tcPr_p = etree.SubElement(tc_p, W("tcPr"))
            etree.SubElement(tcPr_p, W("tcW"), {W("w"): "900", W("type"): "pct"})
            if not table_style_id:
                etree.SubElement(tcPr_p, W("vAlign"), {W("val"): "center"})
                _add_cell_margins(tcPr_p, top=50, bottom=50, left=80, right=80)
            p_p = etree.SubElement(tc_p, W("p"))
            pPr_p = etree.SubElement(p_p, W("pPr"))
            etree.SubElement(pPr_p, W("jc"), {W("val"): "center"})
            r_p = etree.SubElement(p_p, W("r"))
            rPr_p = etree.SubElement(r_p, W("rPr"))
            etree.SubElement(rPr_p, W("b"))
            etree.SubElement(rPr_p, W("bCs"))
            t_p = etree.SubElement(r_p, W("t"))
            t_p.text = pts_or_sec

    return tbl


def _inject_sum_formula_into_para(p_elem: etree._Element,
                                  sum_expr: str,
                                  cached_val: str,
                                  bkmk_name: Optional[str],
                                  bkmk_id: int,
                                  apply_rtl: bool,
                                  color_hex: Optional[str]) -> int:
    """Replace the static numeric total inside `(N נקודות)` / `(N points)` in `p_elem`
    with a live Word formula field `{ = PTS_A_1 + ... }` (optionally wrapped in a bookmark).
    Returns the next available bookmark ID.
    """
    bms = [bm.strip() for bm in sum_expr.split("+") if bm.strip()]
    if not bms:
        return bkmk_id
    formula_str = f" = {' + '.join(bms)} "

    # Collect full text & locate `(cached_val <unit>)`
    full_txt = "".join((t.text or "") for t in p_elem.iter(W("t")))
    m = re.search(rf"\(({re.escape(cached_val)})(\s*(?:נקודות|points))\)", full_txt)
    if not m:
        return bkmk_id

    before_txt = full_txt[:m.start(1)]
    unit_and_after = full_txt[m.end(1):]

    # Preserve pPr and template rPr from first run
    first_r = p_elem.find(W("r"))
    base_rpr = first_r.find(W("rPr")) if first_r is not None else None
    ppr = p_elem.find(W("pPr"))
    for ch in list(p_elem):
        if ch is not ppr:
            p_elem.remove(ch)

    def _mk_run(txt=None, fld_type=None, instr=None):
        r = etree.SubElement(p_elem, W("r"))
        rpr = base_rpr.__copy__() if base_rpr is not None else etree.Element(W("rPr"))
        for oc in rpr.findall(W("color")):
            rpr.remove(oc)
        if color_hex:
            etree.SubElement(rpr, W("color"), {W("val"): color_hex})
        r.append(rpr)
        if fld_type:
            etree.SubElement(r, W("fldChar"), {W("fldCharType"): fld_type})
        elif instr is not None:
            it = etree.SubElement(r, W("instrText"))
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = instr
        elif txt is not None:
            t = etree.SubElement(r, W("t"))
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t.text = txt
        return r

    if before_txt:
        _mk_run(txt=before_txt)

    if bkmk_name:
        etree.SubElement(p_elem, W("bookmarkStart"), {W("id"): str(bkmk_id), W("name"): bkmk_name})
        this_bm_id = bkmk_id
        bkmk_id += 1
    else:
        this_bm_id = None

    _mk_run(fld_type="begin")
    _mk_run(instr=formula_str)
    _mk_run(fld_type="separate")
    _mk_run(txt=cached_val)
    _mk_run(fld_type="end")

    if bkmk_name and this_bm_id is not None:
        etree.SubElement(p_elem, W("bookmarkEnd"), {W("id"): str(this_bm_id)})

    if unit_and_after:
        _mk_run(txt=unit_and_after)

    return bkmk_id


def patch_ipho_docx_xml(doc_xml: str,
                        apply_rtl: bool = True,
                        available_styles: Optional[Dict] = None) -> str:
    """Post-process document.xml to convert IPhO markers into styled elements & tables."""
    root = parse_xml(doc_xml)
    body = root.find(W("body"))
    if body is None:
        return doc_xml

    avail = available_styles or {}
    has_title_style = WORD_STYLE_TITLE in avail
    has_part_style = WORD_STYLE_PART in avail
    has_sol_style = WORD_STYLE_SOLUTION in avail
    has_qbox_style = WORD_TBL_STYLE_QBOX in avail
    unassigned_char_style = WORD_STYLE_UNASSIGNED_PTS if WORD_STYLE_UNASSIGNED_PTS in avail else None

    next_bm_id = get_max_existing_bookmark_id(doc_xml) + 1
    new_children = []
    in_qbox = False
    current_qbox_params = {}
    current_qbox_paras = []

    in_rubric = False
    rubric_color = "red"
    rubric_ptshdr = "נקודות" if apply_rtl else "Points"
    rubric_title_paras: List[etree._Element] = []
    rubric_rows: List[Tuple[str, str, List[etree._Element]]] = []
    cur_item_pts: Optional[str] = None
    cur_item_paras: List[etree._Element] = []

    def _flush_rubric_item():
        nonlocal cur_item_pts, cur_item_paras
        if cur_item_pts is not None:
            rubric_rows.append(("item", cur_item_pts, cur_item_paras))
            cur_item_pts = None
            cur_item_paras = []

    def _apply_para_style_clean(p_el: etree._Element, style_id: str, force_center: bool = False):
        ppr = p_el.find(W("pPr"))
        if ppr is None:
            ppr = etree.Element(W("pPr"))
            p_el.insert(0, ppr)
        for tag in (W("pStyle"), W("numPr"), W("jc")):
            for old in ppr.findall(tag):
                ppr.remove(old)
        etree.SubElement(ppr, W("pStyle"), {W("val"): style_id})
        if force_center:
            etree.SubElement(ppr, W("jc"), {W("val"): "center"})
        for r_el in p_el.iter(W("r")):
            rpr = r_el.find(W("rPr"))
            if rpr is not None:
                for tag in (W("color"), W("b"), W("bCs"), W("sz"), W("szCs")):
                    for oc in rpr.findall(tag):
                        rpr.remove(oc)

    for child in list(body):
        text = "".join((t.text or "") for t in child.iter(W("t")))

        # --- Title marker ---
        if MARKER_TITLE_START in text:
            f_m = re.search(r"PTSFORMULA_EXAM_([A-Za-z0-9_+]+)_VAL_([0-9.]+)X", text)
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = re.sub(r"\s*PTSFORMULA_EXAM_[A-Za-z0-9_+]+_VAL_[0-9.]+X", "", t_el.text)
                    t_el.text = t_el.text.replace(MARKER_TITLE_START, "").replace(MARKER_TITLE_END, "").strip()
            if has_title_style:
                _apply_para_style_clean(child, WORD_STYLE_TITLE)
                if f_m:
                    next_bm_id = _inject_sum_formula_into_para(
                        child, f_m.group(1), f_m.group(2), None, next_bm_id, apply_rtl, None
                    )
            else:
                ppr = child.find(W("pPr"))
                if ppr is None:
                    ppr = etree.Element(W("pPr"))
                    child.insert(0, ppr)
                jc = ppr.find(W("jc"))
                if jc is None:
                    jc = etree.SubElement(ppr, W("jc"))
                jc.set(W("val"), "center")
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    for oc in rpr.findall(W("color")):
                        rpr.remove(oc)
                    etree.SubElement(rpr, W("color"), {W("val"): COLOR_IPHO_BLUE})
                if f_m:
                    next_bm_id = _inject_sum_formula_into_para(
                        child, f_m.group(1), f_m.group(2), None, next_bm_id, apply_rtl, COLOR_IPHO_BLUE
                    )
            new_children.append(child)
            continue

        # --- Part marker ---
        if MARKER_PART_PREFIX in text:
            f_m = re.search(r"PTSFORMULA_(PART_PTS_[A-Za-z0-9_]+)_SUM_([A-Za-z0-9_+]+)_VAL_([0-9.]+)X", text)
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = re.sub(r"\s*PTSFORMULA_PART_PTS_[A-Za-z0-9_+]+_SUM_[A-Za-z0-9_+]+_VAL_[0-9.]+X", "", t_el.text)
                    t_el.text = re.sub(rf"{MARKER_PART_PREFIX}_[A-Z0-9]+X\s*", "", t_el.text).strip()
            if has_part_style:
                _apply_para_style_clean(child, WORD_STYLE_PART)
                if f_m:
                    next_bm_id = _inject_sum_formula_into_para(
                        child, f_m.group(2), f_m.group(3), f_m.group(1), next_bm_id, apply_rtl, None
                    )
            else:
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    for oc in rpr.findall(W("color")):
                        rpr.remove(oc)
                    etree.SubElement(rpr, W("color"), {W("val"): COLOR_IPHO_BLUE})
                if f_m:
                    next_bm_id = _inject_sum_formula_into_para(
                        child, f_m.group(2), f_m.group(3), f_m.group(1), next_bm_id, apply_rtl, COLOR_IPHO_BLUE
                    )
            new_children.append(child)
            continue

        # --- Solution marker ---
        if MARKER_SOL_PREFIX in text:
            for t_el in child.iter(W("t")):
                if t_el.text:
                    t_el.text = t_el.text.replace(MARKER_SOL_PREFIX, "").strip()
            if has_sol_style:
                _apply_para_style_clean(child, WORD_STYLE_SOLUTION)
            else:
                for r_el in child.iter(W("r")):
                    rpr = r_el.find(W("rPr"))
                    if rpr is None:
                        rpr = etree.Element(W("rPr"))
                        r_el.insert(0, rpr)
                    for oc in rpr.findall(W("color")):
                        rpr.remove(oc)
                    etree.SubElement(rpr, W("color"), {W("val"): COLOR_IPHO_BLUE})
            new_children.append(child)
            continue

        # --- QBox Start / End ---
        m_start = re.search(rf"{MARKER_QBOX_START}_LBL_([^_]+)_PTS_([^_]+)_RED_([01])X", text)
        if m_start:
            in_qbox = True
            bm_m = re.search(r"QBOXBM_([A-Za-z0-9_]+)_RAW_([^X]+)X", text)
            current_qbox_params = {
                "lbl": m_start.group(1),
                "pts": m_start.group(2),
                "is_red": m_start.group(3) == "1",
                "bm": bm_m.group(1) if bm_m else None,
                "raw": bm_m.group(2) if bm_m else None,
            }
            current_qbox_paras = []
            continue

        if MARKER_QBOX_END in text:
            in_qbox = False
            bm_name = current_qbox_params.get("bm")
            bm_id = next_bm_id if bm_name else None
            if bm_id is not None:
                next_bm_id += 1
            tbl = _build_qbox_table(
                paragraphs_xml=current_qbox_paras,
                lbl=current_qbox_params.get("lbl", ""),
                pts_label=current_qbox_params.get("pts", ""),
                is_red=current_qbox_params.get("is_red", False),
                apply_rtl=apply_rtl,
                pts_bkmk=bm_name,
                raw_pts=current_qbox_params.get("raw"),
                bkmk_id=bm_id,
                table_style_id=WORD_TBL_STYLE_QBOX if has_qbox_style else None,
                unassigned_char_style=unassigned_char_style,
            )
            new_children.append(tbl)
            current_qbox_paras = []
            continue

        if in_qbox:
            current_qbox_paras.append(child)
            continue

        # --- Rubric Start / Section / Item / End ---
        m_rstart = re.search(rf"{MARKER_RUBRIC_START}_COLOR_([^_]+)_PTSHDR_([^X]+)X", text)
        if m_rstart:
            in_rubric = True
            rubric_color = m_rstart.group(1).strip().lower()
            rubric_ptshdr = m_rstart.group(2).strip()
            rubric_title_paras = []
            rubric_rows = []
            cur_item_pts = None
            cur_item_paras = []
            continue

        if in_rubric:
            if MARKER_RUBRIC_END in text:
                _flush_rubric_item()
                in_rubric = False
                cand_rtbl = WORD_TBL_STYLE_RUBRIC.get(rubric_color, WORD_TBL_STYLE_RUBRIC["red"])
                cand_rsec = WORD_STYLE_RUBRIC_SEC.get(rubric_color, WORD_STYLE_RUBRIC_SEC["red"])
                rtbl_style = cand_rtbl if cand_rtbl in avail else None
                rsec_style = cand_rsec if cand_rsec in avail else None
                rsec_fill = avail[rsec_style].get("shd_fill") if rsec_style else None
                tbl = _build_rubric_table(
                    title_paras=rubric_title_paras,
                    rows_data=rubric_rows,
                    pts_header=rubric_ptshdr,
                    color_name=rubric_color,
                    apply_rtl=apply_rtl,
                    table_style_id=rtbl_style,
                    sec_style_id=rsec_style,
                    sec_shd_fill=rsec_fill,
                )
                new_children.append(tbl)
                continue

            if MARKER_RUBRIC_SEC in text:
                _flush_rubric_item()
                sec_title = text.replace(MARKER_RUBRIC_SEC, "").strip()
                rubric_rows.append(("sec", sec_title, []))
                continue

            m_ritem = re.search(rf"{MARKER_RUBRIC_ITEM}_PTS_([^X]*)X", text)
            if m_ritem:
                _flush_rubric_item()
                cur_item_pts = m_ritem.group(1).strip()
                cur_item_paras = []
                continue

            if cur_item_pts is not None:
                cur_item_paras.append(child)
            else:
                rubric_title_paras.append(child)
            continue

        new_children.append(child)

    body.clear()
    for el in new_children:
        body.append(el)

    return serialize_xml(root).decode("utf-8")
