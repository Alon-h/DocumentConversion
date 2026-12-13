"""
LaTeX fancyhdr / titleps header & footer parser and OOXML builder.

Extracts explicit \\lhead/\\chead/\\rhead/\\lfoot/\\cfoot/\\rfoot, \\fancyhead/\\fancyfoot,
\\fancyhf, \\sethead/\\setfoot, \\headrulewidth/\\footrulewidth, and \\pagestyle/\\thispagestyle
from LaTeX source and builds matching word/header1.xml & word/footer1.xml parts
(with native Word PAGE, NUMPAGES, STYLEREF, and DATE fields).
"""

import re
from typing import Dict, List, Optional, Tuple

from lxml import etree

from ...config import W
from ...core.bidi import contains_rtl_chars
from ...core.docx_utils import serialize_xml
from ...core.tex_utils import extract_balanced_group, parse_latex_command_args
from .postprocessor import _compute_header_body_width, _append_trailing_header_para


def _parse_pt_length(val_str: str, default: float = 0.4) -> float:
    m = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*(pt|bp|mm|cm|in|px)?", (val_str or "").strip(), re.IGNORECASE)
    if not m:
        return default
    num = float(m.group(1))
    unit = (m.group(2) or "pt").lower()
    if unit == "mm":
        return num * 2.83465
    if unit == "cm":
        return num * 28.3465
    if unit == "in":
        return num * 72.0
    if unit == "px":
        return num * 0.75
    return num


def extract_latex_headers_footers(tex: str) -> Dict[str, object]:
    """Parse LaTeX headers, footers, rule widths, and pagestyle directives."""
    clean = re.sub(r"(?<!\\)%[^\n]*", "", tex or "")

    spec = {
        "has_custom": False,
        "pagestyle": None,
        "first_page_empty": False,
        "head": {"L": "", "C": "", "R": ""},
        "foot": {"L": "", "C": "", "R": ""},
        "head_rule_pt": None,
        "foot_rule_pt": None,
    }

    uses_fancyhdr = bool(re.search(r"\\usepackage(?:\[[^\]]*\])?\{(?:fancyhdr|titleps)\}", clean))

    for pm in re.finditer(r"\\pagestyle\s*\{([^}]+)\}", clean):
        ps = pm.group(1).strip().lower()
        spec["pagestyle"] = ps
        if ps in ("empty", "plain"):
            spec["has_custom"] = True

    if re.search(r"\\thispagestyle\s*\{\s*(?:empty|plain)\s*\}", clean, re.IGNORECASE):
        spec["first_page_empty"] = True

    # Detect explicit rule widths: \renewcommand{\headrulewidth}{...} or \setlength{\headrulewidth}{...}
    for key, cmd in (("head_rule_pt", "headrulewidth"), ("foot_rule_pt", "footrulewidth")):
        for rm in re.finditer(
            rf"\\(?:re)?newcommand\*?\s*\{{?\\{cmd}\}}?\s*\{{([^}}]*)\}}|"
            rf"\\setlength\s*\{{?\\{cmd}\}}?\s*\{{([^}}]*)\}}",
            clean,
        ):
            raw_w = rm.group(1) if rm.group(1) is not None else rm.group(2)
            spec[key] = _parse_pt_length(raw_w, 0.0)
            spec["has_custom"] = True

    def _assign_slots(region_list: List[str], pos_str: str, val: str):
        p = (pos_str or "").upper()
        sides = []
        if "L" in p:
            sides.append("L")
        if "C" in p:
            sides.append("C")
        if "R" in p:
            sides.append("R")
        if not sides:
            sides = ["C"]
        for reg in region_list:
            for s in sides:
                spec[reg][s] = val.strip()

    # Walk single-letter/named commands in document order so later overrides win
    cmd_re = re.compile(r"\\(fancyhf|fancyhead|fancyfoot|lhead|chead|rhead|lfoot|cfoot|rfoot|sethead|setfoot)\b")
    pos = 0
    while pos < len(clean):
        m = cmd_re.search(clean, pos)
        if not m:
            break
        cmd = m.group(1)
        if cmd in ("sethead", "setfoot"):
            parsed = parse_latex_command_args(clean, m.end(), num_mandatory=3, allow_optional=False)
            if not parsed:
                pos = m.end()
                continue
            _opt, args, after = parsed
            reg = "head" if cmd == "sethead" else "foot"
            spec[reg]["L"] = args[0].strip()
            spec[reg]["C"] = args[1].strip()
            spec[reg]["R"] = args[2].strip()
            spec["has_custom"] = True
            pos = after
            continue

        parsed = parse_latex_command_args(clean, m.end(), num_mandatory=1, allow_optional=True)
        if not parsed:
            pos = m.end()
            continue
        opt, args, after = parsed
        val = args[0].strip()
        spec["has_custom"] = True

        if cmd == "fancyhf":
            opt_u = (opt or "").upper()
            regs = []
            if "H" in opt_u or "F" not in opt_u:
                regs.append("head")
            if "F" in opt_u or "H" not in opt_u:
                regs.append("foot")
            if not val and not opt_u:
                spec["head"] = {"L": "", "C": "", "R": ""}
                spec["foot"] = {"L": "", "C": "", "R": ""}
            else:
                _assign_slots(regs, opt_u or "C", val)
        elif cmd == "fancyhead":
            _assign_slots(["head"], opt or "C", val)
        elif cmd == "fancyfoot":
            _assign_slots(["foot"], opt or "C", val)
        elif cmd in ("lhead", "chead", "rhead"):
            spec["head"][cmd[0].upper()] = val
        elif cmd in ("lfoot", "cfoot", "rfoot"):
            spec["foot"][cmd[0].upper()] = val

        pos = after

    if spec["pagestyle"] == "empty":
        spec["head"] = {"L": "", "C": "", "R": ""}
        spec["foot"] = {"L": "", "C": "", "R": ""}
        spec["head_rule_pt"] = 0.0
        spec["foot_rule_pt"] = 0.0
    elif spec["pagestyle"] == "plain":
        spec["head"] = {"L": "", "C": "", "R": ""}
        spec["foot"] = {"L": "", "C": r"\thepage", "R": ""}
        spec["head_rule_pt"] = 0.0
        spec["foot_rule_pt"] = 0.0
    else:
        if spec["head_rule_pt"] is None:
            has_any_head = any(spec["head"].values())
            spec["head_rule_pt"] = 0.4 if (uses_fancyhdr or has_any_head) else 0.0
        if spec["foot_rule_pt"] is None:
            spec["foot_rule_pt"] = 0.0

    return spec


# ---------------------------------------------------------------------------
# Inline LaTeX -> OOXML runs/fields inside header/footer cells
# ---------------------------------------------------------------------------

def _append_complex_field(p_elem: etree._Element, instr_str: str, cached_text: str,
                          *, bold: bool = False, italic: bool = False,
                          sz_half_pt: int = 18, color_hex: Optional[str] = None) -> None:
    def _mk_rpr():
        rpr = etree.Element(W("rPr"))
        if bold:
            etree.SubElement(rpr, W("b"))
            etree.SubElement(rpr, W("bCs"))
        if italic:
            etree.SubElement(rpr, W("i"))
            etree.SubElement(rpr, W("iCs"))
        if color_hex:
            etree.SubElement(rpr, W("color"), {W("val"): color_hex})
        etree.SubElement(rpr, W("sz"), {W("val"): str(sz_half_pt)})
        etree.SubElement(rpr, W("szCs"), {W("val"): str(sz_half_pt)})
        etree.SubElement(rpr, W("rtl"), {W("val"): "0"})
        return rpr

    for ftype in ("begin", "separate", "end"):
        if ftype == "separate":
            r_ins = etree.SubElement(p_elem, W("r"))
            r_ins.append(_mk_rpr())
            it = etree.SubElement(r_ins, W("instrText"))
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            it.text = f" {instr_str.strip()} "
        r_fc = etree.SubElement(p_elem, W("r"))
        r_fc.append(_mk_rpr())
        etree.SubElement(r_fc, W("fldChar"), {W("fldCharType"): ftype})
        if ftype == "separate":
            r_val = etree.SubElement(p_elem, W("r"))
            r_val.append(_mk_rpr())
            etree.SubElement(r_val, W("t")).text = cached_text


def _emit_latex_inline_to_para(p_elem: etree._Element,
                               src: str,
                               *,
                               bold: bool = False,
                               italic: bool = False,
                               ltr_override: Optional[bool] = None,
                               para_rtl: bool = False,
                               sz_half_pt: int = 18,
                               color_hex: Optional[str] = None) -> None:
    """Recursively render simple LaTeX header/footer text and dynamic fields into `p_elem`."""
    s = src or ""
    s = re.sub(r"\\(?:small|footnotesize|scriptsize|tiny|normalsize|large|Large|sffamily|rmfamily|ttfamily|slshape|scshape|strut)\b", "", s)
    s = s.replace(r"\&", "&").replace(r"\%", "%").replace(r"\_", "_")
    s = s.replace("---", "\u2014").replace("--", "\u2013")

    def _emit_text(txt: str):
        if not txt:
            return
        r = etree.SubElement(p_elem, W("r"))
        rpr = etree.SubElement(r, W("rPr"))
        if bold:
            etree.SubElement(rpr, W("b"))
            etree.SubElement(rpr, W("bCs"))
        if italic:
            etree.SubElement(rpr, W("i"))
            etree.SubElement(rpr, W("iCs"))
        if color_hex:
            etree.SubElement(rpr, W("color"), {W("val"): color_hex})
        etree.SubElement(rpr, W("sz"), {W("val"): str(sz_half_pt)})
        etree.SubElement(rpr, W("szCs"), {W("val"): str(sz_half_pt)})
        if ltr_override is True:
            etree.SubElement(rpr, W("rtl"), {W("val"): "0"})
        elif ltr_override is False or (para_rtl and contains_rtl_chars(txt)):
            etree.SubElement(rpr, W("rtl"))
        t = etree.SubElement(r, W("t"))
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = txt

    i = 0
    n = len(s)
    buf: List[str] = []

    def _flush():
        if buf:
            _emit_text("".join(buf))
            buf.clear()

    while i < n:
        ch = s[i]
        if ch == "$" and i + 1 < n:
            # Strip $...$ math delimiters nicely
            end_m = s.find("$", i + 1)
            if end_m != -1:
                buf.append(s[i + 1:end_m])
                i = end_m + 1
                continue
        if ch == "{":
            grp = extract_balanced_group(s, i, "{", "}")
            if grp:
                _flush()
                _emit_latex_inline_to_para(
                    p_elem, grp[0], bold=bold, italic=italic,
                    ltr_override=ltr_override, para_rtl=para_rtl,
                    sz_half_pt=sz_half_pt, color_hex=color_hex,
                )
                i = grp[1]
                continue
        if ch != "\\":
            buf.append(ch)
            i += 1
            continue

        # Backslash control sequence
        if i + 1 < n and s[i + 1] == "\\":
            buf.append(" ")
            i += 2
            continue

        m_cmd = re.match(r"\\([A-Za-z@]+\*?)", s[i:])
        if not m_cmd:
            i += 1
            continue

        cmd = m_cmd.group(1)
        after_cmd = i + len(m_cmd.group(0))
        while after_cmd < n and s[after_cmd] == " ":
            after_cmd += 1

        if cmd == "thepage":
            _flush()
            _append_complex_field(p_elem, "PAGE", "1", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
            i = i + len(m_cmd.group(0))
            continue
        if cmd == "leftmark":
            _flush()
            _append_complex_field(p_elem, 'STYLEREF "Heading 1"', "", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
            i = i + len(m_cmd.group(0))
            continue
        if cmd == "rightmark":
            _flush()
            _append_complex_field(p_elem, 'STYLEREF "Heading 2"', "", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
            i = i + len(m_cmd.group(0))
            continue
        if cmd == "today":
            _flush()
            _append_complex_field(p_elem, "DATE", "", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
            i = i + len(m_cmd.group(0))
            continue
        if cmd in ("pageref", "pageref*") and after_cmd < n and s[after_cmd] == "{":
            grp = extract_balanced_group(s, after_cmd, "{", "}")
            if grp:
                _flush()
                ref_name = grp[0].strip()
                if ref_name.lower() == "lastpage":
                    _append_complex_field(p_elem, "NUMPAGES", "1", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
                else:
                    _append_complex_field(p_elem, f"PAGEREF {ref_name} \\h", "1", bold=bold, italic=italic, sz_half_pt=sz_half_pt, color_hex=color_hex)
                i = grp[1]
                continue
        if cmd in ("textbf", "textit", "emph", "textrm", "textsf", "texttt", "underline", "textenglish", "en", "L", "texthebrew", "he", "R") and after_cmd < n and s[after_cmd] == "{":
            grp = extract_balanced_group(s, after_cmd, "{", "}")
            if grp:
                _flush()
                new_bold = bold or (cmd == "textbf")
                new_italic = italic or (cmd in ("textit", "emph"))
                new_ltr = True if cmd in ("textenglish", "en", "L") else (False if cmd in ("texthebrew", "he", "R") else ltr_override)
                _emit_latex_inline_to_para(
                    p_elem, grp[0], bold=new_bold, italic=new_italic,
                    ltr_override=new_ltr, para_rtl=para_rtl,
                    sz_half_pt=sz_half_pt, color_hex=color_hex,
                )
                i = grp[1]
                continue
        if cmd in ("hspace", "hspace*", "vspace", "vspace*") and after_cmd < n and s[after_cmd] == "{":
            grp = extract_balanced_group(s, after_cmd, "{", "}")
            if grp:
                i = grp[1]
                continue

        # Unknown command with single brace arg: unwrap arg
        if after_cmd < n and s[after_cmd] == "{":
            grp = extract_balanced_group(s, after_cmd, "{", "}")
            if grp:
                _flush()
                _emit_latex_inline_to_para(
                    p_elem, grp[0], bold=bold, italic=italic,
                    ltr_override=ltr_override, para_rtl=para_rtl,
                    sz_half_pt=sz_half_pt, color_hex=color_hex,
                )
                i = grp[1]
                continue

        i = i + len(m_cmd.group(0))

    _flush()


def _build_band_xml(root_tag: str,
                    slots: Dict[str, str],
                    rule_pt: float,
                    *,
                    is_header: bool,
                    apply_rtl: bool,
                    margins: Optional[dict]) -> bytes:
    """Build a word/header1.xml or word/footer1.xml table with L / C / R slots."""
    root = etree.Element(W(root_tag), nsmap={"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"})
    has_content = any((slots.get(k) or "").strip() for k in ("L", "C", "R"))
    if not has_content and rule_pt <= 0:
        # Minimal empty header/footer (e.g. \pagestyle{empty})
        etree.SubElement(root, W("p"))
        return serialize_xml(root)

    body_w = _compute_header_body_width(margins)
    use_center = bool((slots.get("C") or "").strip())
    if use_center:
        cols_visual = [("L", "left", int(body_w * 0.34)), ("C", "center", body_w - 2 * int(body_w * 0.34)), ("R", "right", int(body_w * 0.34))]
    else:
        c_w = body_w // 2
        cols_visual = [("L", "left", c_w), ("R", "right", body_w - c_w)]

    # Under bidiVisual in Word RTL tables, column 1 renders RIGHT and last column renders LEFT
    cols_logical = list(reversed(cols_visual)) if apply_rtl else cols_visual

    tbl = etree.SubElement(root, W("tbl"))
    tblPr = etree.SubElement(tbl, W("tblPr"))
    etree.SubElement(tblPr, W("tblW"), {W("w"): str(body_w), W("type"): "dxa"})
    etree.SubElement(tblPr, W("tblLayout"), {W("type"): "fixed"})
    tblBorders = etree.SubElement(tblPr, W("tblBorders"))
    rule_side = "bottom" if is_header else "top"
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if side == rule_side and rule_pt > 0:
            sz_eighths = max(4, min(96, int(round(rule_pt * 8))))
            etree.SubElement(tblBorders, W(side), {W("val"): "single", W("sz"): str(sz_eighths), W("space"): "0", W("color"): "000000"})
        else:
            etree.SubElement(tblBorders, W(side), {W("val"): "none"})
    tblCellMar = etree.SubElement(tblPr, W("tblCellMar"))
    mar_top = "0" if is_header else "40"
    mar_bot = "40" if is_header else "0"
    for side, val in (("top", mar_top), ("left", "0"), ("bottom", mar_bot), ("right", "0")):
        etree.SubElement(tblCellMar, W(side), {W("w"): val, W("type"): "dxa"})
    if apply_rtl:
        etree.SubElement(tblPr, W("bidiVisual"))

    tblGrid = etree.SubElement(tbl, W("tblGrid"))
    for _, _, cw in cols_logical:
        etree.SubElement(tblGrid, W("gridCol"), {W("w"): str(cw)})

    tr = etree.SubElement(tbl, W("tr"))
    for slot_key, visual_align, cw in cols_logical:
        tc = etree.SubElement(tr, W("tc"))
        etree.SubElement(etree.SubElement(tc, W("tcPr")), W("tcW"), {W("w"): str(cw), W("type"): "dxa"})
        slot_tex = (slots.get(slot_key) or "").strip()
        p = etree.SubElement(tc, W("p"))
        ppr = etree.SubElement(p, W("pPr"))
        cell_has_rtl = contains_rtl_chars(slot_tex)
        if cell_has_rtl:
            etree.SubElement(ppr, W("bidi"))
            jc_val = "left" if visual_align == "right" else ("right" if visual_align == "left" else "center")
        else:
            jc_val = visual_align
        etree.SubElement(ppr, W("jc"), {W("val"): jc_val})
        etree.SubElement(ppr, W("spacing"), {W("before"): "0", W("after"): "20"})
        if slot_tex:
            _emit_latex_inline_to_para(p, slot_tex, para_rtl=cell_has_rtl, sz_half_pt=18)

    _append_trailing_header_para(root)
    return serialize_xml(root)


def build_latex_header_footer_xml(spec: dict,
                                  apply_rtl: bool = False,
                                  margins: Optional[dict] = None) -> Tuple[Optional[bytes], Optional[bytes]]:
    """Convert extracted `fancyhdr` / `titleps` spec into `(header1_bytes, footer1_bytes)`."""
    if not spec or not spec.get("has_custom"):
        return None, None

    ps = spec.get("pagestyle")
    head = spec.get("head") or {}
    foot = spec.get("foot") or {}
    h_rule = float(spec.get("head_rule_pt") or 0.0)
    f_rule = float(spec.get("foot_rule_pt") or 0.0)

    hdr_bytes = None
    if ps == "empty" or ps == "plain" or any((head.get(k) or "").strip() for k in ("L", "C", "R")) or h_rule > 0:
        hdr_bytes = _build_band_xml("hdr", head, h_rule, is_header=True, apply_rtl=apply_rtl, margins=margins)

    ftr_bytes = None
    if ps == "empty" or any((foot.get(k) or "").strip() for k in ("L", "C", "R")) or f_rule > 0:
        ftr_bytes = _build_band_xml("ftr", foot, f_rule, is_header=False, apply_rtl=apply_rtl, margins=margins)

    return hdr_bytes, ftr_bytes
