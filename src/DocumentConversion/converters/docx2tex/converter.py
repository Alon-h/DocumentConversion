r"""
Word (.docx) -> LaTeX (.tex) converter.

STRATEGY:
    1. Auto-detect language and style from the .docx archive if 'auto'
    2. Inspect word/document.xml for margins, per-heading numbering, TOC,
       cross-reference fields, equation bookmarks, and run colors
    3. Run Pandoc (docx -> latex) with our cleanup Lua filter
    4. Post-process:
       - Preamble with proper package load order (hebrew_settings loaded AFTER
         geometry/xcolor/array/colortbl/ipho/olympiad_review per v1.2 spec)
       - Math cleanup (bare-function fixes strictly inside math mode!)
       - Unicode math normalization (so non-OMML docs like Keplers_unicode compile cleanly)
       - Hebrew/RTL cleanup (\RL unwrap, \LR -> \textenglish, punctuation, inline English)
       - Structure cleanup (hypertarget -> \label, media paths, strip noisy alt={},
         numbered equation table reconstruction, captions, per-heading \section*)
       - Custom style reconstruction (ipho / review)
"""

import os
import re
import subprocess
import sys
import unicodedata
import zipfile
from typing import Dict, List, Optional, Tuple

from lxml import etree

from ...config import PANDOC_PATH, RTL_LANGUAGES, W, M
from ...core.tools import check_pandoc
from ...core.lang_detect import detect_docx_language, detect_docx_style
from ...core.tex_utils import read_file_robustly, transform_math_only, parse_latex_command_args

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Step 1: Pandoc invocation
# ---------------------------------------------------------------------------

def _run_pandoc_docx_to_tex(docx_path, tex_path, resource_dir):
    """Run Pandoc to convert a .docx file to .tex with our cleanup Lua filter."""
    filter_path = os.path.join(os.path.dirname(__file__), "docx2tex_filter.lua")
    cmd = [
        PANDOC_PATH, docx_path, "-o", tex_path,
        "--standalone",
        "--wrap=none",
        f"--extract-media={resource_dir}",
    ]
    if os.path.isfile(filter_path):
        cmd.append(f"--lua-filter={filter_path}")

    result = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")

    if result.returncode != 0:
        print("Pandoc error (docx -> tex):")
        print(result.stderr)
        sys.exit(1)
    if result.stderr:
        warnings = [
            l for l in result.stderr.splitlines()
            if l.strip() and not l.startswith("[WARNING] Could not convert TeX math")
        ]
        if warnings:
            print("  Pandoc warnings:")
            print("  " + "\n  ".join(warnings[:10]))


# ---------------------------------------------------------------------------
# DOCX XML inspection helpers
# ---------------------------------------------------------------------------

def extract_docx_body_width_in(docx_path) -> float:
    """Calculate printable page body width in inches from <w:pgSz> and <w:pgMar>."""
    if not docx_path or not os.path.isfile(docx_path):
        return 6.27
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if "word/document.xml" in zin.namelist():
                xml = zin.read("word/document.xml").decode("utf-8", errors="replace")
                pg_w = 11906  # A4 default twips
                sz_m = re.search(r'<w:pgSz\b[^>]*\bw:w="([0-9]+)"', xml)
                if sz_m:
                    pg_w = int(sz_m.group(1))
                left, right = 1440, 1440
                mar_m = re.search(r'<w:pgMar\b([^>]*)/?>', xml)
                if mar_m:
                    attrs = mar_m.group(1)
                    lm = re.search(r'w:left="([0-9]+)"', attrs)
                    rm = re.search(r'w:right="([0-9]+)"', attrs)
                    if lm:
                        left = int(lm.group(1))
                    if rm:
                        right = int(rm.group(1))
                body_in = (pg_w - left - right) / 1440.0
                if 2.0 <= body_in <= 12.0:
                    return body_in
    except Exception:
        pass
    return 6.27


_SAFE_WINDOWS_FONTS = {
    "cambria": "Cambria",
    "calibri": "Calibri",
    "arial": "Arial",
    "times new roman": "Times New Roman",
    "georgia": "Georgia",
    "david": "David",
    "david clm": "David CLM",
    "simple clm": "Simple CLM",
    "miriam mono clm": "Miriam Mono CLM",
    "narkisim": "Narkisim",
    "frankruehl": "FrankRuehl",
    "frankruehl clm": "FrankRuehl CLM",
    "miriam": "Miriam",
    "tahoma": "Tahoma",
    "verdana": "Verdana",
    "segoe ui": "Segoe UI",
    "consolas": "Consolas",
}


def _map_word_font(raw_name: Optional[str], is_rtl: bool) -> Optional[str]:
    """Map a Word font family name to an installed XeLaTeX/Windows font."""
    if not raw_name:
        return None
    low = raw_name.strip().lower()
    if low in ("cambria math", "symbol", "wingdings"):
        return None
    if low in _SAFE_WINDOWS_FONTS:
        return _SAFE_WINDOWS_FONTS[low]
    # Aptos (Office 365 cloud font) is often absent from C:\Windows\Fonts for XeLaTeX
    if low.startswith("aptos"):
        return "Arial" if is_rtl else "Calibri"
    return None


def extract_docx_primary_font(docx_path, is_rtl: bool) -> Optional[str]:
    """Inspect word/styles.xml, theme1.xml, and document.xml for the document's main body font."""
    if not docx_path or not os.path.isfile(docx_path):
        return None
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            names = zin.namelist()
            theme_minor_latin = None
            theme_minor_hebr = None
            if "word/theme/theme1.xml" in names:
                t_xml = zin.read("word/theme/theme1.xml").decode("utf-8", errors="replace")
                m_lat = re.search(r'<a:minorFont>[\s\S]*?<a:latin\s+typeface="([^"]+)"', t_xml)
                if m_lat:
                    theme_minor_latin = m_lat.group(1)
                m_heb = re.search(r'<a:minorFont>[\s\S]*?<a:font\s+script="Hebr"\s+typeface="([^"]+)"', t_xml)
                if m_heb:
                    theme_minor_hebr = m_heb.group(1)

            if "word/styles.xml" in names:
                sroot = etree.fromstring(zin.read("word/styles.xml"))
                # 1. Check Normal style rFonts, then docDefaults
                candidates = []
                for st in sroot.iter(W("style")):
                    if st.get(W("styleId")) == "Normal":
                        rf = st.find(f".//{W('rFonts')}")
                        if rf is not None:
                            candidates.append(rf)
                dd = sroot.find(f".//{W('docDefaults')}//{W('rFonts')}")
                if dd is not None:
                    candidates.append(dd)

                for rf in candidates:
                    if is_rtl:
                        cs = rf.get(W("cs"))
                        mapped = _map_word_font(cs, True)
                        if mapped:
                            return mapped
                        cstheme = rf.get(W("cstheme"))
                        if cstheme and theme_minor_hebr:
                            mapped = _map_word_font(theme_minor_hebr, True)
                            if mapped:
                                return mapped
                    else:
                        asc = rf.get(W("ascii")) or rf.get(W("hAnsi"))
                        mapped = _map_word_font(asc, False)
                        if mapped:
                            return mapped
                        at = rf.get(W("asciiTheme"))
                        if at and theme_minor_latin:
                            mapped = _map_word_font(theme_minor_latin, False)
                            if mapped:
                                return mapped

            # 2. Fallback: most frequent explicit non-math run font in document.xml
            if "word/document.xml" in names:
                droot = etree.fromstring(zin.read("word/document.xml"))
                counts: Dict[str, int] = {}
                attr_key = W("cs") if is_rtl else W("ascii")
                for rf in droot.iter(W("rFonts")):
                    v = rf.get(attr_key) or rf.get(W("hAnsi"))
                    mapped = _map_word_font(v, is_rtl)
                    if mapped:
                        counts[mapped] = counts.get(mapped, 0) + 1
                if counts:
                    return max(counts.items(), key=lambda x: x[1])[0]
    except Exception:
        pass
    return None


def extract_docx_margins_latex(docx_path):
    """Extract page margins from word/document.xml and format as geometry options."""
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if "word/document.xml" in zin.namelist():
                xml = zin.read("word/document.xml").decode("utf-8", errors="replace")
                m = re.search(r'<w:pgMar\b([^>]*)/?>', xml)
                if m:
                    attrs = m.group(1)

                    def get_twips(name):
                        am = re.search(rf'w:{name}="([0-9]+)"', attrs)
                        return int(am.group(1)) if am else None

                    top = get_twips("top")
                    bottom = get_twips("bottom")
                    left = get_twips("left")
                    right = get_twips("right")
                    if all(v is not None for v in (top, bottom, left, right)):
                        return (
                            f"\\usepackage[top={top/567.0:.2f}cm, "
                            f"bottom={bottom/567.0:.2f}cm, "
                            f"left={left/567.0:.2f}cm, "
                            f"right={right/567.0:.2f}cm]{{geometry}}"
                        )
    except Exception:
        pass
    return r"\usepackage[margin=2.5cm]{geometry}"


_BUILTIN_WORD_STYLE_IDS = {
    "Normal", "BodyText", "FirstParagraph", "Compact", "BlockText",
    "Title", "Subtitle", "Author", "Date", "Abstract", "AbstractTitle",
    "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6",
    "Heading7", "Heading8", "Heading9",
    "Caption", "ImageCaption", "Figure", "CaptionedFigure",
    "FootnoteText", "EndnoteText", "ListParagraph", "SourceCode",
    "Bibliography", "TOCHeading", "TOC1", "TOC2", "TOC3", "TOC4", "TOC5",
    "EquationNumbered",
}


def inspect_docx_metadata(docx_path) -> Dict:
    """Inspect word/document.xml and word/styles.xml for structural metadata:
    - has_numbered_headings: True if any heading has active list numbering
    - headings_by_text: dict mapping heading text -> (level 1..3, is_numbered)
    - unnumbered_heading_texts: set of heading titles explicitly unnumbered
    - has_toc: True if document contains a Word TOC field
    - seq_eq_bookmarks: list of (cached_num, bkmk_name_or_None) for ptab+SEQ Equation paras
    - ref_fields: list of (cached_text, instr) for REF / PAGEREF fields
    - colored_runs: list of (hex_color, text) for explicit non-black colored prose runs
    - table_styles: list of (tblStyle_val_or_None, row0_preview) for top-level tables
    - custom_para_styles: dict mapping normalized paragraph text -> pStyle_val
    """
    info = {
        "has_numbered_headings": False,
        "headings_by_text": {},
        "unnumbered_heading_texts": set(),
        "numbered_heading_texts": set(),
        "has_toc": False,
        "seq_eq_bookmarks": [],
        "ref_fields": [],
        "colored_runs": [],
        "table_styles": [],
        "custom_para_styles": {},
    }
    if not docx_path or not os.path.isfile(docx_path):
        return info

    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            names = zin.namelist()
            if "word/document.xml" not in names:
                return info

            # Check styles.xml for heading styles that carry default numbering
            numbered_styles = set()
            if "word/styles.xml" in names:
                sroot = etree.fromstring(zin.read("word/styles.xml"))
                for st in sroot.iter(W("style")):
                    sid = st.get(W("styleId"), "")
                    if "Heading" in sid:
                        num_pr = st.find(f".//{W('numPr')}")
                        if num_pr is not None:
                            num_id = num_pr.find(W("numId"))
                            if num_id is not None and num_id.get(W("val"), "0") != "0":
                                numbered_styles.add(sid)

            root = etree.fromstring(zin.read("word/document.xml"))

            # Inspect paragraphs for headings, ptab+SEQ equations, and colored runs
            for p_elem in root.iter(W("p")):
                ppr = p_elem.find(W("pPr"))
                sval = ""
                if ppr is not None:
                    pstyle = ppr.find(W("pStyle"))
                    if pstyle is not None:
                        sval = pstyle.get(W("val"), "")

                # 1. Headings (Heading1..Heading3)
                hm = re.match(r"Heading([1-3])$", sval)
                if hm:
                    lvl = int(hm.group(1))
                    heading_text = "".join((t.text or "") for t in p_elem.iter(W("t"))).strip()
                    if heading_text:
                        num_pr = ppr.find(W("numPr")) if ppr is not None else None
                        is_num = False
                        if num_pr is not None:
                            num_id = num_pr.find(W("numId"))
                            if num_id is None or num_id.get(W("val"), "0") != "0":
                                is_num = True
                        elif sval in numbered_styles:
                            is_num = True

                        info["headings_by_text"][heading_text] = (lvl, is_num)
                        if is_num:
                            info["has_numbered_headings"] = True
                            info["numbered_heading_texts"].add(heading_text)
                        else:
                            info["unnumbered_heading_texts"].add(heading_text)
                    continue

                # 2. ptab + SEQ Equation numbered equation paragraphs (produced by tex2docx)
                if p_elem.find(f".//{M('oMath')}") is not None and p_elem.find(f".//{W('ptab')}") is not None:
                    instrs = " ".join((el.text or "") for el in p_elem.iter(W("instrText")))
                    if re.search(r"SEQ\s+Equation", instrs, re.IGNORECASE):
                        bkmk_name = None
                        for bm in p_elem.iter(W("bookmarkStart")):
                            nm = bm.get(W("name"), "")
                            if nm and not nm.startswith("_"):
                                bkmk_name = nm
                                break
                        # Cached number inside parentheses
                        p_txt = "".join((t.text or "") for t in p_elem.iter(W("t"))).strip()
                        nm_m = re.search(r"\((\d+)\)", p_txt)
                        cached_num = nm_m.group(1) if nm_m else str(len(info["seq_eq_bookmarks"]) + 1)
                        info["seq_eq_bookmarks"].append((cached_num, bkmk_name))

                # 3. Colored runs in normal prose paragraphs (skip headings and tables with styling)
                if not sval.startswith("Heading") and sval not in ("Title", "Subtitle"):
                    for r_el in p_elem.findall(W("r")):
                        rpr = r_el.find(W("rPr"))
                        if rpr is None:
                            continue
                        col = rpr.find(W("color"))
                        if col is None:
                            continue
                        val = (col.get(W("val")) or "").upper()
                        if re.fullmatch(r"[0-9A-F]{6}", val) and val not in ("000000", "FFFFFF", "AUTO"):
                            r_txt = "".join((t.text or "") for t in r_el.findall(W("t"))).strip()
                            if len(r_txt) >= 3 and len(info["colored_runs"]) < 50:
                                info["colored_runs"].append((val, r_txt))

                # 4. Track non-built-in paragraph styles (e.g. Review_Title, IPhO_Part, custom YAML)
                if sval and sval not in _BUILTIN_WORD_STYLE_IDS:
                    p_txt_norm = " ".join("".join((t.text or "") for t in p_elem.iter(W("t"))).split())
                    if p_txt_norm:
                        info["custom_para_styles"][p_txt_norm] = sval

            # Collect top-level table styleIds & first-row text previews
            body_el = root.find(W("body"))
            if body_el is not None:
                for ch in body_el:
                    if ch.tag != W("tbl"):
                        continue
                    tbl_pr = ch.find(W("tblPr"))
                    tbl_st = tbl_pr.find(W("tblStyle")) if tbl_pr is not None else None
                    sid = tbl_st.get(W("val")) if tbl_st is not None else None
                    tr0 = ch.find(W("tr"))
                    preview = ""
                    if tr0 is not None:
                        preview = " ".join(" ".join((t.text or "") for t in tr0.iter(W("t"))).split())
                    info["table_styles"].append((sid, preview))

            # Inspect TOC & REF/PAGEREF fields
            for fld in root.iter(W("fldSimple")):
                instr = (fld.get(W("instr")) or "").strip()
                if re.match(r"TOC\b", instr, re.IGNORECASE):
                    info["has_toc"] = True
                elif re.match(r"(?:PAGE)?REF\s+(\S+)", instr, re.IGNORECASE):
                    cached = "".join((t.text or "") for t in fld.iter(W("t"))).strip()
                    info["ref_fields"].append((cached, instr))

            for instr_el in root.iter(W("instrText")):
                instr = (instr_el.text or "").strip()
                if re.match(r"TOC\b", instr, re.IGNORECASE):
                    info["has_toc"] = True
    except Exception:
        pass

    return info


def check_has_numbered_headings(docx_path):
    """Check if Word headings use automatic list numbering (<w:numPr>)."""
    return inspect_docx_metadata(docx_path)["has_numbered_headings"]


# ---------------------------------------------------------------------------
# Step 2: Preamble construction (enforces hebrew_settings.sty v1.2 late load order!)
# ---------------------------------------------------------------------------

def _fix_preamble(tex, lang, style="general", preamble_path=None, docx_path=None,
                  docx_meta: Optional[Dict] = None):
    """Replace Pandoc's minimal preamble with a complete, robust preamble.

    CRITICAL LOAD ORDER (hebrew_settings.sty v1.2):
    geometry, xcolor, titlesec, fancyhdr, array, colortbl, ipho_olympiad_style,
    and olympiad_review MUST load BEFORE hebrew_settings, and hyperref loads last.
    """
    if preamble_path and os.path.isfile(preamble_path):
        custom_preamble, _ = read_file_robustly(preamble_path)
        body = tex.split(r'\begin{document}', 1)[1] if r'\begin{document}' in tex else tex
        return f"{custom_preamble.strip()}\n\n\\begin{{document}}{body}"

    doc_class_m = re.search(r'(\\documentclass(?:\[[^\]]*\])?\{[^}]+\})', tex)
    doc_class = doc_class_m.group(1) if doc_class_m else r"\documentclass[12pt,a4paper]{article}"

    metadata = []
    for cmd in ["title", "author", "date"]:
        m = re.search(rf'(\\{cmd}(?:\[[^\]]*\])?\{{[^}}]*\}})', tex)
        if m:
            metadata.append(m.group(1))

    body = tex.split(r'\begin{document}', 1)[1] if r'\begin{document}' in tex else tex
    is_rtl = lang.lower() in RTL_LANGUAGES
    meta = docx_meta if docx_meta is not None else (inspect_docx_metadata(docx_path) if docx_path else {})

    pkgs = [
        r"\usepackage{amsmath,amssymb}",
        r"\usepackage{graphicx}",
        r"\usepackage{xcolor}",
        r"\usepackage[normalem]{ulem}",
        r"\providecommand{\ul}{\uline}",
        r"\usepackage{longtable,booktabs,array,calc}",
        r"\providecommand{\tightlist}{\setlength{\itemsep}{0pt}\setlength{\parskip}{0pt}}",
        r"\providecommand{\passthrough}[1]{#1}",
        r"\newcounter{none}",
    ]

    # Geometry & Margins (loaded before hebrew_settings; skip if ipho/review already sets geometry)
    if style == "ipho":
        pkgs.append(r"\usepackage{physics_macros}")
        pkgs.append(r"\usepackage{ipho_olympiad_style}")
    elif style == "review":
        if is_rtl:
            pkgs.append(r"\usepackage[hebrew]{olympiad_review}")
        else:
            pkgs.append(r"\usepackage{olympiad_review}")
    else:
        if docx_path:
            pkgs.append(extract_docx_margins_latex(docx_path))
        else:
            pkgs.append(r"\usepackage[margin=2.5cm]{geometry}")

    if r"\cancel{" in body or r"\cancelto{" in body:
        pkgs.append(r"\usepackage{cancel}")
    if docx_path and not meta.get("has_numbered_headings", False):
        pkgs.append(r"\setcounter{secnumdepth}{0}")

    # Load hyperref BEFORE hebrew_settings (XeLaTeX bidi requires hyperref first!)
    if not (style == "review" and not is_rtl):
        pkgs.append(r"\usepackage[hidelinks]{hyperref}")

    # Load hebrew_settings VERY LAST (after geometry/xcolor/array/colortbl/ipho/review/hyperref)
    primary_font = extract_docx_primary_font(docx_path, is_rtl) if (docx_path and style == "general") else None
    _no_bold_fonts = {"Narkisim", "Aharoni", "Rod", "Miriam"}
    if is_rtl:
        pkgs.append(r"\usepackage{hebrew_settings}")
        if primary_font and primary_font != "David CLM":
            heb_opts = "Script=Hebrew,Ligatures=TeX"
            if primary_font in _no_bold_fonts:
                heb_opts += ",AutoFakeBold=2.5"
            pkgs.append(rf"\setmainfont[{heb_opts}]{{{primary_font}}}")
            pkgs.append(rf"\renewfontfamily\hebrewfont[{heb_opts}]{{{primary_font}}}")
            pkgs.append(rf"\renewfontfamily\englishfont[Ligatures=TeX]{{{primary_font}}}")
    elif primary_font:
        pkgs.append(r"\usepackage{fontspec}")
        pkgs.append(rf"\setmainfont[Ligatures=TeX]{{{primary_font}}}")

    preamble_parts = [doc_class] + pkgs
    if metadata:
        preamble_parts.extend(metadata)

    preamble_str = "\n".join(preamble_parts) + "\n\n"
    return f"{preamble_str}\\begin{{document}}{body}"


# ---------------------------------------------------------------------------
# Step 3: Math & Unicode-math cleanup (B5 & B6 fixes!)
# ---------------------------------------------------------------------------

def _fix_math(tex):
    """Clean up Pandoc's MathML -> LaTeX conversion artifacts.

    Bare function name replacement (cos( -> \\cos() is restricted STRICTLY to
    math regions via `transform_math_only` so plain prose is never corrupted!
    """
    # 1. Replace \operatorname{sin} -> \sin, etc. (safe anywhere because it's already a TeX cmd)
    common_ops = [
        "sin", "cos", "tan", "cot", "sec", "csc",
        "sinh", "cosh", "tanh", "coth",
        "arcsin", "arccos", "arctan",
        "ln", "log", "exp", "min", "max", "lim",
        "inf", "sup", "det", "dim", "deg", "gcd", "ker", "hom", "arg", "Pr"
    ]
    for op in common_ops:
        tex = tex.replace(f"\\operatorname{{{op}}}", f"\\{op}")

    # 2. Bare functions like cos( -> \cos( ONLY inside math mode (fixes B5!)
    def _fix_bare_ops_in_math(math_str: str) -> str:
        for op in ("sin", "cos", "tan", "ln", "log", "exp"):
            math_str = re.sub(rf'(?<!\\)\b{op}\s*\(', rf'\\{op}(', math_str)
        return math_str

    tex = transform_math_only(tex, _fix_bare_ops_in_math)

    # 3. Normalize double curly braces around exponents/indices
    tex = re.sub(r'\_\{\{([^}]+)\}\}', r'_{\1}', tex)
    tex = re.sub(r'\^\{\{([^}]+)\}\}', r'^{\1}', tex)

    # 4. Clean up stray \phantom{} or unnecessary empty \hspace{} / \vspace{} commands
    tex = re.sub(r'\\(?:v|h)?phantom\{\s*\}', '', tex)
    tex = re.sub(r'\\hspace\*?\{\s*(?:0(?:\.\d+)?(?:pt|cm|em|in|mm|ex)?)?\s*\}', '', tex)
    tex = re.sub(r'\\vspace\*?\{\s*(?:0(?:\.\d+)?(?:pt|cm|em|in|mm|ex)?)?\s*\}', '', tex)

    # 5. Remove redundant \text{} wrapping from single variables/numbers generated by Pandoc
    tex = re.sub(r'\\text\{\s*\}', '', tex)
    tex = re.sub(r'\\text\{\s*(\\[A-Za-z]+)\s*\}', r'\1', tex)
    tex = re.sub(r'\\text\{\s*([A-Za-z])\s*\}', r'\1', tex)
    tex = re.sub(r'\\text\{\s*(\d+(?:\.\d+)?)\s*\}', r'\1', tex)

    # 6. Simplify \lbrack and \rbrack to [ and ]
    tex = tex.replace(r'\lbrack', '[').replace(r'\rbrack', ']')

    # 7. Simplify \left( and \right) around single variables or simple tokens
    simple_var_pattern = r'[+-]?(?:[A-Za-z0-9]|\\[A-Za-z]+)(?:_\{?[A-Za-z0-9]+\}?|\^\{?[A-Za-z0-9]+\}?)?'
    tex = re.sub(rf'\\left\(\s*({simple_var_pattern})\s*\\right\)', r'(\1)', tex)
    tex = re.sub(rf'\\left\[\s*({simple_var_pattern})\s*\\right\]', r'[\1]', tex)

    # 8. Clean up empty inline/display math
    tex = re.sub(r'\$\s*\$', '', tex)
    tex = re.sub(r'\\\(\s*\\\)', '', tex)
    tex = re.sub(r'\\\[\s*\\\]', '', tex)

    return tex


# Mapping for Unicode Mathematical Alphanumeric Symbols & common math Unicode chars
_UNICODE_SUPERSCRIPTS = str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ", "0123456789+-=()ni")
_UNICODE_SUBSCRIPTS = str.maketrans("₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎", "0123456789+-=()")

_UNICODE_MATH_MAP = {
    "×": r"\times ", "·": r"\cdot ", "⋅": r"\cdot ", "±": r"\pm ", "∓": r"\mp ",
    "−": "-", "≤": r"\le ", "≥": r"\ge ", "≠": r"\ne ", "≈": r"\approx ",
    "≡": r"\equiv ", "∝": r"\propto ", "∞": r"\infty ",
    "→": r"\to ", "←": r"\leftarrow ", "↔": r"\leftrightarrow ",
    "⇒": r"\Rightarrow ", "⇔": r"\Leftrightarrow ",
    "∂": r"\partial ", "∇": r"\nabla ", "∫": r"\int ", "∮": r"\oint ",
    "∑": r"\sum ", "∏": r"\prod ", "√": r"\sqrt{}",
    "′": "'", "″": "''", "‴": "'''", "°": r"^\circ ",
    "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ", "δ": r"\delta ",
    "ε": r"\varepsilon ", "ϵ": r"\epsilon ", "ζ": r"\zeta ", "η": r"\eta ",
    "θ": r"\theta ", "ϑ": r"\vartheta ", "ι": r"\iota ", "κ": r"\kappa ",
    "λ": r"\lambda ", "μ": r"\mu ", "ν": r"\nu ", "ξ": r"\xi ",
    "π": r"\pi ", "ρ": r"\rho ", "σ": r"\sigma ", "τ": r"\tau ",
    "υ": r"\upsilon ", "φ": r"\phi ", "ϕ": r"\varphi ", "χ": r"\chi ",
    "ψ": r"\psi ", "ω": r"\omega ",
    "Γ": r"\Gamma ", "Δ": r"\Delta ", "Θ": r"\Theta ", "Λ": r"\Lambda ",
    "Ξ": r"\Xi ", "Π": r"\Pi ", "Σ": r"\Sigma ", "Φ": r"\Phi ",
    "Ψ": r"\Psi ", "Ω": r"\Omega ",
    "ℎ": "h", "ℏ": r"\hbar ", "ℝ": r"\mathbb{R}", "ℤ": r"\mathbb{Z}",
    "ℕ": r"\mathbb{N}", "ℂ": r"\mathbb{C}", "ℓ": r"\ell ",
}


def _unicode_math_char_to_latex(ch: str) -> Optional[str]:
    """Map a single Unicode Mathematical Alphanumeric or math symbol to LaTeX."""
    if ch in _UNICODE_MATH_MAP:
        return _UNICODE_MATH_MAP[ch]
    cp = ord(ch)
    # Mathematical Bold / Italic / Bold-Italic Latin (U+1D400..U+1D6A5)
    # Bold A-Z: 1D400..1D419, a-z: 1D41A..1D433
    if 0x1D400 <= cp <= 0x1D419:
        return f"\\mathbf{{{chr(ord('A') + cp - 0x1D400)}}}"
    if 0x1D41A <= cp <= 0x1D433:
        return f"\\mathbf{{{chr(ord('a') + cp - 0x1D41A)}}}"
    # Italic A-Z: 1D434..1D44D, a-z: 1D44E..1D467
    if 0x1D434 <= cp <= 0x1D44D:
        return chr(ord('A') + cp - 0x1D434)
    if 0x1D44E <= cp <= 0x1D467:
        return chr(ord('a') + cp - 0x1D44E)
    # Bold Italic A-Z: 1D468..1D481, a-z: 1D482..1D49B
    if 0x1D468 <= cp <= 0x1D481:
        return f"\\boldsymbol{{{chr(ord('A') + cp - 0x1D468)}}}"
    if 0x1D482 <= cp <= 0x1D49B:
        return f"\\boldsymbol{{{chr(ord('a') + cp - 0x1D482)}}}"
    # Mathematical Italic Greek (U+1D6FC..U+1D71B)
    greek_lower = [
        r"\alpha", r"\beta", r"\gamma", r"\delta", r"\varepsilon", r"\zeta", r"\eta",
        r"\theta", r"\iota", r"\kappa", r"\lambda", r"\mu", r"\nu", r"\xi", "o",
        r"\pi", r"\rho", r"\varsigma", r"\sigma", r"\tau", r"\upsilon", r"\varphi",
        r"\chi", r"\psi", r"\omega", r"\partial", r"\epsilon", r"\vartheta",
        r"\varkappa", r"\phi", r"\varrho", r"\varpi",
    ]
    if 0x1D6FC <= cp <= 0x1D71B:
        return greek_lower[cp - 0x1D6FC] + " "
    if 0x1D736 <= cp <= 0x1D755:  # Bold Italic Greek lower
        return f"\\boldsymbol{{{greek_lower[cp - 0x1D736]}}}"
    # Fallback via NFKD decomposition for remaining Mathematical Alphanumeric chars
    if 0x1D400 <= cp <= 0x1D7FF:
        decomp = unicodedata.normalize("NFKD", ch)
        if decomp and decomp != ch:
            return _UNICODE_MATH_MAP.get(decomp, decomp)
    return None


def _fix_unicode_math(tex: str) -> str:
    """Normalize Unicode math characters (like in Keplers_unicode.docx) into clean LaTeX math
    outside of existing math environments, preventing XeLaTeX missing-glyph and math-mode errors.
    """
    if r"\begin{document}" in tex:
        preamble, body = tex.split(r"\begin{document}", 1)
    else:
        preamble, body = "", tex

    # Quick exit if no Unicode math chars present
    if not re.search(r"[\u1D400-\u1D7FF\u2070-\u209F\u2200-\u22FF\u0391-\u03C9\u2032-\u2034\u210E\u210F\u2190-\u21FF×±·°]", body):
        return tex

    # Protect existing math spans and LaTeX commands before normalizing plain-text Unicode math
    protected: List[str] = []

    def _prot(m):
        idx = len(protected)
        protected.append(m.group(0))
        return f"@@@UMPROT_{idx}@@@"

    # Protect comments, math regions, and \includegraphics options
    body = re.sub(r"(?<!\\)%[^\n]*", _prot, body)
    body = re.sub(r"\\begin\{(?:equation|align|gather|multline|eqnarray)\*?\}[\s\S]*?\\end\{(?:equation|align|gather|multline|eqnarray)\*?\}", _prot, body)
    body = re.sub(r"\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\]|\\\([\s\S]*?\\\)|\$[^$\n]+\$", _prot, body)
    body = re.sub(r"\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}", _prot, body)

    # Convert superscript & subscript Unicode sequences to ^{...} / _{...} inside math
    sup_re = re.compile(r"([⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ]+)")
    sub_re = re.compile(r"([₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎]+)")

    # Replace single Unicode math characters / clusters in plain text with $...$
    umath_char_re = re.compile(
        r"([\U0001D400-\U0001D7FF\u210E\u210F\u2200-\u22FF\u2190-\u21FF\u0391-\u03C9\u2032-\u2034×±·]"
        r"(?:[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎\u2032-\u2034])*)"
    )

    def _repl_umath(m):
        tok = m.group(1)
        out = []
        i = 0
        while i < len(tok):
            ch = tok[i]
            if ch in "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ":
                j = i
                while j < len(tok) and tok[j] in "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱ":
                    j += 1
                out.append("^{" + tok[i:j].translate(_UNICODE_SUPERSCRIPTS) + "}")
                i = j
            elif ch in "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎":
                j = i
                while j < len(tok) and tok[j] in "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎":
                    j += 1
                out.append("_{" + tok[i:j].translate(_UNICODE_SUBSCRIPTS) + "}")
                i = j
            else:
                mapped = _unicode_math_char_to_latex(ch)
                out.append(mapped if mapped is not None else ch)
                i += 1
        return f"${''.join(out).strip()}$"

    body = umath_char_re.sub(_repl_umath, body)

    # Standalone Unicode superscripts/subscripts attached to ASCII (e.g., m² -> m$^{2}$)
    body = sup_re.sub(lambda m: f"$^{{{m.group(1).translate(_UNICODE_SUPERSCRIPTS)}}}$", body)
    body = sub_re.sub(lambda m: f"$_{{{m.group(1).translate(_UNICODE_SUBSCRIPTS)}}}$", body)

    # Merge adjacent $...$$...$ into a single $...$
    body = re.sub(r"\$\s*\$", " ", body)

    # Restore protected tokens
    for idx in range(len(protected) - 1, -1, -1):
        body = body.replace(f"@@@UMPROT_{idx}@@@", protected[idx])

    return preamble + (r"\begin{document}" if r"\begin{document}" in tex else "") + body


# ---------------------------------------------------------------------------
# Step 4: Hebrew / RTL cleanup
# ---------------------------------------------------------------------------

def _unwrap_command(text, cmd_name):
    """Unwrap \\cmd_name{content} -> content using balanced brace matching."""
    target = f"\\{cmd_name}{{"
    while target in text:
        idx = text.find(target)
        start = idx + len(target)
        depth = 1
        i = start
        while i < len(text) and depth > 0:
            if text[i] == "{" and (i == 0 or text[i - 1] != "\\"):
                depth += 1
            elif text[i] == "}" and (i == 0 or text[i - 1] != "\\"):
                depth -= 1
            i += 1
        if depth == 0:
            content = text[start:i - 1]
            text = text[:idx] + content + text[i:]
        else:
            break
    return text


def _convert_or_unwrap_lr(text):
    """Convert \\LR{english} to \\textenglish{english}, or unwrap if math/numbers."""
    target = "\\LR{"
    while target in text:
        idx = text.find(target)
        start = idx + len(target)
        depth = 1
        i = start
        while i < len(text) and depth > 0:
            if text[i] == "{" and (i == 0 or text[i - 1] != "\\"):
                depth += 1
            elif text[i] == "}" and (i == 0 or text[i - 1] != "\\"):
                depth -= 1
            i += 1
        if depth == 0:
            content = text[start:i - 1]
            trimmed = content.strip()
            if (trimmed.startswith(r'\(') and trimmed.endswith(r'\)')) or \
               (trimmed.startswith('$') and trimmed.endswith('$')) or \
               re.fullmatch(r'[\d\s.,;:/\-()]+', trimmed):
                replacement = content
            else:
                replacement = f"\\textenglish{{{content}}}"
            text = text[:idx] + replacement + text[i:]
        else:
            break
    return text


def _fix_hebrew(tex, lang):
    """Fix Hebrew/RTL issues in Pandoc output."""
    if lang.lower() not in RTL_LANGUAGES:
        return tex

    tex = _unwrap_command(tex, "RL")
    tex = _unwrap_command(tex, "texthebrew")
    tex = _convert_or_unwrap_lr(tex)
    tex = re.sub(r'\\RL\{\s*\}', '', tex)

    if r'\begin{document}' in tex:
        preamble, body = tex.split(r'\begin{document}', 1)
        body = r'\begin{document}' + body
    else:
        preamble = ""
        body = tex

    from ...config import HEBREW_CHAR_PATTERN

    def _fix_punctuation(line):
        # Case 1: Leading punctuation on Hebrew line
        m = re.match(r'^(\s*(?:\\item(?:\s*\[[^\]]*\])?\s*)?)([.?!:;])\s*([\u0590-\u05FF].*)$', line)
        if m:
            prefix, punct, rest = m.group(1), m.group(2), m.group(3)
            if not re.search(r'[.?!:;]\s*$', rest):
                line = f"{prefix}{rest}{punct}"
            else:
                line = f"{prefix}{rest}"

        # Case 2: Punctuation before inline English/math at line end
        line = re.sub(
            r'([\u0590-\u05FF])\s*([.?!])\s*([A-Za-z][A-Za-z0-9\s\-]*)\s*$',
            r'\1 \3\2',
            line
        )
        line = re.sub(
            r'([\u0590-\u05FF])\s*([.?!])\s*(\\\([^\)]+\\\)|\$[^$\n]+\$)\s*$',
            r'\1 \3\2',
            line
        )

        # Case 3: Trailing punctuation inside \textenglish{} at sentence end
        line = re.sub(r'\\textenglish\{([^}]+?)\s*([.?!])\}\s*$', r'\\textenglish{\1}\2', line)
        return line

    def _process_paragraph(para):
        if not re.search(HEBREW_CHAR_PATTERN, para):
            return para

        lines = para.split('\n')
        para = '\n'.join(_fix_punctuation(l) for l in lines)

        protected = []

        def protect(m):
            idx = len(protected)
            protected.append(m.group(0))
            return f"@@@PROT_{idx}@@@"

        # 1. Protect lines starting with LaTeX configuration / counter / longtable header macros
        lines = para.split("\n")
        safe_lines = []
        for line in lines:
            stripped = line.strip()
            if (stripped.startswith(r"\def") or stripped.startswith(r"{\def") or
                    stripped.startswith(r"\setcounter") or stripped.startswith(r"\setlength") or
                    stripped.startswith(r"\newcounter") or stripped.startswith(r"\begin{longtable") or
                    stripped.startswith(r"\begin{tabular") or stripped.startswith(r"\end{longtable") or
                    stripped.startswith(r"\end{tabular") or stripped.startswith(r"\multicolumn{") or
                    stripped.startswith(">{\\ragged") or stripped.startswith(">{\\centering")):
                safe_lines.append(protect(re.match(r'.*', line)))
            else:
                safe_lines.append(line)
        para = "\n".join(safe_lines)

        # 1b. Protect TeX comments (% ...) so English words in comments are never wrapped
        para = re.sub(r"(?<!\\)%[^\n]*", protect, para)

        # 2. Protect math blocks and inline math
        para = re.sub(r'\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\]|\\\([\s\S]*?\\\)|\$[^$\n]+\$', protect, para)
        para = re.sub(
            r'\\begin\{(?:equation|align|gather|multline|matrix|bmatrix|pmatrix)\*?\}[\s\S]*?'
            r'\\end\{(?:equation|align|gather|multline|matrix|bmatrix|pmatrix)\*?\}',
            protect, para
        )

        # 3. Protect command definitions, counter ops, labels, citations, refs, hyperref, includegraphics, colors
        para = re.sub(
            r'\\(?:cite|ref|eqref|label|pageref|url|href|hyperref|hyperlink|hypertarget|includegraphics|textcolor|'
            r'iphoqbox|iphoqblock|captionof|addcontentsline|'
            r'arabic|alph|roman|Alph|Roman|setcounter|addtocounter|value|newcounter|setlength|addtolength|def|let|'
            r'renewcommand|newcommand|providecommand)\*?(?:\[[^\]]*\])?(?:\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\})*',
            protect, para
        )

        # 4. Protect environments and already-wrapped English
        para = re.sub(r'\\(?:textenglish|en)\{[^}]+\}', protect, para)
        para = re.sub(r'\\foreignlanguage\{english\}\{[^}]+\}', protect, para)
        para = re.sub(r'\\begin\{[^}]+\}(?:\[[^\]]*\])?(?:\{[^}]*\})?|\\end\{[^}]+\}', protect, para)

        # 5. Protect LaTeX command names
        para = re.sub(r'\\[a-zA-Z]+\*?', protect, para)

        english_phrase_pattern = (
            r'\b(?:[A-Za-z0-9]*[A-Za-z][A-Za-z0-9]*)(?:[\s\-]+(?:[A-Za-z0-9]*[A-Za-z][A-Za-z0-9]+|[A-Za-z0-9]+))*\b'
        )

        def repl_english(m):
            matched = m.group(0).strip()
            if matched.startswith("@@@PROT_") and matched.endswith("@@@"):
                return matched
            return f"\\textenglish{{{matched}}}"

        para = re.sub(english_phrase_pattern, repl_english, para)

        for idx in range(len(protected) - 1, -1, -1):
            para = para.replace(f"@@@PROT_{idx}@@@", protected[idx])

        return para

    paragraphs = re.split(r'(\n\s*\n)', body)
    fixed_paragraphs = [
        part if part.strip() == "" else _process_paragraph(part)
        for part in paragraphs
    ]
    return preamble + "".join(fixed_paragraphs)


# ---------------------------------------------------------------------------
# Step 5: Structural fixes (hypertarget, media paths, alt cleanup, numbered eq tables,
#         per-heading unnumbered sections, TOC)
# ---------------------------------------------------------------------------

def _strip_alt_from_includegraphics_opts(opts: str) -> str:
    """Remove Pandoc's verbose `alt={...}` option from \\includegraphics[...] options."""
    if not opts or "alt=" not in opts:
        return opts
    # Strip alt={...} with balanced braces
    out = re.sub(r",?\s*alt=\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}", "", opts)
    out = re.sub(r"\[\s*,\s*", "[", out)
    out = re.sub(r",\s*\]", "]", out)
    if out.strip() == "[]":
        return ""
    return out


def _reconstruct_equation_tables(tex: str) -> str:
    """Convert single-row 2/3-column Word equation tables (e.g., `math & (1)`) into
    clean `\\begin{equation}\\label{eq:1}...\\end{equation}` blocks.
    """
    def _repl_tbl(m):
        block = m.group(0)
        body = block
        # Extract data rows after \endlastfoot, \endhead, or \toprule
        if r"\endlastfoot" in body:
            body = body.split(r"\endlastfoot", 1)[1]
        elif r"\endhead" in body:
            body = body.split(r"\endhead", 1)[1]
        body = re.sub(r"\\end\{(?:longtable|tabular)\}[\s\S]*", "", body)
        body = re.sub(r"\\noalign\{\}", "", body)
        body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|endlastfoot|endfoot)\b", "", body)
        rows = [r.strip() for r in re.split(r"\\tabularnewline|\\\\", body) if r.strip()]
        if len(rows) != 1:
            return block

        cells = [c.strip() for c in rows[0].split("&")]
        if len(cells) not in (2, 3):
            return block

        eq_num = None
        math_expr = None
        other_nonempty = 0
        for c in cells:
            c_clean = re.sub(r"\\(?:raggedright|raggedleft|centering|arraybackslash|textbf)\b", "", c).strip("{} \t\n")
            if not c_clean:
                continue
            num_m = re.fullmatch(r"\((\d+(?:\.\d+)?)\)", c_clean)
            if num_m and eq_num is None:
                eq_num = num_m.group(1)
                continue
            math_m = re.fullmatch(r"(?:\\\(([\s\S]+)\\\)|\\\[([\s\S]+)\\\]|\$([\s\S]+)\$|\$\$([\s\S]+)\$\$)", c_clean)
            if math_m and math_expr is None:
                math_expr = next(g for g in math_m.groups() if g is not None).strip()
                continue
            other_nonempty += 1

        if eq_num and math_expr and other_nonempty == 0:
            safe_lbl = eq_num.replace(".", "_")
            return f"\\begin{{equation}}\\label{{eq:{safe_lbl}}}\n{math_expr}\n\\end{{equation}}"

        return block

    # Match optional Pandoc {\def\LTcaptype{none} ... } wrapper around longtable/tabular
    return re.sub(
        r"(?:\{\\def\\LTcaptype\{none\}[^\n]*\n\s*)?\\begin\{(?:longtable|tabular)\}[\s\S]*?\\end\{(?:longtable|tabular)\}(?:\s*\})?",
        _repl_tbl,
        tex,
    )


def _bkmk_to_label(bkmk_name: str) -> str:
    """Convert Word bookmark `BKMK_eq_foo` back to a clean LaTeX label `eq:foo`."""
    if not bkmk_name:
        return ""
    clean = bkmk_name[5:] if bkmk_name.startswith("BKMK_") else bkmk_name
    for pfx in ("eq", "fig", "tab", "sec", "subsec", "chap", "thm", "lem", "ex"):
        if clean.startswith(pfx + "_"):
            return pfx + ":" + clean[len(pfx) + 1:]
    return clean


def _convert_image_width_to_textwidth(opts: str, body_width_in: float) -> str:
    """Convert Pandoc's `width=Xin,height=Yin` options to proportional `width=0.XX\\textwidth`
    (dropping `height=...` so aspect ratio is preserved cleanly in LaTeX & LyX).
    """
    if not opts:
        return opts
    if r"\textwidth" in opts or r"\linewidth" in opts or r"\columnwidth" in opts:
        return opts

    wm = re.search(r"width\s*=\s*([\d.]+)\s*(in|cm|mm|pt)", opts)
    if not wm:
        return opts
    val, unit = float(wm.group(1)), wm.group(2)
    inches = val if unit == "in" else (val / 2.54 if unit == "cm" else (val / 25.4 if unit == "mm" else val / 72.27))
    frac = round(min(0.95, max(0.15, inches / max(2.0, body_width_in))), 2)

    # Strip old width=... and height=... while preserving other options if any
    inner = opts.strip()[1:-1]
    parts = [p.strip() for p in inner.split(",") if p.strip()]
    new_parts = [f"width={frac:.2f}\\textwidth"]
    for p in parts:
        if re.match(r"^(?:width|height)\s*=", p):
            continue
        new_parts.append(p)
    return "[" + ",".join(new_parts) + "]"


def _extract_inline_images_and_captions(tex: str) -> str:
    """Clean inline images in headings/text and wrap captioned images in figure floats:
    1. Pull \\includegraphics out of \\section / \\subsection / \\subsubsection headings.
    2. Separate \\includegraphics glued onto text lines (like inside \\item) onto its own block.
    3. Wrap images with caption BELOW (plain or \\begin{quote}...) or short bold/ul caption ABOVE
       into \\begin{figure}[htbp]\\centering...\\caption{...}\\end{figure}.
    4. Center standalone uncaptioned images via \\begin{center}...\\end{center}.
    """
    if r"\includegraphics" not in tex:
        return tex

    # 1. Pull \includegraphics out of section headings (e.g., vodka_lab.tex \section[...]{\texorpdfstring{\protect\includegraphics...}Title})
    sec_pat = re.compile(r"\\((?:sub)*section\*?)(?![A-Za-z@])")
    out = []
    i = 0
    while i < len(tex):
        m = sec_pat.search(tex, i)
        if not m:
            out.append(tex[i:])
            break
        parsed = parse_latex_command_args(tex, m.end(), num_mandatory=1, allow_optional=True)
        if not parsed:
            out.append(tex[i:m.end()])
            i = m.end()
            continue
        opt, args, end_pos = parsed
        arg_txt = args[0]
        if r"\includegraphics" in arg_txt:
            imgs = re.findall(r"(?:\\protect\s*)?(\\includegraphics(?:\[[^\]]*\])?\{[^}]+\})", arg_txt)
            # Use optional short title if Pandoc provided one (clean!), else strip \includegraphics + \texorpdfstring
            if opt and opt.strip():
                clean_title = opt.strip()
            else:
                clean_title = re.sub(r"(?:\\protect\s*)?\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}", "", arg_txt)
                clean_title = re.sub(r"\\texorpdfstring\{([^}]*)\}\{([^}]*)\}", r"\2", clean_title).strip()
            out.append(tex[i:m.start()])
            for im in imgs:
                out.append(f"\n\\begin{{center}}\n{im}\n\\end{{center}}\n\n")
            out.append(f"\\{m.group(1)}{{{clean_title}}}")
            i = end_pos
            continue
        out.append(tex[i:end_pos])
        i = end_pos
    tex = "".join(out)

    # 2. Separate \includegraphics glued onto prose text lines (skip if already inside figure/center/caption)
    lines = tex.split("\n")
    sep_lines = []
    in_fig = False
    for line in lines:
        if r"\begin{figure}" in line:
            in_fig = True
        if r"\end{figure}" in line:
            in_fig = False
            sep_lines.append(line)
            continue
        if not in_fig and r"\includegraphics" in line:
            stripped = line.strip()
            if not re.fullmatch(r"\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}", stripped) and not stripped.startswith(r"\begin{center}"):
                # Split inline image out cleanly
                img_m = re.search(r"(\\includegraphics(?:\[[^\]]*\])?\{[^}]+\})", line)
                if img_m:
                    before = line[:img_m.start()].rstrip()
                    after = line[img_m.end():].lstrip()
                    if before:
                        sep_lines.append(before)
                    sep_lines.append("")
                    sep_lines.append(img_m.group(1))
                    sep_lines.append("")
                    if after:
                        sep_lines.append(after)
                    continue
        sep_lines.append(line)
    tex = "\n".join(sep_lines)

    # Helper to strip redundant "Figure 1:" / "איור 1:" / "תרשים 1.1:" prefix + \textbf{\ul{...}}
    def _unwrap_text_wrappers(txt: str) -> str:
        c = txt.strip()
        for _ in range(4):
            prev = c
            c = re.sub(r"\\(?:textbf|ul|uline|emph)\{([^{}]*)\}", r"\1", c).strip()
            if c == prev:
                break
        return c

    def _clean_caption_text(raw_cap: str) -> str:
        c = _unwrap_text_wrappers(raw_cap)
        c = re.sub(r"^(?:Figure|Fig\.?|איור|תרשים)\s*[\d\.]*\s*[:.\-–]?\s*", "", c, flags=re.IGNORECASE).strip()
        # Strip leading \label{...} if embedded
        c = re.sub(r"^\\label\{[^}]+\}\s*", "", c).strip()
        return c

    # 3a. Caption BELOW in \begin{quote}...\end{quote} (like Keplers_equations)
    fig_quote_re = re.compile(
        r"(?m)^[ \t]*(\\includegraphics(?:\[[^\]]*\])?\{[^}]+\})[ \t]*\n\s*\n"
        r"\\begin\{quote\}\s*\n([\s\S]{1,450}?)\n\\end\{quote\}[ \t]*$"
    )

    def _repl_fig_quote(m):
        inc = m.group(1).strip()
        q_body = m.group(2).strip().replace("\n", " ")
        if re.match(r"^(?:Figure|Fig\.?|איור|תרשים)\s*(?:\\label\{[^}]+\})?\s*\d+", q_body, re.IGNORECASE):
            lbl_m = re.search(r"\\label\{([^}]+)\}", q_body)
            lbl_str = f"\n\\label{{{_bkmk_to_label(lbl_m.group(1))}}}" if lbl_m else ""
            cap_text = _clean_caption_text(q_body)
            return f"\\begin{{figure}}[htbp]\n\\centering\n{inc}\n\\caption{{{cap_text}}}{lbl_str}\n\\end{{figure}}"
        return m.group(0)

    tex = fig_quote_re.sub(_repl_fig_quote, tex)

    # 3b. Plain caption BELOW ("Figure N: ..." or "איור N: ..." or "תרשים N: ...")
    fig_cap_below_re = re.compile(
        r"(?m)^([ \t]*\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}[ \t]*)\n\s*\n"
        r"((?:Figure|Fig\.?|איור|תרשים)\s+(?:\\label\{([^}]+)\})?[\d\.]+\s*[:.]\s*([^\n]{1,350}))$"
    )

    def _repl_fig_below(m):
        inc = m.group(1).strip()
        lbl_raw = m.group(3)
        cap_text = _clean_caption_text(m.group(4))
        lbl_str = f"\n\\label{{{_bkmk_to_label(lbl_raw)}}}" if lbl_raw else ""
        return f"\\begin{{figure}}[htbp]\n\\centering\n{inc}\n\\caption{{{cap_text}}}{lbl_str}\n\\end{{figure}}"

    tex = fig_cap_below_re.sub(_repl_fig_below, tex)

    # 3c. Short bold/underlined caption ABOVE (like exp2_report: \textbf{\ul{תרשים 1.1: ...}} + \includegraphics)
    fig_cap_above_re = re.compile(
        r"(?m)^([^\n]{1,280})\n\s*\n"
        r"([ \t]*\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}[ \t]*)$"
    )

    def _repl_fig_above(m):
        top_line = m.group(1).strip()
        inc = m.group(2).strip()
        plain_top = _unwrap_text_wrappers(top_line)
        if re.match(r"^(?:Figure|Fig\.?|איור|תרשים)\s*[\d\.]+\s*[:.]", plain_top, re.IGNORECASE):
            cap_text = _clean_caption_text(top_line)
            return f"\\begin{{figure}}[htbp]\n\\centering\n{inc}\n\\caption{{{cap_text}}}\n\\end{{figure}}"
        return m.group(0)

    tex = fig_cap_above_re.sub(_repl_fig_above, tex)

    # 4. Center any remaining standalone uncaptioned images (outside figure/center/tabular)
    lines = tex.split("\n")
    out_lines = []
    in_fig_or_ctr = False
    for line in lines:
        if re.search(r"\\begin\{(?:figure|center|tabular|longtable)\}", line):
            in_fig_or_ctr = True
        if re.search(r"\\end\{(?:figure|center|tabular|longtable)\}", line):
            in_fig_or_ctr = False
            out_lines.append(line)
            continue
        if not in_fig_or_ctr and re.fullmatch(r"\s*\\includegraphics(?:\[[^\]]*\])?\{[^}]+\}\s*", line):
            out_lines.append(f"\\begin{{center}}\n{line.strip()}\n\\end{{center}}")
        else:
            out_lines.append(line)
    return "\n".join(out_lines)


def _clean_unicode_section_labels(tex: str) -> str:
    """Replace Pandoc's ugly hex-encoded Unicode section labels (`\\label{ux5d7ux5dc...}`)
    with clean, sequential labels (`sec:1`, `subsec:1`, etc.) while updating any references.
    """
    hex_lbls = re.findall(r"\\label\{(ux[0-9a-f]{3}[A-Za-z0-9_.-]*)\}", tex)
    if not hex_lbls:
        return tex

    counters = {"part": 0, "chapter": 0, "section": 0, "subsection": 0, "subsubsection": 0}
    pfx_map = {"part": "part", "chapter": "chap", "section": "sec", "subsection": "subsec", "subsubsection": "subsubsec"}
    used_new = set(re.findall(r"\\label\{([^}]+)\}", tex))
    remap: Dict[str, str] = {}

    # Detect heading level preceding each hex label
    for m in re.finditer(
        r"\\(part|chapter|(?:sub)*section)\*?\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}\s*\\label\{(ux[0-9a-f]{3}[A-Za-z0-9_.-]*)\}",
        tex,
    ):
        lvl, old_lbl = m.group(1), m.group(2)
        if old_lbl in remap:
            continue
        counters[lvl] = counters.get(lvl, 0) + 1
        pfx = pfx_map.get(lvl, "sec")
        cand = f"{pfx}:{counters[lvl]}"
        while cand in used_new:
            counters[lvl] += 1
            cand = f"{pfx}:{counters[lvl]}"
        used_new.add(cand)
        remap[old_lbl] = cand

    # Fallback for any remaining hex labels not directly adjacent to a heading
    rem_idx = 0
    for old_lbl in hex_lbls:
        if old_lbl not in remap:
            rem_idx += 1
            cand = f"lbl:{rem_idx}"
            while cand in used_new:
                rem_idx += 1
                cand = f"lbl:{rem_idx}"
            used_new.add(cand)
            remap[old_lbl] = cand

    for old_lbl, new_lbl in remap.items():
        tex = tex.replace(f"\\label{{{old_lbl}}}", f"\\label{{{new_lbl}}}")
        tex = tex.replace(f"\\ref{{{old_lbl}}}", f"\\ref{{{new_lbl}}}")
        tex = tex.replace(f"\\eqref{{{old_lbl}}}", f"\\eqref{{{new_lbl}}}")
        tex = tex.replace(f"\\pageref{{{old_lbl}}}", f"\\pageref{{{new_lbl}}}")
        tex = tex.replace(f"\\hyperref[{old_lbl}]", f"\\hyperref[{new_lbl}]")
    return tex


def _reconstruct_seq_equations_and_captions(tex: str, docx_meta: Optional[Dict] = None) -> str:
    """Reconstruct standalone ptab+SEQ numbered-equation lines and inline/captioned figures."""
    seq_bkmks = list((docx_meta or {}).get("seq_eq_bookmarks") or [])
    eq_idx = [0]

    eq_line_re = re.compile(
        r"(?m)^[ \t]*\\\(([^\n]+?)\\\)[ \t]*\((?:\\label\{([^}]+)\})?(\d+)\)[ \t]*$"
    )

    def _repl_seq_eq(m):
        expr = m.group(1).strip()
        inline_lbl = m.group(2)
        lbl = ""
        if inline_lbl:
            lbl = _bkmk_to_label(inline_lbl)
        elif eq_idx[0] < len(seq_bkmks):
            _cnum, bm = seq_bkmks[eq_idx[0]]
            lbl = _bkmk_to_label(bm) if bm else ""
        eq_idx[0] += 1
        lbl_str = f"\\label{{{lbl}}}" if lbl else ""
        return f"\\begin{{equation}}{lbl_str}\n{expr}\n\\end{{equation}}"

    tex = eq_line_re.sub(_repl_seq_eq, tex)
    tex = _extract_inline_images_and_captions(tex)
    return tex


def _promote_missed_headings(tex: str, docx_meta: Optional[Dict] = None) -> str:
    """Promote plain paragraphs that were Heading1/Heading2/Heading3 in word/document.xml
    but emitted as plain text by Pandoc (e.g., when styles.xml lacked <w:outlineLvl>).
    """
    headings_map = (docx_meta or {}).get("headings_by_text") or {}
    if not headings_map or r"\begin{document}" not in tex:
        return tex

    preamble, body = tex.split(r"\begin{document}", 1)
    lvl_cmd = {1: "section", 2: "subsection", 3: "subsubsection"}

    lines = body.split("\n")
    out_lines = []
    for line in lines:
        stripped = line.strip()
        # Only promote standalone plain lines (not already a \section or inside a command)
        if stripped and not stripped.startswith("\\"):
            plain = re.sub(r"\\textbf\{([^{}]*)\}", r"\1", stripped).strip()
            if plain in headings_map:
                lvl, is_num = headings_map[plain]
                cmd = lvl_cmd.get(lvl, "section")
                star = "" if is_num else "*"
                out_lines.append(f"\\{cmd}{star}{{{stripped}}}")
                continue
        out_lines.append(line)

    return preamble + r"\begin{document}" + "\n".join(out_lines)


def _fix_structure(tex, docx_meta: Optional[Dict] = None, body_width_in: float = 6.27):
    """Fix structural issues in Pandoc's LaTeX output."""
    # 1. Convert Pandoc \hypertarget wrapping section headings -> \section + \label
    def repl_heading_hypertarget(m):
        target_id = m.group(1).strip()
        heading_cmd = m.group(2).strip()
        inner_label = m.group(3)
        if inner_label:
            return f"{heading_cmd}\n{inner_label.strip()}"
        return f"{heading_cmd}\n\\label{{{target_id}}}"

    heading_pattern = (
        r'\\hypertarget\{([^}]+)\}\{(?:%[^\n]*)?\s*'
        r'(\\(?:part|chapter|(?:sub)*section|paragraph|subparagraph)\*?\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\})\s*'
        r'(\\label\{[^}]+\})?\s*\}'
    )
    tex = re.sub(heading_pattern, repl_heading_hypertarget, tex)

    # 2. Convert remaining standalone \hypertarget{label}{} to \label{label}
    tex = re.sub(r'\\hypertarget\{([^}]+)\}\{\s*\}', r'\\label{\1}', tex)
    tex = re.sub(r'\\hypertarget\{([^}]+)\}\{([^{}]+)\}', r'\\label{\1}\2', tex)

    # 3. Clean \includegraphics paths, strip noisy alt={...}, and convert inches -> \textwidth %
    def repl_img(m):
        opts = _strip_alt_from_includegraphics_opts(m.group(1) or "")
        opts = _convert_image_width_to_textwidth(opts, body_width_in)
        raw_path = m.group(2).strip()
        clean_path = raw_path.replace('\\', '/')
        media_m = re.search(r'(?:^|.*/)(media/[^}]+)$', clean_path, re.IGNORECASE)
        if media_m:
            clean_path = media_m.group(1)
        return f"\\includegraphics{opts}{{{clean_path}}}"

    tex = re.sub(r'\\includegraphics(\[(?:[^\[\]]|\{[^{}]*\})*\])?\{([^}]+)\}', repl_img, tex)

    # 4. Remove redundant \hfill\break before headings
    tex = re.sub(r'\\hfill\\break\s*(?=\n\s*\\(?:part|chapter|(?:sub)*section))', '', tex)

    # 5. Promote headings that Pandoc missed because styles.xml lacked outlineLvl
    tex = _promote_missed_headings(tex, docx_meta=docx_meta)

    # 6. Per-heading unnumbered section conversion when document has mixed numbered/unnumbered headings
    if docx_meta and docx_meta.get("has_numbered_headings") and docx_meta.get("unnumbered_heading_texts"):
        unnum_set = docx_meta["unnumbered_heading_texts"]

        def _star_unnumbered(m):
            cmd, title = m.group(1), m.group(2)
            plain = re.sub(r"\\[A-Za-z]+\{([^{}]*)\}", r"\1", title).strip()
            if plain in unnum_set:
                return f"\\{cmd}*{{{title}}}"
            return m.group(0)

        tex = re.sub(r'\\((?:sub)*section)\{([^{}]+)\}', _star_unnumbered, tex)

    # 7. Reconstruct Word 2/3-col numbered equation tables -> \begin{equation}
    tex = _reconstruct_equation_tables(tex)

    # 8. Reconstruct ptab+SEQ equation lines & figure floats with captions
    tex = _reconstruct_seq_equations_and_captions(tex, docx_meta=docx_meta)

    # 9. Clean BKMK_ prefix and ugly Pandoc ux5d7... hex section labels
    tex = re.sub(r'\\label\{(BKMK_[^}]+)\}', lambda m: f"\\label{{{_bkmk_to_label(m.group(1))}}}", tex)
    tex = _clean_unicode_section_labels(tex)

    # 10. Inject \tableofcontents if Word TOC was detected and not already emitted
    if docx_meta and docx_meta.get("has_toc") and r"\tableofcontents" not in tex and r"\begin{document}" in tex:
        tex = tex.replace(r"\begin{document}", "\\begin{document}\n\\tableofcontents\n", 1)
        # Remove Pandoc's redundant empty "Table of Contents" heading emitted alongside the SDT TOC
        tex = re.sub(r"(?m)^\\section\*?\{(?:Table of Contents|תוכן עניינים)\}(?:\\label\{[^}]+\})?\s*\n?", "", tex)

    return tex


# ---------------------------------------------------------------------------
# Master entry point
# ---------------------------------------------------------------------------

def convert(input_docx_path, output_tex_path, *, lang="auto", style="auto", preamble_path=None):
    """Convert a .docx file to a clean, compilable .tex file."""
    check_pandoc()

    resolved_lang = detect_docx_language(input_docx_path) if (not lang or lang.lower() == "auto") else lang.lower()
    resolved_style = detect_docx_style(input_docx_path, style)
    apply_rtl = resolved_lang in RTL_LANGUAGES

    tex_dir = os.path.dirname(os.path.abspath(output_tex_path))
    if tex_dir:
        os.makedirs(tex_dir, exist_ok=True)

    print(f"[ docx2tex ] Converting {input_docx_path}")
    print(f"  Language: {resolved_lang} ({'RTL' if apply_rtl else 'LTR'})")
    print(f"  Style   : {resolved_style}")

    # Inspect DOCX XML metadata before Pandoc
    docx_meta = inspect_docx_metadata(input_docx_path)

    # Step 1: Pandoc base conversion
    print("[ Pandoc ] docx -> tex")
    _run_pandoc_docx_to_tex(input_docx_path, output_tex_path, tex_dir)

    # Step 2-6: Post-processing
    content, _ = read_file_robustly(output_tex_path)

    print("[ Preamble ] Fixing preamble...")
    content = _fix_preamble(
        content, resolved_lang, resolved_style, preamble_path,
        docx_path=input_docx_path, docx_meta=docx_meta,
    )

    print("[ Math ] Cleaning up math...")
    content = _fix_math(content)
    content = _fix_unicode_math(content)

    if apply_rtl:
        print("[ Hebrew ] Fixing RTL/Hebrew issues...")
        content = _fix_hebrew(content, resolved_lang)

    print("[ Structure ] Fixing document structure...")
    body_width_in = extract_docx_body_width_in(input_docx_path)
    content = _fix_structure(content, docx_meta=docx_meta, body_width_in=body_width_in)

    if resolved_style == "ipho":
        print("[ IPhO ] Reconstructing IPhO elements...")
        from ...custom_styles.ipho.docx2tex import postprocess_ipho_tex_from_docx
        content = postprocess_ipho_tex_from_docx(content, resolved_lang, docx_meta=docx_meta)
    elif resolved_style == "review":
        print("[ Review ] Reconstructing Olympiad Review elements...")
        from ...custom_styles.review.docx2tex import postprocess_review_tex_from_docx
        content = postprocess_review_tex_from_docx(content, resolved_lang, docx_meta=docx_meta)
    elif resolved_style != "general":
        from ...custom_styles.yaml_loader import get_custom_style, postprocess_custom_tex_from_docx
        sdirs = [os.path.dirname(os.path.abspath(input_docx_path)), tex_dir]
        cspec = get_custom_style(resolved_style, extra_dirs=sdirs)
        if cspec:
            print(f"[ Custom Style ] Reconstructing '{resolved_style}' elements...")
            content = postprocess_custom_tex_from_docx(content, cspec, resolved_lang, docx_meta=docx_meta)

    from ...core.roundtrip_meta import read_roundtrip_meta_from_docx, apply_roundtrip_meta_to_tex
    rt_meta = read_roundtrip_meta_from_docx(input_docx_path)
    if rt_meta:
        print("[ Metadata ] Applying saved round-trip metadata (labels, macros, packages)...")
        content = apply_roundtrip_meta_to_tex(content, rt_meta, resolved_lang)

    with open(output_tex_path, "w", encoding="utf-8") as f:
        f.write(content)

    print(f"[ docx2tex ] Done! Output: {output_tex_path}")
    return output_tex_path
