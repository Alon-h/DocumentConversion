r"""
LaTeX (.tex) -> Markdown (.md) converter.

Produces clean, readable GitHub/Obsidian-compatible Markdown with:
- YAML frontmatter metadata (title, lang, dir, style, margins, bib, style metadata)
- Clean $$...$$ display math (with \tag{N} + <!-- label:... -->) and $...$ inline math
- Clickable cross-reference links [(1)](#eq:...), [Figure 1](#fig:...), [Section 1](#sec:...)
- <a id="..."></a> anchors on labeled headings, figures, tables, equations, and boxes
- Rendered TikZ PNGs and portable relative media/ image paths
- Generated inline Table of Contents at \tableofcontents
- First-class support for IPhO v1.1 and Olympiad Review v1.1 callouts & rubrics
"""

import os
import re
import shutil
import subprocess
import sys
import uuid
from typing import Dict, List, Optional, Tuple

from ...config import (
    COLORS, ENGLISH_REF_PREFIXES, HEBREW_REF_PREFIXES, PANDOC_PATH, RTL_LANGUAGES,
)
from ...core.images import find_image_candidate
from ...core.lang_detect import detect_style_from_text, detect_tex_language
from ...core.templates import extract_margins
from ...core.tex_utils import (
    expand_physics_macros,
    extract_balanced_group,
    fix_latex,
    fix_lyx_macros,
    flatten_latex,
    parse_latex_command_args,
    read_file_robustly,
    replace_latex_command,
    replace_lyx_symbols,
    sanitize_pandoc_unsupported_math,
)
from ...core.tikz import extract_and_render_tikz
from ...core.tools import check_pandoc
from ...converters.tex2docx.converter import _find_bib_file


def _unwrap_prose_lang_commands(tex: str) -> str:
    """Unwrap language switching wrappers in prose & headings while preserving braces."""
    if r"\begin{document}" in tex:
        pre, body = tex.split(r"\begin{document}", 1)
        has_doc = True
    else:
        pre, body = "", tex
        has_doc = False

    # Unwrap {\selectlanguage{english} ...} or {\selectlanguage{hebrew} ...} groups (balanced braces)
    def _strip_selectlang_groups(text: str) -> str:
        out: List[str] = []
        i = 0
        pat = re.compile(r"\{\s*\\selectlanguage\{(?:english|hebrew)\}\s*")
        while i < len(text):
            m = pat.search(text, i)
            if not m:
                out.append(text[i:])
                break
            grp = extract_balanced_group(text, m.start(), "{", "}")
            if not grp:
                out.append(text[i:m.end()])
                i = m.end()
                continue
            inner = re.sub(r"^\s*\\selectlanguage\{(?:english|hebrew)\}\s*", "", grp[0])
            out.append(text[i:m.start()] + inner)
            i = grp[1]
        return "".join(out)

    for _ in range(3):
        body = _strip_selectlang_groups(body)

    # Unwrap \textenglish[...]{...}, \en{...}, \he{...}, \texthebrew[...]{...}, \L, \R, \RL, \LR
    for cmd in ("textenglish", "texthebrew", "foreignlanguage"):
        if cmd == "foreignlanguage":
            body = replace_latex_command(body, cmd, lambda _o, a: a[1], num_mandatory=2)
        else:
            body = replace_latex_command(body, cmd, lambda _o, a: a[0], num_mandatory=1, allow_optional=True)
    for cmd in ("en", "he", "L", "R", "RL", "LR"):
        body = replace_latex_command(body, cmd, lambda _o, a: a[0], num_mandatory=1)

    body = re.sub(r"\\begin\{(?:english|hebrew)\}\s*", "", body)
    body = re.sub(r"\\end\{(?:english|hebrew)\}\s*", "", body)
    body = re.sub(r"^[ \t]*\\selectlanguage\{(?:english|hebrew)\}%?\s*\r?\n?", "", body, flags=re.MULTILINE)
    body = re.sub(r"\\selectlanguage\{(?:english|hebrew)\}%?\s*", "", body)

    # Convert \captionof{figure}{...} / \captionof{table}{...} cleanly using \emph so Pandoc won't escape '*'
    body = replace_latex_command(
        body, "captionof",
        lambda _o, a: f"\n\n\\emph{{{'איור' if a[0].strip() == 'figure' else 'טבלה'}: {a[1].strip()}}}\n\n",
        num_mandatory=2,
    )
    # Strip empty whitespace-only inline math \(\ \) -> space
    body = re.sub(r"\\\(\s*\\\)", " ", body)

    if has_doc:
        return pre + r"\begin{document}" + body
    return body


def _localize_images_for_md(tex: str, tex_dir: str, out_dir: str,
                             extra_search_dirs: Optional[List[str]] = None) -> str:
    """Resolve images, unpack subfloats, copy external images to <out_dir>/media/,
    preferring PNG over EPS, and emit clean relative paths from out_dir.
    """
    abs_out = os.path.abspath(out_dir)
    media_dir = os.path.join(abs_out, "media")

    search_dirs: List[str] = []
    for d in [tex_dir] + list(extra_search_dirs or []) + [abs_out, os.path.dirname(os.path.abspath(tex_dir))]:
        if d and os.path.isdir(d) and os.path.abspath(d) not in search_dirs:
            search_dirs.append(os.path.abspath(d))

    # Unpack \subfloat[cap]{body} and strip subfigure/minipage wrappers
    def _unpack_subfloat(_opt, args, opt_raw=None):
        return args[0]

    i = 0
    out_sf: List[str] = []
    while i < len(tex):
        m = re.search(r"\\subfloat(?:\[([^\]]*)\])?\s*\{", tex[i:])
        if not m:
            out_sf.append(tex[i:])
            break
        out_sf.append(tex[i: i + m.start()])
        cap = (m.group(1) or "").strip()
        grp = extract_balanced_group(tex, i + m.end() - 1, "{", "}")
        if not grp:
            out_sf.append(tex[i + m.start(): i + m.end()])
            i += m.end()
            continue
        inner = grp[0]
        if cap:
            out_sf.append(f"{inner}\n\n*({cap})*\n\n")
        else:
            out_sf.append(inner + "\n\n")
        i = grp[1]
    tex = "".join(out_sf)
    tex = re.sub(r"\\begin\{(?:subfigure|minipage)\}(?:\[[^\]]*\])?\{[^}]+\}", "", tex)
    tex = re.sub(r"\\end\{(?:subfigure|minipage)\}", "", tex)

    # Copy/resolve each \includegraphics
    copied_names: Dict[str, str] = {}

    def _find_img_or_png(raw_path: str) -> Optional[str]:
        clean = raw_path.replace(r'\string"', "").replace('"', "").strip()
        # Prefer .png sibling if original was .eps (browsers/MD viewers cannot render EPS)
        base, ext = os.path.splitext(clean)
        candidates_to_try = [base + ".png", clean] if ext.lower() == ".eps" else [clean]
        for cand_name in candidates_to_try:
            if os.path.isabs(cand_name) and os.path.isfile(cand_name):
                if os.path.splitext(cand_name)[1].lower() == ".eps":
                    png_sib = os.path.splitext(cand_name)[0] + ".png"
                    if os.path.isfile(png_sib):
                        return png_sib
                return cand_name
            for sd in search_dirs:
                found = find_image_candidate(sd, cand_name)
                if found:
                    if os.path.splitext(found)[1].lower() == ".eps":
                        png_sib = os.path.splitext(found)[0] + ".png"
                        if os.path.isfile(png_sib):
                            return png_sib
                    return found
        return None

    def _repl_inc(opt, args):
        raw_p = args[0].strip()
        found = _find_img_or_png(raw_p)
        if not found:
            return f"\\includegraphics{{{raw_p.replace(chr(92), '/')}}}"

        abs_found = os.path.abspath(found)
        try:
            rel = os.path.relpath(abs_found, abs_out)
            is_inside = not rel.startswith("..") and os.path.splitdrive(abs_found)[0].lower() == os.path.splitdrive(abs_out)[0].lower()
        except ValueError:
            rel = ""
            is_inside = False

        if is_inside:
            final_rel = rel.replace("\\", "/")
        else:
            os.makedirs(media_dir, exist_ok=True)
            bname = os.path.basename(abs_found)
            if abs_found in copied_names:
                final_rel = copied_names[abs_found]
            else:
                dst = os.path.join(media_dir, bname)
                if os.path.exists(dst) and os.path.abspath(dst) != abs_found:
                    stem, ext = os.path.splitext(bname)
                    dst = os.path.join(media_dir, f"{stem}_{uuid.uuid4().hex[:5]}{ext}")
                shutil.copy2(abs_found, dst)
                final_rel = os.path.relpath(dst, abs_out).replace("\\", "/")
                copied_names[abs_found] = final_rel

        # Drop LaTeX sizing options so Markdown doesn't emit {width="..."} Pandoc attributes
        return f"\\includegraphics{{{final_rel}}}"

    return replace_latex_command(tex, "includegraphics", _repl_inc, num_mandatory=1, allow_optional=True)


def _extract_color_hex(color_name: str, preamble: str) -> str:
    c = (color_name or "black").strip().lower()
    if c in COLORS:
        return COLORS[c]
    # Check custom \definecolor{name}{HTML}{HEX} or {RGB}{R,G,B}
    m_html = re.search(rf"\\definecolor\{{{re.escape(c)}\}}\{{HTML\}}\{{([0-9A-Fa-f]{{6}})\}}", preamble)
    if m_html:
        return m_html.group(1).upper()
    m_rgb = re.search(rf"\\definecolor\{{{re.escape(c)}\}}\{{RGB\}}\{{\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\}}", preamble)
    if m_rgb:
        return f"{int(m_rgb.group(1)):02X}{int(m_rgb.group(2)):02X}{int(m_rgb.group(3)):02X}"
    return "000000"


def _compute_labels_and_refs(tex: str, apply_rtl: bool, store: Dict[str, str], next_tok,
                             initial_labels: Optional[Dict[str, Tuple[str, str]]] = None) -> str:
    """Resolve sections, figures, tables, equations & cross-references into Pandoc-safe tokens."""
    prefixes = HEBREW_REF_PREFIXES if apply_rtl else ENGLISH_REF_PREFIXES
    label_info: Dict[str, Tuple[str, str]] = dict(initial_labels or {})  # lbl -> (kind, num_str)

    # Scan sequential events for section / figure / table / equation labels
    sec_num = 0
    sub_num = 0
    subsub_num = 0
    fig_num = 0
    tbl_num = 0
    eq_num = 0

    body = tex.split(r"\begin{document}", 1)[1] if r"\begin{document}" in tex else tex

    # 1. Assign numbers to equation/align/gather/multline labels
    eq_re = re.compile(r"\\begin\{(equation|align|eqnarray|gather|multline)(\*?)\}([\s\S]*?)\\end\{\1\2\}")
    for em in eq_re.finditer(body):
        if not em.group(2):
            eq_num += 1
            for lm in re.finditer(r"\\label\{([^}]+)\}", em.group(3)):
                label_info[lm.group(1)] = ("equation", str(eq_num))

    # 2. Assign numbers to figure / table labels
    for fm in re.finditer(r"\\begin\{figure\*?\}([\s\S]*?)\\end\{figure\*?\}", body):
        if r"\caption" in fm.group(1):
            fig_num += 1
            for lm in re.finditer(r"\\label\{([^}]+)\}", fm.group(1)):
                label_info[lm.group(1)] = ("figure", str(fig_num))

    for tm in re.finditer(r"\\begin\{table\*?\}([\s\S]*?)\\end\{table\*?\}", body):
        if r"\caption" in tm.group(1):
            tbl_num += 1
            for lm in re.finditer(r"\\label\{([^}]+)\}", tm.group(1)):
                label_info[lm.group(1)] = ("table", str(tbl_num))

    # 3. Scan sections sequentially for section labels
    sec_re = re.compile(r"\\(section|subsection|subsubsection)(\*?)(?:\[[^\]]*\])?\{|\\label\{([^}]+)\}")
    current_sec_num = "1"
    for sm in sec_re.finditer(body):
        cmd = sm.group(1)
        if cmd:
            if sm.group(2):  # starred
                continue
            if cmd == "section":
                sec_num += 1
                sub_num = 0
                subsub_num = 0
                current_sec_num = str(sec_num)
            elif cmd == "subsection":
                sub_num += 1
                subsub_num = 0
                current_sec_num = f"{sec_num}.{sub_num}"
            elif cmd == "subsubsection":
                subsub_num += 1
                current_sec_num = f"{sec_num}.{sub_num}.{subsub_num}"
        else:
            lbl = sm.group(3)
            if lbl not in label_info:
                kind = "section"
                if lbl.startswith(("fig:", "fig_")):
                    kind = "figure"
                elif lbl.startswith(("tab:", "tbl:")):
                    kind = "table"
                elif lbl.startswith(("eq:", "eqn:")):
                    kind = "equation"
                elif lbl.startswith(("ex:", "example:")):
                    kind = "example"
                label_info[lbl] = (kind, current_sec_num)

    # Helper to format reference links
    def _make_ref_link(cmd: str, lbl: str) -> str:
        kind, num = label_info.get(lbl, ("", ""))
        if cmd == "eqref":
            disp = f"({num})" if num else f"({lbl})"
            return f"[{disp}](#{lbl})"
        if cmd == "figref":
            disp = f"{prefixes['figure']} {num or lbl}"
            return f"[{disp}](#{lbl})"
        if cmd == "tabref":
            disp = f"{prefixes['table']} {num or lbl}"
            return f"[{disp}](#{lbl})"
        if cmd == "secref":
            disp = f"{prefixes['section']} {num or lbl}"
            return f"[{disp}](#{lbl})"
        if cmd == "pageref":
            return f"[{num or lbl}](#{lbl})"
        if cmd in ("autoref", "cref", "Cref", "ref"):
            if kind in ("figure", "table", "section", "equation") and num:
                pfx = prefixes.get(kind, "")
                if cmd == "ref":
                    return f"[{num}](#{lbl})"
                return f"[{pfx} {num}](#{lbl})".strip()
            return f"[{num or lbl}](#{lbl})"
        return f"[{num or lbl}](#{lbl})"

    # Replace \begin{figure} / \begin{table} labels so they become anchors outside figure/table
    def _lift_fig_tbl_labels(text: str) -> str:
        def _repl_env(m):
            blk = m.group(0)
            lbls = re.findall(r"\\label\{([^}]+)\}", blk)
            if not lbls:
                return blk
            blk_clean = re.sub(r"\\label\{[^}]+\}", "", blk)
            anc_toks = []
            for l in lbls:
                t = next_tok("ANCHOR")
                store[t] = f'<a id="{l}"></a>'
                anc_toks.append(t)
            return "\n\n" + "\n".join(anc_toks) + "\n\n" + blk_clean
        text = re.sub(r"\\begin\{(?:figure|table)\*?\}[\s\S]*?\\end\{(?:figure|table)\*?\}", _repl_env, text)
        return text

    tex = _lift_fig_tbl_labels(tex)

    # Replace all \ref-family commands -> MDREF... tokens
    ref_pat = re.compile(
        r"\\(ref|eqref|autoref|cref|Cref|figref|tabref|secref|subsecref|chapref|thmref|lemref|nameref|pageref|vpageref|vref)\{([^}]+)\}"
    )

    def _repl_ref(m):
        cmd, lbl = m.group(1), m.group(2).strip()
        tok = next_tok("REF")
        store[tok] = _make_ref_link(cmd, lbl)
        return tok

    if r"\begin{document}" in tex:
        p, b = tex.split(r"\begin{document}", 1)
        b = ref_pat.sub(_repl_ref, b)
        tex = p + r"\begin{document}" + b
    else:
        tex = ref_pat.sub(_repl_ref, tex)

    return tex


def _extract_display_math_and_remaining_labels(tex: str, store: Dict[str, str], next_tok) -> str:
    """Replace display math environments (and remaining section/box labels) with clean tokens."""
    if r"\begin{document}" not in tex:
        return tex
    pre, body = tex.split(r"\begin{document}", 1)

    eq_num = [0]

    def _format_display_math(env: str, starred: bool, inner: str) -> str:
        lbl_m = re.search(r"\\label\{([^}]+)\}", inner)
        lbl = lbl_m.group(1).strip() if lbl_m else ""
        cleaned = re.sub(r"\\label\{[^}]+\}", "", inner).strip()
        # Strip explicit \nonumber if unnumbered, normalize multiline align/gather -> aligned
        if env in ("align", "eqnarray", "gather", "multline"):
            cleaned = f"\\begin{{aligned}}\n{cleaned}\n\\end{{aligned}}"
        tag_str = ""
        if not starred and env in ("equation", "align", "eqnarray", "gather", "multline"):
            eq_num[0] += 1
            tag_str = f" \\tag{{{eq_num[0]}}}"
        lbl_comment = f"<!-- label:{lbl} -->\n" if lbl else ""
        return f"{lbl_comment}$$\n{cleaned}{tag_str}\n$$"

    # 1. Display environments (equation, align, gather, multline, \[...\], $$...$$)
    disp_re = re.compile(
        r"\\begin\{(equation|align|eqnarray|gather|multline)(\*?)\}([\s\S]*?)\\end\{\1\2\}"
        r"|\\\[([\s\S]*?)\\\]"
        r"|\$\$([\s\S]*?)\$\$"
    )

    def _repl_disp(m):
        tok = next_tok("DMATH")
        if m.group(1):
            env, starred, inner = m.group(1), bool(m.group(2)), m.group(3)
            store[tok] = _format_display_math(env, starred, inner)
        else:
            inner = m.group(4) if m.group(4) is not None else (m.group(5) or "")
            store[tok] = _format_display_math("displaymath", True, inner)
        return f"\n\n{tok}\n\n"

    body = disp_re.sub(_repl_disp, body)

    # 2. Remaining \label{...} (sections, etc.) -> Pandoc-safe anchor tokens
    def _repl_lbl(m):
        lbl = m.group(1).strip()
        tok = next_tok("ANCHOR")
        store[tok] = f'<a id="{lbl}"></a>'
        return f" {tok}"

    body = re.sub(r"\\label\{([^}]+)\}", _repl_lbl, body)
    return pre + r"\begin{document}" + body


def _extract_colors_and_abstract_and_toc(tex: str, preamble: str, apply_rtl: bool,
                                         store: Dict[str, str], next_tok) -> str:
    if r"\begin{document}" not in tex:
        return tex
    pre, body = tex.split(r"\begin{document}", 1)

    # Colors: balanced-brace wrap with MDCOLORSTART... / MDCOLOREND...
    def _repl_color(_opt, args):
        hex_c = _extract_color_hex(args[0], preamble)
        s_tok = next_tok("CLRSTART")
        e_tok = next_tok("CLREND")
        store[s_tok] = f'<span style="color:#{hex_c}">'
        store[e_tok] = "</span>"
        return f"{s_tok}{args[1]}{e_tok}"

    body = replace_latex_command(body, "textcolor", _repl_color, num_mandatory=2)

    # Abstract
    def _repl_abs(m):
        idx_a = int(next_tok("ABS")[5:-1])
        s_tok = f"MDABSSTART{idx_a}X"
        e_tok = f"MDABSEND{idx_a}X"
        hdr = "> [!ABSTRACT] תקציר" if apply_rtl else "> [!ABSTRACT] Abstract"
        store[s_tok] = hdr
        store[e_tok] = ""
        return f"\n\n{s_tok}\n\n{m.group(1).strip()}\n\n{e_tok}\n\n"

    body = re.sub(r"\\begin\{abstract\}([\s\S]*?)\\end\{abstract\}", _repl_abs, body)

    # Table of Contents
    toc_tok = next_tok("TOC")
    store[toc_tok] = "__TOC_PLACEHOLDER__"
    body = re.sub(r"\\tableofcontents(?:\{\})?\b", f"\n\n{toc_tok}\n\n", body)

    return pre + r"\begin{document}" + body


def _slugify_heading(title: str) -> str:
    # Pandoc / GitHub style anchor slug
    s = re.sub(r"`([^`]*)`", r"\1", title)
    s = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", s)
    s = s.strip().lower()
    s = re.sub(r"\s+", "-", s)
    s = re.sub(r"[^\w\u0590-\u05FF-]", "", s)
    return s.strip("-") or "section"


def _build_markdown_toc(md_body: str, apply_rtl: bool) -> str:
    hdr = "## תוכן עניינים" if apply_rtl else "## Table of Contents"
    lines: List[str] = ["<!-- toc -->", hdr]
    seen_entries = 0
    in_code = False
    for ln in md_body.splitlines():
        if ln.strip().startswith(("```", "~~~")):
            in_code = not in_code
            continue
        if in_code:
            continue
        m = re.match(r"^(#{2,3})\s+(.+)$", ln.strip())
        if not m:
            continue
        lvl = len(m.group(1))
        title = m.group(2).strip()
        if title in ("תוכן עניינים", "Table of Contents"):
            continue
        indent = "  " * (lvl - 2)
        slug = _slugify_heading(title)
        lines.append(f"{indent}- [{title}](#{slug})")
        seen_entries += 1
    lines.append("<!-- /toc -->")
    return "\n".join(lines) if seen_entries else f"<!-- toc -->\n{hdr}\n<!-- /toc -->"


def _unescape_pandoc_prose(md: str) -> str:
    """Remove unnecessary Pandoc backslash escapes and empty spans outside code/display math."""
    parts = re.split(r"(```[\s\S]*?```|~~~[\s\S]*?~~~|`[^`\n]*`|\$\$[\s\S]*?\$\$|\$[^$\n]+\$)", md)
    for idx in range(0, len(parts), 2):
        seg = parts[idx]
        seg = re.sub(r"""\\(['".\-()\[\]])""", r"\1", seg)
        # Clean empty underline spans like **[ ]{.underline}**
        seg = re.sub(r"\*\*\[\s*\]\{\.underline\}\*\*|\[\s*\]\{\.underline\}", "", seg)
        # Clean Pandoc [word]{lang="en"} spans
        seg = re.sub(r"\[([^\]]+)\]\{lang=[\"'][^\"']+[\"']\}", r"\1", seg)
        parts[idx] = seg
    res = "".join(parts)
    # Merge adjacent inline math spans like $-$$\hat{r}$ (never touch multiline $$ blocks)
    res = re.sub(r"(?<=\S)\$([^$\n]+)\$\$([^$\n]+)\$(?=\S|[,.;:)\]\s])", r"$\1 \2$", res)
    return res


def convert(input_tex_path: str, output_md_path: Optional[str] = None, *,
            lang: str = "auto",
            style: str = "auto",
            no_tikz: bool = False,
            tikz_format: str = "png",
            tikz_dpi: int = 300,
            extra_search_dirs: Optional[List[str]] = None) -> str:
    """Convert a .tex file to clean Markdown (.md)."""
    check_pandoc()

    if output_md_path is None:
        output_md_path = os.path.splitext(input_tex_path)[0] + ".md"

    tex_dir = os.path.dirname(os.path.abspath(input_tex_path))
    out_dir = os.path.dirname(os.path.abspath(output_md_path)) or tex_dir
    os.makedirs(out_dir, exist_ok=True)
    media_dir = os.path.join(out_dir, "media")

    content, detected_enc = read_file_robustly(input_tex_path)
    print(f"[ tex2md ] Converting {input_tex_path} ({detected_enc.upper()})")

    content = re.sub(r"\\usepackage\[[^]]+\]\{inputenc\}", r"\\usepackage[utf8]{inputenc}", content)
    content = flatten_latex(content, tex_dir)

    resolved_lang = detect_tex_language(content) if (not lang or lang.lower() == "auto") else lang.lower()
    resolved_style = detect_style_from_text(content, style)
    apply_rtl = resolved_lang in RTL_LANGUAGES
    print(f"  Language: {resolved_lang} ({'RTL' if apply_rtl else 'LTR'}), Style: {resolved_style}")

    preamble = content.split(r"\begin{document}", 1)[0] if r"\begin{document}" in content else ""

    # Extract YAML metadata BEFORE macros/stripping
    yaml_meta: Dict[str, object] = {
        "lang": "he" if apply_rtl else "en",
        "dir": "rtl" if apply_rtl else "ltr",
        "style": resolved_style,
    }
    doc_margins = extract_margins(content)
    if any(doc_margins.values()):
        margins_cm = {
            k: round(v / 567.0, 2) for k, v in doc_margins.items() if v is not None
        }
        yaml_meta["margins_cm"] = margins_cm

    m_secnum = re.search(r"\\setcounter\{secnumdepth\}\{(-?\d+)\}", preamble)
    if m_secnum:
        yaml_meta["secnumdepth"] = int(m_secnum.group(1))

    title_m = re.search(r"\\title\s*\{", content)
    extracted_title = ""
    if title_m:
        tgrp = extract_balanced_group(content, title_m.end() - 1, "{", "}")
        if tgrp:
            extracted_title = _unwrap_prose_lang_commands(tgrp[0]).strip()
            yaml_meta["title"] = extracted_title

    if resolved_style == "ipho":
        from ...custom_styles.ipho.tex2md import extract_ipho_metadata
        yaml_meta.update(extract_ipho_metadata(content))
    elif resolved_style == "review":
        from ...custom_styles.review.tex2md import extract_review_metadata
        rmeta = extract_review_metadata(content, apply_rtl)
        yaml_meta["reviewtitle"] = rmeta["title"]
        yaml_meta["reviewsubtitle"] = rmeta["subtitle"]
        yaml_meta["revieworg"] = rmeta["org"]

    # Macro / symbol cleanup (run fix_latex early so \texorpdfstring{\textenglish}{}{X} unwraps before language strip)
    content = fix_lyx_macros(content)
    content = replace_lyx_symbols(content)
    content = expand_physics_macros(content)
    content = fix_latex(content)
    content = _unwrap_prose_lang_commands(content)

    # Render TikZ -> <out_dir>/media/_tikz_generated_*.png
    if not no_tikz and r"\begin{tikzpicture}" in content:
        print("[ TikZ ] Rendering TikZ diagrams for Markdown...")
        content = extract_and_render_tikz(content, tex_dir, fmt=tikz_format, dpi=tikz_dpi, output_dir=media_dir)
    elif no_tikz and r"\begin{tikzpicture}" in content:
        content = re.sub(r"\\begin\{tikzpicture\}[\s\S]*?\\end\{tikzpicture\}", "", content)

    # Localize images into <out_dir>/media/
    content = _localize_images_for_md(content, tex_dir, out_dir, extra_search_dirs=extra_search_dirs)

    # Placeholder store (pure-alphanumeric tokens so Pandoc never mangles them)
    store: Dict[str, str] = {}
    tok_ctr = [0]

    def _next_tok(prefix: str) -> str:
        tok = f"MD{prefix}{tok_ctr[0]}X"
        tok_ctr[0] += 1
        return tok

    # Style preprocessing first (so IPhO marking schemes / Review boxes become clean tokens)
    style_store: Dict[str, str] = {}
    initial_labels: Dict[str, Tuple[str, str]] = {}
    if resolved_style == "ipho":
        from ...custom_styles.ipho.tex2md import preprocess_ipho_tex_for_md
        content, style_store = preprocess_ipho_tex_for_md(content, resolved_lang)
    elif resolved_style == "review":
        from ...custom_styles.review.tex2md import preprocess_review_tex_for_md
        content, style_store, rev_meta = preprocess_review_tex_for_md(content, resolved_lang)
        if isinstance(rev_meta.get("_label_map"), dict):
            initial_labels.update(rev_meta["_label_map"])

    # Strip figure/table placement options & centering so Pandoc emits pure Markdown figures/tables
    content = re.sub(r"\\begin\{(figure|table)(\*?)\}\[[^\]]*\]", r"\\begin{\1\2}", content)
    content = re.sub(r"\\centering\b", "", content)
    content = sanitize_pandoc_unsupported_math(content)

    # References, Display math, Labels, Colors, Abstract, TOC
    content = _compute_labels_and_refs(content, apply_rtl, store, _next_tok, initial_labels=initial_labels)
    content = _extract_display_math_and_remaining_labels(content, store, _next_tok)
    content = _extract_colors_and_abstract_and_toc(content, preamble, apply_rtl, store, _next_tok)

    # Clean math & Pandoc compatibility (pass 2 after display math extraction)
    content = fix_latex(content)
    content = fix_latex(content)

    # Strip \title{...}, \author{...}, \date{...}, \maketitle in general docs (we emit H1 + frontmatter)
    if resolved_style == "general" and extracted_title:
        content = re.sub(r"\\title\s*\{[\s\S]*?\}", "", content, count=1)
        content = re.sub(r"\\author\s*\{[^{}]*\}", "", content)
        content = re.sub(r"\\date\s*\{[^{}]*\}", "", content)
        mk_tok = _next_tok("TITLE")
        store[mk_tok] = f"# {extracted_title}"
        content = re.sub(r"\\maketitle\b", f"\n\n{mk_tok}\n\n", content)

    # Bibliography detection
    search_dirs = [tex_dir] + list(extra_search_dirs or []) + [out_dir, os.path.dirname(tex_dir)]
    bib_path = None
    csl_path = None
    bib_m = re.search(r"\\(?:bibliography|addbibresource)\{([^}]+)\}", content)
    if bib_m:
        raw_bib = bib_m.group(1).split(",")[0].strip()
        yaml_meta["bibliography"] = raw_bib
        bib_path = _find_bib_file(raw_bib, search_dirs)
        # Check for ieee.csl locally first
        for d in search_dirs:
            if d and os.path.isfile(os.path.join(d, "ieee.csl")):
                csl_path = os.path.join(d, "ieee.csl")
                break

    # Run Pandoc tex -> markdown
    tmp_tex = os.path.join(tex_dir, f"_tex2md_tmp_{uuid.uuid4().hex[:8]}.tex")
    with open(tmp_tex, "w", encoding="utf-8") as f:
        f.write(content)

    try:
        to_fmt = (
            "markdown-simple_tables-multiline_tables-grid_tables-raw_html"
            "-header_attributes-auto_identifiers"
            "+pipe_tables+tex_math_dollars+fenced_code_blocks+backtick_code_blocks"
            "+footnotes+strikeout"
        )
        cmd = [
            PANDOC_PATH, tmp_tex, "-f", "latex", "-t", to_fmt,
            "--wrap=none", "--markdown-headings=atx",
        ]
        if bib_path:
            cmd.extend(["--citeproc", f"--bibliography={bib_path}"])
            if csl_path:
                cmd.extend([f"--csl={csl_path}"])

        res = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")
        if res.returncode != 0:
            print("Pandoc error in tex2md:")
            print(res.stderr)
            sys.exit(1)
        md = res.stdout
    finally:
        if os.path.exists(tmp_tex):
            os.unlink(tmp_tex)

    # Clean Pandoc structural noise before restoring placeholders
    md = re.sub(r"\{[^{}]*\b(?:width|height)=[^{}]*\}", "", md)
    md = re.sub(r"^[ \t]*:::.*(?:\r?\n|$)", "", md, flags=re.MULTILINE)
    md = re.sub(r"\\noindent\s*", "", md)
    md = _unescape_pandoc_prose(md)

    # Restore single-token placeholders BEFORE callout blockquote wrapping so multiline $$ blocks inside callouts get '> ' prefixed
    for tok, val in store.items():
        if tok.startswith(("MDDMATH", "MDANCHOR", "MDREF", "MDCLRSTART", "MDCLREND", "MDTITLE")):
            md = md.replace(tok, val)

    # Restore style-specific Markdown blocks (quotes/callouts prefix every inner line with '> ')
    if resolved_style == "ipho":
        from ...custom_styles.ipho.tex2md import postprocess_ipho_md
        md = postprocess_ipho_md(md, style_store)
    elif resolved_style == "review":
        from ...custom_styles.review.tex2md import postprocess_review_md
        md = postprocess_review_md(md, style_store)

    # Restore Abstract callout blocks
    for tok, hdr in list(store.items()):
        if tok.startswith("MDABSSTART"):
            idx = tok[len("MDABSSTART"):-1]
            e_tok = f"MDABSEND{idx}X"
            pat = re.compile(rf"[ \t]*{re.escape(tok)}[ \t]*\r?\n([\s\S]*?)\r?\n[ \t]*{re.escape(e_tok)}[ \t]*")

            def _repl_abs(m, h=hdr):
                inner = m.group(1).strip()
                quoted = "\n".join(f"> {ln}" if ln.strip() else ">" for ln in inner.splitlines())
                return f"{h}\n{quoted}"

            md = pat.sub(_repl_abs, md)

    # Put a blank line after standalone <a id="..."></a> so tables/lists below parse natively
    md = re.sub(r"(<a id=\"[^\"]+\"></a>)\s*\n+", r"\1\n\n", md)

    # Build & inject inline TOC
    for tok, val in store.items():
        if tok.startswith("MDTOC") and val == "__TOC_PLACEHOLDER__":
            toc_md = _build_markdown_toc(md, apply_rtl)
            md = md.replace(tok, toc_md)

    # Tidy excessive blank lines
    md = re.sub(r"\n{3,}", "\n\n", md).strip() + "\n"

    # Build YAML frontmatter
    fm_lines = ["---"]
    for k, v in yaml_meta.items():
        if isinstance(v, dict):
            fm_lines.append(f"{k}:")
            for sk, sv in v.items():
                fm_lines.append(f"  {sk}: {sv}")
        elif isinstance(v, bool):
            fm_lines.append(f"{k}: {'true' if v else 'false'}")
        elif isinstance(v, int):
            fm_lines.append(f"{k}: {v}")
        else:
            s_val = str(v).replace('"', '\\"')
            fm_lines.append(f'{k}: "{s_val}"')
    fm_lines.append("---")

    final_md = "\n".join(fm_lines) + "\n\n" + md
    with open(output_md_path, "w", encoding="utf-8") as f:
        f.write(final_md)

    print(f"[ tex2md ] Done! Output: {output_md_path}")
    return output_md_path
