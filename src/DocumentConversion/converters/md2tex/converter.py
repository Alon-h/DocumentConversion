r"""
Markdown (.md) -> LaTeX (.tex) converter.

Reconstructs clean, XeLaTeX-compilable LaTeX from Markdown:
- Parses YAML frontmatter (lang, dir, style, margins_cm, secnumdepth, bibliography,
  plus IPhO and Olympiad Review metadata)
- Converts $$...$$ (+ <!-- label:... --> + \tag{...}) -> equation/align/\[...\]
- Converts <a id="..."></a> anchors & [text](#lbl) links -> \label & \eqref/\ref
- Converts <span style="color:#HEX">...</span> -> \textcolor[HTML]{HEX}{...}
- Converts <!-- toc --> blocks -> \tableofcontents and [!ABSTRACT] -> abstract
- Converts general GitHub callouts ([!NOTE|TIP|IMPORTANT|WARNING|CAUTION])
- Reconstructs IPhO v1.1 & Olympiad Review v1.1 environments
- Enforces strict hebrew_settings.sty late load order and avoids geometry clashes
"""

import os
import re
import shutil
import subprocess
import sys
import uuid
from typing import Dict, List, Optional, Tuple

from ...config import COLORS, PANDOC_PATH, RTL_LANGUAGES

_STD_XCOLOR_HEX = {
    "FF0000": "red",
    "008000": "green",
    "0000FF": "blue",
    "000000": "black",
    "FFFFFF": "white",
    "808080": "gray",
    "FFFF00": "yellow",
    "FFA500": "orange",
    "800080": "purple",
    "00FFFF": "cyan",
    "FF00FF": "magenta",
    "A52A2A": "brown",
    "404040": "darkgray",
    "D3D3D3": "lightgray",
}
from ...core.lang_detect import detect_md_language, detect_style_from_text
from ...core.tex_utils import read_file_robustly, replace_latex_command
from ...core.tools import check_pandoc
from ...converters.docx2tex.converter import _fix_hebrew, _strip_alt_from_includegraphics_opts


def _parse_yaml_frontmatter(md: str) -> Tuple[Dict[str, object], str]:
    """Parse lightweight YAML frontmatter dict and return (meta, body_md)."""
    m = re.match(r"^\ufeff?\s*---\s*\r?\n([\s\S]*?)\r?\n---(?:\s*\r?\n|$)", md)
    if not m:
        return {}, md

    meta: Dict[str, object] = {}
    raw = m.group(1)
    cur_dict_key: Optional[str] = None
    for ln in raw.splitlines():
        if not ln.strip() or ln.lstrip().startswith("#"):
            continue
        sub_m = re.match(r"^[ \t]{2,}([A-Za-z0-9_]+)\s*:\s*(.*)$", ln)
        if sub_m and cur_dict_key:
            d = meta.setdefault(cur_dict_key, {})
            if isinstance(d, dict):
                v = sub_m.group(2).strip().strip('"').strip("'")
                try:
                    d[sub_m.group(1)] = float(v)
                except ValueError:
                    d[sub_m.group(1)] = v
            continue
        top_m = re.match(r"^([A-Za-z0-9_]+)\s*:\s*(.*)$", ln)
        if top_m:
            k, v_raw = top_m.group(1).strip(), top_m.group(2).strip()
            if v_raw == "":
                cur_dict_key = k
                meta[k] = {}
            else:
                cur_dict_key = None
                if (v_raw.startswith('"') and v_raw.endswith('"')) or (v_raw.startswith("'") and v_raw.endswith("'")):
                    v_raw = v_raw[1:-1].replace('\\"', '"')
                if re.fullmatch(r"-?\d+", v_raw):
                    meta[k] = int(v_raw)
                elif v_raw.lower() in ("true", "false"):
                    meta[k] = v_raw.lower() == "true"
                else:
                    meta[k] = v_raw

    return meta, md[m.end():]


def _resolve_md_images_in_tex(tex: str, md_dir: str, out_dir: str) -> str:
    """Unwrap Pandoc 3.9 \\pandocbounded{...}, normalize image widths, and copy assets if needed."""
    tex = replace_latex_command(tex, "pandocbounded", lambda _o, a: a[0], num_mandatory=1)

    abs_md = os.path.abspath(md_dir)
    abs_out = os.path.abspath(out_dir)

    def _repl_inc(opt, args):
        path = args[0].strip().replace("\\", "/")
        opt_clean = _strip_alt_from_includegraphics_opts(f"[{opt}]" if opt else "")
        opt_inner = opt_clean[1:-1].strip() if opt_clean.startswith("[") and opt_clean.endswith("]") else ""
        if not os.path.isabs(path):
            src_cand = os.path.join(abs_md, path)
            dst_cand = os.path.join(abs_out, path)
            if os.path.isfile(src_cand) and abs_md != abs_out and not os.path.isfile(dst_cand):
                os.makedirs(os.path.dirname(dst_cand), exist_ok=True)
                try:
                    shutil.copy2(src_cand, dst_cand)
                except OSError:
                    pass
        if opt_inner and "width=" in opt_inner:
            return f"\\includegraphics[{opt_inner}]{{{path}}}"
        return f"\\includegraphics[width=0.75\\textwidth]{{{path}}}"

    return replace_latex_command(tex, "includegraphics", _repl_inc, num_mandatory=1, allow_optional=True)


def _preprocess_common_md(body: str, resolved_style: str) -> Tuple[str, Dict[str, str]]:
    """Extract fenced code, TOC, display math, anchors/refs, colors, abstract, general callouts."""
    store: Dict[str, str] = {}
    ctr = [0]

    def _next_tok(prefix: str) -> str:
        t = f"MD2TEX{prefix}{ctr[0]}X"
        ctr[0] += 1
        return t

    # 1. Protect fenced code blocks so math/HTML/callouts inside code samples aren't modified
    code_store: Dict[str, str] = {}

    def _prot_code(m):
        t = _next_tok("CODE")
        code_store[t] = m.group(0)
        return t

    body = re.sub(r"```[\s\S]*?```|~~~[\s\S]*?~~~", _prot_code, body)

    # 2. Extract <!-- toc -->...<!-- /toc --> -> \tableofcontents
    toc_tok = _next_tok("TOC")
    store[toc_tok] = r"\tableofcontents"
    body = re.sub(r"<!--\s*toc\s*-->[\s\S]*?<!--\s*/toc\s*-->", toc_tok, body, flags=re.I)

    # 3. Display math (<!-- label:... -->)?\n$$...$$
    dmath_pat = re.compile(
        r"(?:<!--\s*label:([^>\s]+)\s*-->\s*\r?\n)?\$\$\s*\r?\n?([\s\S]*?)\r?\n?\s*\$\$"
    )

    def _repl_dmath(m):
        lbl = (m.group(1) or "").strip()
        inner = m.group(2).strip()
        has_tag = bool(re.search(r"\\tag\{[^}]+\}\s*$", inner))
        if not lbl:
            lm = re.search(r"\\label\{([^}]+)\}", inner)
            if lm:
                lbl = lm.group(1).strip()
                inner = re.sub(r"\\label\{[^}]+\}", "", inner).strip()
        inner_clean = re.sub(r"\s*\\tag\{[^}]+\}\s*$", "", inner).strip()

        tok = _next_tok("DMATH")
        is_aligned = inner_clean.startswith(r"\begin{aligned}") and inner_clean.endswith(r"\end{aligned}")
        if has_tag or lbl:
            lbl_tex = f"\\label{{{lbl}}}\n" if lbl else ""
            if is_aligned:
                aligned_body = inner_clean[len(r"\begin{aligned}"):-len(r"\end{aligned}")].strip()
                store[tok] = f"\\begin{{align}}\n{lbl_tex}{aligned_body}\n\\end{{align}}"
            else:
                store[tok] = f"\\begin{{equation}}\n{lbl_tex}{inner_clean}\n\\end{{equation}}"
        else:
            if is_aligned:
                aligned_body = inner_clean[len(r"\begin{aligned}"):-len(r"\end{aligned}")].strip()
                store[tok] = f"\\begin{{align*}}\n{aligned_body}\n\\end{{align*}}"
            else:
                store[tok] = f"\\[\n{inner_clean}\n\\]"
        return f"\n\n{tok}\n\n"

    body = dmath_pat.sub(_repl_dmath, body)

    # 4. Anchors <a id="lbl"></a> (only remaining ones after review/ipho? Notice common runs AFTER style!)
    def _repl_anchor(m):
        lbl = m.group(1).strip()
        tok = _next_tok("LBL")
        store[tok] = f"\\label{{{lbl}}}"
        return f" {tok}"

    body = re.sub(r'<a\s+id=["\']([^"\']+)["\']\s*>\s*</a>', _repl_anchor, body, flags=re.I)

    # 5. Internal reference links [text](#target)
    def _repl_ref_link(m):
        txt, tgt = m.group(1).strip(), m.group(2).strip()
        tok = _next_tok("REF")
        if tgt.startswith(("eq:", "eqn:")) or re.fullmatch(r"\(\d+(?:\.\d+)?\)", txt):
            store[tok] = f"\\eqref{{{tgt}}}"
        elif " " in txt:
            pfx = txt.rsplit(" ", 1)[0].strip()
            store[tok] = f"{pfx}~\\ref{{{tgt}}}"
        else:
            store[tok] = f"\\ref{{{tgt}}}"
        return tok

    body = re.sub(r"\[([^\]]+)\]\(#([^)\s]+)\)", _repl_ref_link, body)

    # 6. <span style="color:#HEX">...</span> -> named \textcolor{name}{...} (LyX/tex2lyx safe!)
    custom_colors: Dict[str, str] = {}

    def _repl_span_color(m):
        cval = m.group(1).strip().lstrip("#")
        s_tok = _next_tok("CLRS")
        e_tok = _next_tok("CLRE")
        hex_up = cval.upper()
        if re.fullmatch(r"[0-9A-F]{6}", hex_up):
            if hex_up in _STD_XCOLOR_HEX:
                cname = _STD_XCOLOR_HEX[hex_up]
            else:
                cname = f"mdclr{hex_up}"
                custom_colors[cname] = hex_up
            store[s_tok] = f"\\textcolor{{{cname}}}{{"
        else:
            store[s_tok] = f"\\textcolor{{{cval}}}{{"
        store[e_tok] = "}"
        return f"{s_tok}{m.group(2)}{e_tok}"

    body = re.sub(
        r'<span\s+style=["\'][^"\']*color\s*:\s*([^;"\']+)[^"\']*["\']\s*>([\s\S]*?)</span>',
        _repl_span_color,
        body,
        flags=re.I,
    )

    # 7. Abstract block (> [!ABSTRACT] ...) and general callouts (> [!NOTE|TIP|IMPORTANT|WARNING|CAUTION])
    lines = body.splitlines()
    out_lines: List[str] = []
    i = 0
    while i < len(lines):
        ln = lines[i]
        m_cal = re.match(r"^>\s*\[!(ABSTRACT|NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*(.*)$", ln.strip(), re.I)
        if m_cal:
            ctype = m_cal.group(1).upper()
            ctitle = m_cal.group(2).strip()
            inner_lns: List[str] = []
            i += 1
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                inner_lns.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            inner_md = "\n".join(inner_lns).strip()
            if ctype == "ABSTRACT":
                st = _next_tok("ABSS")
                et = _next_tok("ABSE")
                store[st] = r"\begin{abstract}"
                store[et] = r"\end{abstract}"
                out_lines.append(f"{st}\n\n{inner_md}\n\n{et}")
            else:
                # General callout (Note/Warning/etc.) -> quote block with bold header
                st = _next_tok("QUOS")
                et = _next_tok("QUOE")
                hdr_txt = ctitle or ctype.title()
                store[st] = f"\\begin{{quote}}\n\\textbf{{{hdr_txt}:}} "
                store[et] = r"\end{quote}"
                out_lines.append(f"{st}{inner_md}{et}")
            continue
        out_lines.append(ln)
        i += 1
    body = "\n".join(out_lines)

    # Restore fenced code blocks before Pandoc so Pandoc converts them into verbatim/Shaded
    for tok, code_blk in code_store.items():
        body = body.replace(tok, code_blk)

    if custom_colors:
        store["__CUSTOM_COLORS__"] = "\n".join(
            f"\\definecolor{{{cn}}}{{HTML}}{{{hx}}}" for cn, hx in custom_colors.items()
        )

    return body, store


def _build_preamble(resolved_lang: str, resolved_style: str, meta: Dict[str, object],
                    tex_body: str = "",
                    preamble_path: Optional[str] = None) -> str:
    if preamble_path and os.path.isfile(preamble_path):
        custom, _ = read_file_robustly(preamble_path)
        return custom.rstrip() + "\n"

    is_rtl = resolved_lang in RTL_LANGUAGES
    lines: List[str] = [
        r"\documentclass[12pt,a4paper]{article}",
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

    # Geometry: NEVER load geometry when olympiad_review is used (olympiad_review loads geometry itself!)
    if resolved_style != "review":
        mc = meta.get("margins_cm")
        if isinstance(mc, dict) and all(k in mc for k in ("top", "bottom", "left", "right")):
            lines.append(
                f"\\usepackage[top={mc['top']}cm, bottom={mc['bottom']}cm, "
                f"left={mc['left']}cm, right={mc['right']}cm]{{geometry}}"
            )
        else:
            lines.append(r"\usepackage[margin=2.5cm]{geometry}")

    if resolved_style == "ipho":
        lines.append(r"\usepackage{physics_macros}")
        lines.append(r"\usepackage{ipho_olympiad_style}")
        for key in ("qprefix", "qnumber", "examtype", "olympiadname", "languagever"):
            if key in meta and str(meta[key]).strip():
                lines.append(f"\\{key}{{{meta[key]}}}")
        if "rubriccolor" in meta and str(meta["rubriccolor"]).strip():
            lines.append(f"\\setrubriccolor{{{meta['rubriccolor']}}}")
    elif resolved_style == "review":
        if is_rtl:
            lines.append(r"\usepackage[hebrew]{olympiad_review}")
        else:
            lines.append(r"\usepackage{olympiad_review}")
        for key in ("reviewtitle", "reviewsubtitle", "revieworg"):
            if key in meta and str(meta[key]).strip():
                lines.append(f"\\{key}{{{meta[key]}}}")

    if "secnumdepth" in meta:
        lines.append(f"\\setcounter{{secnumdepth}}{{{meta['secnumdepth']}}}")

    if r"\cancel" in tex_body or r"\cancelto" in tex_body:
        lines.append(r"\usepackage{cancel}")
        lines.append(r"\providecommand{\cancelto}[2]{\cancel{#2}}")
    if r"\nicefrac" in tex_body:
        lines.append(r"\usepackage{units}")
    if r"\oiint" in tex_body:
        lines.append(r"\providecommand{\oiint}{\oint\mkern-13mu\oint}")
    for cn, hx in sorted(set(re.findall(r"\\textcolor\{(mdclr([0-9A-F]{6}))\}", tex_body))):
        lines.append(f"\\definecolor{{{cn}}}{{HTML}}{{{hx}}}")
    if "CSLLeftMargin" in tex_body or "CSLRightInline" in tex_body:
        lines.append(r"\providecommand{\CSLLeftMargin}[1]{#1 }")
        lines.append(r"\providecommand{\CSLRightInline}[1]{#1\par}")

    # olympiad_review in English mode already loads hyperref internally
    if not (resolved_style == "review" and not is_rtl):
        lines.append(r"\usepackage[hidelinks]{hyperref}")

    # Strict v1.2 rule: hebrew_settings MUST load AFTER geometry, xcolor, styles, and hyperref!
    if is_rtl:
        lines.append(r"\usepackage{hebrew_settings}")

    if resolved_style == "general" and meta.get("title"):
        lines.append(f"\\title{{{meta['title']}}}")
        lines.append(r"\author{}")
        lines.append(r"\date{}")

    return "\n".join(lines) + "\n"


def convert(input_md_path: str, output_tex_path: Optional[str] = None, *,
            lang: str = "auto",
            style: str = "auto",
            preamble_path: Optional[str] = None) -> str:
    """Convert a Markdown (.md) file to clean, XeLaTeX-compilable LaTeX (.tex)."""
    check_pandoc()

    if output_tex_path is None:
        output_tex_path = os.path.splitext(input_md_path)[0] + ".tex"

    md_dir = os.path.dirname(os.path.abspath(input_md_path))
    out_dir = os.path.dirname(os.path.abspath(output_tex_path)) or md_dir
    os.makedirs(out_dir, exist_ok=True)

    raw_md, detected_enc = read_file_robustly(input_md_path)
    meta, body = _parse_yaml_frontmatter(raw_md)

    resolved_lang = detect_md_language(raw_md) if (not lang or lang.lower() == "auto") else lang.lower()
    resolved_style = detect_style_from_text(raw_md, style)
    apply_rtl = resolved_lang in RTL_LANGUAGES
    print(f"[ md2tex ] Converting {input_md_path} ({detected_enc.upper()})")
    print(f"  Language: {resolved_lang} ({'RTL' if apply_rtl else 'LTR'}), Style: {resolved_style}")

    # Style preprocessing BEFORE common extraction (so Review/IPhO callouts aren't swallowed as general callouts)
    style_store: Dict[str, str] = {}
    meta_str = {k: str(v) for k, v in meta.items() if not isinstance(v, dict)}
    if resolved_style == "ipho":
        from ...custom_styles.ipho.md2tex import preprocess_ipho_md
        body, style_store = preprocess_ipho_md(body, resolved_lang)
    elif resolved_style == "review":
        from ...custom_styles.review.md2tex import preprocess_review_md
        body, style_store = preprocess_review_md(body, meta_str)

    # Common Markdown preprocessing (math, anchors, refs, colors, TOC, abstract, general callouts)
    body, common_store = _preprocess_common_md(body, resolved_style)

    # Strip first # Title H1 in general mode if it matches frontmatter title so \maketitle isn't duplicated
    emit_maketitle = False
    if resolved_style == "general" and meta.get("title"):
        t_clean = str(meta["title"]).strip()
        m_h1 = re.match(r"^\s*#\s+(.+)\s*\r?\n?", body)
        if m_h1 and m_h1.group(1).strip() == t_clean:
            body = body[m_h1.end():]
            emit_maketitle = True

    # Write temp .md and convert body fragment with Pandoc
    tmp_md = os.path.join(md_dir, f"_md2tex_tmp_{uuid.uuid4().hex[:8]}.md")
    with open(tmp_md, "w", encoding="utf-8") as f:
        f.write(body)

    try:
        from_fmt = "markdown+tex_math_dollars+pipe_tables+footnotes+strikeout-yaml_metadata_block-auto_identifiers"
        cmd = [PANDOC_PATH, tmp_md, "-f", from_fmt, "-t", "latex", "--wrap=none", "--syntax-highlighting=none"]
        res = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")
        if res.returncode != 0:
            print("Pandoc error in md2tex:")
            print(res.stderr)
            sys.exit(1)
        tex_body = res.stdout
    finally:
        if os.path.exists(tmp_md):
            os.unlink(tmp_md)

    # Strip Pandoc's \hypertarget{...}{...}
    tex_body = re.sub(r"\\hypertarget\{[^}]*\}\{%\s*", "", tex_body)
    tex_body = re.sub(r"\\tightlist\b", "", tex_body)

    # Restore common placeholders
    for tok, val in common_store.items():
        if tok.startswith("__"):
            continue
        tex_body = tex_body.replace(tok, val)

    # Restore style-specific placeholders
    if resolved_style == "ipho":
        from ...custom_styles.ipho.md2tex import postprocess_ipho_tex_from_md
        tex_body = postprocess_ipho_tex_from_md(tex_body, style_store, is_hebrew=apply_rtl)
    elif resolved_style == "review":
        from ...custom_styles.review.md2tex import postprocess_review_tex_from_md
        tex_body = postprocess_review_tex_from_md(tex_body, style_store)

    # Resolve images & normalize widths
    tex_body = _resolve_md_images_in_tex(tex_body, md_dir, out_dir)

    # Normalize Unicode symbols & unwrap \passthrough
    tex_body = replace_latex_command(tex_body, "passthrough", lambda _o, a: a[0], num_mandatory=1)

    preamble = _build_preamble(
        resolved_lang, resolved_style,
        meta={**meta, **meta_str},
        tex_body=tex_body,
        preamble_path=preamble_path,
    )

    body_prefix = "\\maketitle\n\n" if emit_maketitle else ""
    bib_suffix = ""
    if meta.get("bibliography") and re.search(r"\\cite(?:\[[^\]]*\])?\{", tex_body):
        bib_name = str(meta["bibliography"]).strip()
        bib_base = os.path.splitext(bib_name)[0]
        bib_suffix = f"\n\n\\bibliographystyle{{IEEEtran}}\n\\bibliography{{{bib_base}}}\n"

    full_tex = preamble + "\\begin{document}\n\n" + body_prefix + tex_body.strip() + bib_suffix + "\n\n\\end{document}\n"

    if apply_rtl:
        # Protect code blocks and IPhO option brackets with letter-free sentinels so _fix_hebrew ignores them
        heb_prot: List[str] = []

        def _prot_h(m):
            idx_p = len(heb_prot)
            heb_prot.append(m.group(0))
            return f"<<<99{idx_p:04d}>>>"

        full_tex = re.sub(r"\\begin\{(?:Shaded|Highlighting|verbatim)\}[\s\S]*?\\end\{(?:Shaded|Highlighting|verbatim)\}", _prot_h, full_tex)
        full_tex = re.sub(r"\\iphoqbox(?:\[[^\]]*\])?\{[^{}]*\}", _prot_h, full_tex)
        full_tex = _fix_hebrew(full_tex, "hebrew")
        for idx in range(len(heb_prot) - 1, -1, -1):
            full_tex = full_tex.replace(f"<<<99{idx:04d}>>>", heb_prot[idx])

    with open(output_tex_path, "w", encoding="utf-8") as f:
        f.write(full_tex)

    print(f"[ md2tex ] Done! Output: {output_tex_path}")
    return output_tex_path
