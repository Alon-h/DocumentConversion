"""
LaTeX (.tex) -> LyX (.lyx) converter.

Pipeline:
    1. Auto-detect language & style if 'auto'
    2. Pre-sanitize TeX on a temporary copy so `tex2lyx.exe` produces clean native
       LyX layouts (unwraps \\texorpdfstring so headings are never dropped,
       converts \\ul -> \\uline, simplifies Pandoc longtable boilerplate, strips
       \\tightlist/\\passthrough noise)
    3. Invoke LyX's `tex2lyx.exe`
    4. Fix the .lyx header (language, Hebrew CLM non-TeX fonts, geometry margins,
       custom LyX modules)
    5. Fix the .lyx body (convert section/label/ref/\\textenglish/\\en ERTs to
       native LyX layouts/insets/\\lang switches, strip empty/noise ERTs)
    6. Apply custom style postprocessing (IPhO / Olympiad Review)
"""

import os
import re
import subprocess
import sys
import uuid

from ...config import TEX2LYX_PATH, RTL_LANGUAGES
from ...core.lang_detect import detect_tex_language, detect_style_from_text
from ...core.tex_utils import read_file_robustly, replace_latex_command, extract_balanced_group
from ...core.templates import extract_margins


_SECTION_LAYOUT_MAP = {
    "part": "Part",
    "part*": "Part*",
    "chapter": "Chapter",
    "chapter*": "Chapter*",
    "section": "Section",
    "section*": "Section*",
    "subsection": "Subsection",
    "subsection*": "Subsection*",
    "subsubsection": "Subsubsection",
    "subsubsection*": "Subsubsection*",
    "paragraph": "Paragraph",
    "paragraph*": "Paragraph*",
    "subparagraph": "Subparagraph",
    "subparagraph*": "Subparagraph*",
}

_SEC_NAMES_RE = r"part\*?|chapter\*?|section\*?|subsection\*?|subsubsection\*?|paragraph\*?|subparagraph\*?"
_REF_CMDS_RE = r"ref|eqref|pageref|vref|prettyref|autoref"

_ERT_BLOCK_START = r"\\begin_inset ERT\s+status\s+(?:open|collapsed)\s*\\begin_layout Plain Layout\s*"
_ERT_BLOCK_END = r"\s*\\end_layout\s*\\end_inset"


# ---------------------------------------------------------------------------
# Step 1: Pre-tex2lyx TeX sanitization (fixes B9: dropped headings & ERT explosion!)
# ---------------------------------------------------------------------------

def _simplify_pandoc_longtable(tex: str) -> str:
    """Convert Pandoc's verbose `longtable` blocks (including multi-line `{@{} ... @{}}`
    column specs and `{\\def\\LTcaptype{none} ... }` wrappers) into clean standard
    `tabular` environments so `tex2lyx` produces native LyX Tabular insets cleanly.
    """
    out = []
    i = 0
    n = len(tex)
    start_re = re.compile(r"(?:\{\\def\\LTcaptype\{none\}[^\n]*\n\s*)?\\begin\{longtable\}(?:\[[^\]]*\])?")
    end_tag = r"\end{longtable}"

    while i < n:
        m = start_re.search(tex, i)
        if not m:
            out.append(tex[i:])
            break

        has_outer_brace = m.group(0).lstrip().startswith("{")
        j = m.end()
        while j < n and tex[j] in " \t\r\n":
            j += 1
        spec_grp = extract_balanced_group(tex, j, "{", "}") if j < n and tex[j] == "{" else None
        if not spec_grp:
            out.append(tex[i:m.end()])
            i = m.end()
            continue

        spec_raw, after_spec = spec_grp
        end_idx = tex.find(end_tag, after_spec)
        if end_idx == -1:
            out.append(tex[i:m.end()])
            i = m.end()
            continue

        body = tex[after_spec:end_idx]
        next_pos = end_idx + len(end_tag)
        if has_outer_brace:
            # Consume matching closing '}' after \end{longtable}
            k = next_pos
            while k < n and tex[k] in " \t\r\n":
                k += 1
            if k < n and tex[k] == "}":
                next_pos = k + 1

        # Count columns from balanced column spec
        cols = re.findall(r"(?:>\{[^{}]*\})?(?:[lcr]|p\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\}|m\{[^{}]*(?:\{[^{}]*\}[^{}]*)*\})", spec_raw)
        col_spec = "".join("c" if "centering" in c else ("r" if "raggedleft" in c else "l") for c in cols)
        if not col_spec:
            col_spec = "ll"

        # Deduplicate Pandoc's \endfirsthead ... \endhead ... \endlastfoot boilerplate
        if r"\endlastfoot" in body:
            head_part = ""
            if r"\endfirsthead" in body:
                head_part = body.split(r"\endfirsthead", 1)[0]
            tail_part = body.split(r"\endlastfoot", 1)[1]
            body = (head_part + "\n" + tail_part) if head_part.strip() else tail_part
        elif r"\endhead" in body:
            parts = body.split(r"\endhead", 1)
            head_part = parts[0].split(r"\endfirsthead", 1)[0] if r"\endfirsthead" in parts[0] else parts[0]
            tail_part = re.sub(r"\\(?:endfoot|endlastfoot)\b", "", parts[1])
            body = head_part + "\n" + tail_part

        body = re.sub(r"\\noalign\{\}", "", body)
        body = re.sub(r"\\(?:toprule|midrule|bottomrule)\b", r"\\hline", body)
        body = re.sub(r"\\tabularnewline", r"\\\\", body)
        body = re.sub(r"\\begin\{minipage\}\[[^\]]*\]\{\\linewidth\}(?:\\(?:raggedright|raggedleft|centering))?", "", body)
        body = re.sub(r"\\end\{minipage\}", "", body)
        body = re.sub(r"\\strut\b", "", body)
        # Collapse consecutive \hline
        body = re.sub(r"(?:\\hline\s*){2,}", r"\\hline\n", body)

        out.append(tex[i:m.start()])
        out.append(f"\\begin{{tabular}}{{{col_spec}}}\n{body.strip()}\n\\end{{tabular}}")
        i = next_pos

    return "".join(out)


def _normalize_figures_for_tex2lyx(tex: str) -> str:
    """Normalize figure environments so tex2lyx centers graphics and keeps TikZ in its own LTR paragraph."""
    fig_re = re.compile(r"(\\begin\{figure\}(?:\[[^\]]*\])?)([\s\S]*?)(\\end\{figure\})")

    def _clean_fig(m):
        head, body, tail = m.group(1), m.group(2), m.group(3)
        # Unwrap {\selectlanguage{english} \begin{tikzpicture}...\end{tikzpicture}}
        # so tex2lyx uses paragraph-level \lang english instead of inline \textenglish{...}
        body = re.sub(
            r"\{\s*\\selectlanguage\{english\}\s*(\\begin\{tikzpicture\}[\s\S]*?\\end\{tikzpicture\})\s*\}",
            r"\n\\begin{english}\n\1\n\\end{english}\n",
            body,
        )
        # Move \centering inside \begin{english} so the TikZ paragraph itself is centered
        body = re.sub(
            r"\\centering\s*\n\s*\\begin\{english\}",
            r"\\begin{english}\n\\centering",
            body,
        )
        # Ensure blank line before \caption so graphic/TikZ and caption live in separate LyX paragraphs
        body = re.sub(r"(\\end\{(?:tikzpicture|english)\})\s*\n(?=[ \t]*\\caption)", r"\1\n\n", body)
        body = re.sub(r"(\\includegraphics(?:\[[^\]]*\])?\{[^}]+\})\s*\n(?=[ \t]*\\caption)", r"\1\n\n", body)
        return f"{head}{body}{tail}"

    return fig_re.sub(_clean_fig, tex)


def _preprocess_tex_for_tex2lyx(tex: str) -> str:
    """Clean Pandoc/style LaTeX constructs that confuse `tex2lyx.exe`."""
    # 1. Unwrap \texorpdfstring{A}{B} -> A (CRITICAL: fixes dropped sections in Keplers_equations!)
    tex = replace_latex_command(tex, "texorpdfstring", lambda _o, a: a[0], num_mandatory=2)

    # 2. Convert \ul{...} -> \uline{...} so tex2lyx maps it to native LyX underline
    tex = replace_latex_command(tex, "ul", lambda _o, a: f"\\uline{{{a[0]}}}", num_mandatory=1)

    # 3. Expand \en{...} -> \textenglish{...} and \he{...} -> \texthebrew{...}
    tex = replace_latex_command(tex, "en", lambda _o, a: f"\\textenglish{{{a[0]}}}", num_mandatory=1)
    tex = replace_latex_command(tex, "he", lambda _o, a: f"\\texthebrew{{{a[0]}}}", num_mandatory=1)

    # 4. Strip \passthrough{...} -> ... and \tightlist (preserving \providecommand{\tightlist} until preamble removal)
    tex = replace_latex_command(tex, "passthrough", lambda _o, a: a[0], num_mandatory=1)
    tex = re.sub(r"^[ \t]*\\(?:provide|new|renew)command\{\\tightlist\}\{[^\n]*\}[ \t]*\r?\n?", "", tex, flags=re.MULTILINE)
    tex = re.sub(r"\\tightlist\b", "", tex)

    # 4b. Normalize \setmainfont{Font}[opts] -> \setmainfont[opts]{Font} so tex2lyx doesn't orphan [opts]
    tex = re.sub(
        r"(\\(?:setmainfont|setsansfont|setmonofont|renewfontfamily\\\w+|newfontfamily\\\w+))(\{[^{}]+\})(\[[^\]]+\])",
        r"\1\3\2",
        tex,
    )

    # 5. Strip Pandoc's \def\labelenumi{...} and \protect inside headings
    tex = re.sub(r"^[ \t]*\\def\\labelenum[iv]+\{[^\n]*\}[ \t]*\r?\n?", "", tex, flags=re.MULTILINE)
    tex = re.sub(r"\\protect(?=\s*\\)", "", tex)

    # 6. Simplify Pandoc longtable boilerplate -> clean tabular, and normalize figure environments
    tex = _simplify_pandoc_longtable(tex)
    tex = _normalize_figures_for_tex2lyx(tex)

    # 7. Strip \phantomsection (tex2lyx emits ERT)
    tex = re.sub(r"\\phantomsection\b", "", tex)

    # 8. Strip optional [...] title argument from \begin{iphomarkingscheme}[...]
    #    (ipho_styling.module's Flex:IPhO_Marking_Scheme takes no optional argument)
    def _strip_marking_opt(m):
        j = m.end()
        while j < len(tex) and tex[j] in " \t\r\n":
            j += 1
        if j < len(tex) and tex[j] == "[":
            grp = extract_balanced_group(tex, j, "[", "]")
            if grp:
                return m.group(0)
        return m.group(0)

    out_ms = []
    pos_ms = 0
    ms_re = re.compile(r"\\begin\{iphomarkingscheme\}")
    while pos_ms < len(tex):
        mm = ms_re.search(tex, pos_ms)
        if not mm:
            out_ms.append(tex[pos_ms:])
            break
        out_ms.append(tex[pos_ms:mm.end()])
        j = mm.end()
        while j < len(tex) and tex[j] in " \t\r\n":
            j += 1
        if j < len(tex) and tex[j] == "[":
            grp = extract_balanced_group(tex, j, "[", "]")
            if grp:
                pos_ms = grp[1]
                continue
        pos_ms = mm.end()
    tex = "".join(out_ms)

    return tex


# ---------------------------------------------------------------------------
# Step 2: Run tex2lyx.exe
# ---------------------------------------------------------------------------

def _run_tex2lyx(tex_path, lyx_path):
    """Run LyX's tex2lyx tool for the base conversion."""
    if not os.path.exists(TEX2LYX_PATH):
        print(f"Error: tex2lyx not found at {TEX2LYX_PATH}")
        print("Set TEX2LYX_PATH environment variable to the correct location.")
        sys.exit(1)

    result = subprocess.run(
        [TEX2LYX_PATH, "-f", tex_path, lyx_path],
        capture_output=True, encoding="utf-8", errors="replace"
    )

    if result.returncode != 0:
        print("tex2lyx error:")
        print(result.stderr)
        if not os.path.exists(lyx_path):
            sys.exit(1)

    if result.stderr:
        warnings = [l for l in result.stderr.splitlines() if l.strip()]
        if warnings:
            print("  tex2lyx warnings:")
            print("  " + "\n  ".join(warnings[:10]))


# ---------------------------------------------------------------------------
# Step 3: Header & Body Post-Processing
# ---------------------------------------------------------------------------

def _set_or_add_header_prop(header_body: str, key: str, value: str) -> str:
    pat = re.compile(rf"^\\{re.escape(key)}\s+.*$", flags=re.MULTILINE)
    line = f"\\{key} {value}"
    if pat.search(header_body):
        return pat.sub(lambda _: line, header_body, count=1)
    return header_body.rstrip() + "\n" + line + "\n"


def _extract_main_font_from_tex(tex_content: str) -> str:
    """Extract primary font family from \\setmainfont{...} in LaTeX preamble."""
    preamble = tex_content.split(r"\begin{document}", 1)[0] if r"\begin{document}" in tex_content else tex_content
    # Ignore hebrew_settings default unless explicitly overridden after it
    matches = re.findall(r"\\setmainfont(?:\[[^\]]*\])?\{([^}]+)\}", preamble)
    return matches[-1].strip() if matches else ""


def _fix_lyx_header(lyx_content, lang, style="general", margins=None, main_font=None):
    """Fix the .lyx file header for proper language, fonts, geometry margins, and module support."""
    header_match = re.search(r"(\\begin_header\b)(.*?)(\\end_header\b)", lyx_content, flags=re.DOTALL)
    if not header_match:
        return lyx_content

    header_body = header_match.group(2)
    is_hebrew = lang.lower() in ("hebrew", "heb") or lang.lower() in RTL_LANGUAGES

    if is_hebrew:
        header_body = _set_or_add_header_prop(header_body, "language", "hebrew")
        header_body = _set_or_add_header_prop(header_body, "language_package", "default")
        header_body = _set_or_add_header_prop(header_body, "use_non_tex_fonts", "true")
        roman_font = main_font or "David CLM"
        header_body = _set_or_add_header_prop(header_body, "font_roman", f'"default" "{roman_font}"')
        header_body = _set_or_add_header_prop(header_body, "font_sans", '"default" "Simple CLM"')
        header_body = _set_or_add_header_prop(header_body, "font_typewriter", '"default" "Miriam Mono CLM"')
        header_body = _set_or_add_header_prop(header_body, "font_default_family", "default")
    else:
        header_body = _set_or_add_header_prop(header_body, "language", "english")
        if main_font:
            header_body = _set_or_add_header_prop(header_body, "use_non_tex_fonts", "true")
            header_body = _set_or_add_header_prop(header_body, "font_roman", f'"default" "{main_font}"')

    # Map extracted LaTeX geometry margins (in twips) into LyX header geometry properties
    if margins and any(margins.values()):
        header_body = _set_or_add_header_prop(header_body, "use_geometry", "true")
        for side, lyx_key in (
            ("top", "topmargin"),
            ("bottom", "bottommargin"),
            ("left", "leftmargin"),
            ("right", "rightmargin"),
        ):
            tw = margins.get(side)
            if tw:
                cm_val = f"{tw / 567.0:.2f}cm"
                header_body = _set_or_add_header_prop(header_body, lyx_key, cm_val)

    if style == "ipho":
        # LyX 2.4 requires \begin_modules ... \end_modules (NOT \use_module!)
        header_body = re.sub(r"^\\use_module\s+ipho_styling\s*\r?\n?", "", header_body, flags=re.MULTILINE)
        if r"\begin_modules" in header_body:
            mod_m = re.search(r"\\begin_modules([\s\S]*?)\\end_modules", header_body)
            if mod_m and "ipho_styling" not in mod_m.group(1):
                header_body = header_body.replace(
                    r"\end_modules", "ipho_styling\n\\end_modules", 1
                )
        else:
            header_body = header_body.rstrip() + "\n\\begin_modules\nipho_styling\n\\end_modules\n"

    # Clean up orphaned fontspec options or broken \providecommand{}{} left by tex2lyx in \begin_preamble
    def _clean_preamble_block(m):
        p_txt = m.group(1)
        p_txt = re.sub(r"^[ \t]*\[[^\]]*(?:Script=Hebrew|Ligatures=TeX|AutoFakeBold)[^\]]*\][ \t]*\r?\n?", "", p_txt, flags=re.MULTILINE)
        p_txt = re.sub(r"^[ \t]*\\(?:provide|new|renew)command\{\}\{[^\n]*\}[ \t]*\r?\n?", "", p_txt, flags=re.MULTILINE)
        return f"\\begin_preamble{p_txt}\\end_preamble"

    header_body = re.sub(r"\\begin_preamble([\s\S]*?)\\end_preamble", _clean_preamble_block, header_body)

    return lyx_content[:header_match.start(2)] + header_body + lyx_content[header_match.end(2):]


def _fix_lyx_body(lyx_content, lang="hebrew"):
    """Fix the .lyx file body content: convert ERTs to native LyX layouts/insets/lang switches."""
    is_hebrew = lang.lower() in ("hebrew", "heb") or lang.lower() in RTL_LANGUAGES

    # 1. Cross-reference insets (\label, \ref, \eqref, \pageref, etc.)
    def _repl_label(m):
        name = m.group(1).strip()
        return f'\\begin_inset CommandInset label\nLatexCommand label\nname "{name}"\n\n\\end_inset'

    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)label\{([^}]+)\}" + _ERT_BLOCK_END,
        _repl_label, lyx_content
    )
    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)label" + _ERT_BLOCK_END +
        r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
        r"\s*(\S+?)\s*" +
        _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
        _repl_label, lyx_content
    )

    def _repl_ref(m):
        cmd = m.group(1).strip()
        ref_name = m.group(2).strip()
        return (
            f"\\begin_inset CommandInset ref\n"
            f"LatexCommand {cmd}\n"
            f'reference "{ref_name}"\n'
            f'plural "false"\n'
            f'caps "false"\n'
            f'noprefix "false"\n'
            f'nolink "false"\n\n'
            f"\\end_inset"
        )

    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _REF_CMDS_RE + r")\{([^}]+)\}" + _ERT_BLOCK_END,
        _repl_ref, lyx_content
    )
    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _REF_CMDS_RE + r")" + _ERT_BLOCK_END +
        r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
        r"\s*(\S+?)\s*" +
        _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
        _repl_ref, lyx_content
    )

    # 2. Convert \textenglish{...} / \en{...} ERT splits inside Hebrew docs to native \lang english
    if is_hebrew:
        def _repl_en_lang(m):
            txt = m.group(1).strip()
            return f"\n\\lang english\n{txt}\n\\lang hebrew\n"

        # Multi-ERT split: ERT(\textenglish) ERT({) text ERT(})
        lyx_content = re.sub(
            _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(?:textenglish|en)" + _ERT_BLOCK_END +
            r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
            r"\s*([^\n\\]+?)\s*" +
            _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
            _repl_en_lang, lyx_content
        )
        # Single ERT: ERT(\textenglish{text})
        lyx_content = re.sub(
            _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(?:textenglish|en)\{([^{}]+)\}" + _ERT_BLOCK_END,
            _repl_en_lang, lyx_content
        )

    # 3. Convert \ul{...} ERT splits to native LyX underline (\bar under ... \bar default)
    def _repl_ul(m):
        txt = m.group(1).strip()
        return f"\n\\bar under\n{txt}\n\\bar default\n"

    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)ul" + _ERT_BLOCK_END +
        r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
        r"\s*(.*?)\s*" +
        _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
        _repl_ul, lyx_content, flags=re.DOTALL
    )

    # 4. Section conversion
    def _repl_sec_layout(m):
        cmd = m.group(1).strip()
        title = m.group(2).strip()
        layout_name = _SECTION_LAYOUT_MAP.get(cmd, "Section")
        return f"\\begin_layout {layout_name}\n{title}\n\\end_layout"

    lyx_content = re.sub(
        r"\\begin_layout Standard\s*" +
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _SEC_NAMES_RE + r")" + _ERT_BLOCK_END +
        r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
        r"\s*(.*?)\s*" +
        _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END +
        r"\s*\\end_layout",
        _repl_sec_layout, lyx_content, flags=re.DOTALL
    )
    lyx_content = re.sub(
        r"\\begin_layout Standard\s*" +
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _SEC_NAMES_RE + r")\{([^}]+)\}" + _ERT_BLOCK_END +
        r"\s*\\end_layout",
        _repl_sec_layout, lyx_content, flags=re.DOTALL
    )

    def _repl_sec_inline(m):
        cmd = m.group(1).strip()
        title = m.group(2).strip()
        layout_name = _SECTION_LAYOUT_MAP.get(cmd, "Section")
        return f"\n\\end_layout\n\n\\begin_layout {layout_name}\n{title}\n\\end_layout\n\n\\begin_layout Standard\n"

    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _SEC_NAMES_RE + r")" + _ERT_BLOCK_END +
        r"\s*" + _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
        r"\s*(.*?)\s*" +
        _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
        _repl_sec_inline, lyx_content, flags=re.DOTALL
    )
    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)(" + _SEC_NAMES_RE + r")\{([^}]+)\}" + _ERT_BLOCK_END,
        _repl_sec_inline, lyx_content, flags=re.DOTALL
    )

    # 4b. Convert \centering ERTs (at any nesting depth, e.g. inside Float figure) to native \align center
    centering_ert_re = re.compile(
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)centering\s*" + _ERT_BLOCK_END
    )
    lyx_content = centering_ert_re.sub("%%LYX_CENTER_MARKER%%", lyx_content)
    if "%%LYX_CENTER_MARKER%%" in lyx_content:
        lines_c = lyx_content.splitlines()
        out_c = []
        stack = []
        pending_center = False
        for ln in lines_c:
            m_lay = re.match(r"^\\begin_layout\s+(.+?)\s*$", ln)
            if m_lay:
                lname = m_lay.group(1)
                out_c.append(ln)
                entry = {
                    "name": lname,
                    "start_idx": len(out_c) - 1,
                    "has_marker": False,
                    "has_other": False,
                    "has_align": False,
                }
                if pending_center and lname in ("Standard", "Plain Layout"):
                    out_c.append("\\align center")
                    entry["has_align"] = True
                    pending_center = False
                stack.append(entry)
                continue

            if "%%LYX_CENTER_MARKER%%" in ln:
                ln = ln.replace("%%LYX_CENTER_MARKER%%", "")
                if stack:
                    stack[-1]["has_marker"] = True
                if not ln.strip():
                    continue

            if ln.strip() == "\\end_layout" and stack:
                top = stack.pop()
                if top["has_marker"]:
                    if top["has_other"]:
                        if not top["has_align"]:
                            out_c.insert(top["start_idx"] + 1, "\\align center")
                    else:
                        del out_c[top["start_idx"]:]
                        pending_center = True
                        continue
                out_c.append(ln)
                continue

            if stack and ln.strip():
                if ln.strip().startswith("\\align "):
                    stack[-1]["has_align"] = True
                else:
                    stack[-1]["has_other"] = True
            out_c.append(ln)
        lyx_content = "\n".join(out_c)

    # 4c. Belt-and-suspenders: inside Float figure, unwrap stray ERT({)/ERT(}) wrapping \lang english TikZ
    #     and split any Caption inset glued onto a TikZ paragraph
    def _clean_float_figure(m):
        flt = m.group(0)
        flt = re.sub(
            _ERT_BLOCK_START + r"\{" + _ERT_BLOCK_END +
            r"(\s*\\lang\s+english\b[\s\S]*?end\{tikzpicture\}[\s\S]*?\\end_inset)\s*" +
            _ERT_BLOCK_START + r"\}" + _ERT_BLOCK_END,
            r"\1",
            flt,
        )
        # Split glued Caption onto its own Plain Layout paragraph
        flt = re.sub(
            r"(\\end\{tikzpicture\}[\s\S]*?\\end_inset)\s*(?=\\begin_inset\s+Caption\b)",
            lambda cm: cm.group(1) + "\n\\end_layout\n\n\\begin_layout Plain Layout\n" + ("\\lang hebrew\n" if is_hebrew else ""),
            flt,
        )
        return flt

    lyx_content = re.sub(
        r"\\begin_inset Float figure\b[\s\S]*?\\begin_inset Caption[\s\S]*?\\end_inset\s*\n\s*\\end_layout\s*\n\s*\\end_inset",
        _clean_float_figure,
        lyx_content,
    )

    # 5. Strip noise ERTs (\noalign{}, \protect, empty {}, \tightlist, empty comments)
    lyx_content = re.sub(
        _ERT_BLOCK_START + r"(?:(?:\{\})|(?:(?:\\backslash\s*|\\)(?:noalign\{\}|protect|tightlist)))\s*" + _ERT_BLOCK_END,
        "", lyx_content
    )
    lyx_content = re.sub(
        r"\\begin_inset ERT\s+status\s+\w+\s*(?:\\begin_layout Plain Layout\s*(?:%[^\n]*)?\s*\\end_layout\s*)+\\end_inset",
        "", lyx_content
    )

    # 6. Clean up empty Standard layouts left behind
    lyx_content = re.sub(r"\\begin_layout Standard\s*\\end_layout\s*", "", lyx_content)

    return lyx_content


def _convert_preamble_title(lyx_content: str) -> str:
    """Convert \\title{...} in \\begin_preamble + \\maketitle ERT in body into native \\begin_layout Title."""
    pre_m = re.search(r"(\\begin_preamble\b)([\s\S]*?)(\\end_preamble\b)", lyx_content)
    mk_re = re.compile(
        r"(?:\\begin_layout\s+Standard\s*)?" +
        _ERT_BLOCK_START + r"(?:\\backslash\s*|\\)maketitle\s*" + _ERT_BLOCK_END +
        r"(?:\s*\\end_layout)?"
    )
    if not pre_m:
        return lyx_content

    pre_txt = pre_m.group(2)
    title_m = re.search(r"\\title\s*\{", pre_txt)
    if title_m and r"\begin_layout Title" not in lyx_content and mk_re.search(lyx_content):
        grp = extract_balanced_group(pre_txt, title_m.end() - 1, "{", "}")
        if grp:
            title_val, end_pos = grp
            title_val = title_val.strip()
            # Remove \title{...} and empty \author{} / \date{} from preamble
            new_pre = pre_txt[:title_m.start()] + pre_txt[end_pos:]
            new_pre = re.sub(r"^[ \t]*\\(?:author|date)\{\s*\}[ \t]*\r?\n?", "", new_pre, flags=re.MULTILINE)
            lyx_content = lyx_content[:pre_m.start(2)] + new_pre + lyx_content[pre_m.end(2):]
            lyx_content = mk_re.sub(
                lambda _: f"\\begin_layout Title\n{title_val}\n\\end_layout",
                lyx_content,
                count=1,
            )
    elif r"\begin_layout Title" in lyx_content:
        lyx_content = mk_re.sub("", lyx_content)

    return lyx_content


# ---------------------------------------------------------------------------
# Master entry point
# ---------------------------------------------------------------------------

def convert(input_tex_path, output_lyx_path, *, lang="auto", style="auto"):
    """Convert a .tex file to a clean .lyx file."""
    tex_content, _ = read_file_robustly(input_tex_path)
    resolved_lang = detect_tex_language(tex_content) if (not lang or lang.lower() == "auto") else lang.lower()
    resolved_style = detect_style_from_text(tex_content, style)
    apply_rtl = resolved_lang in RTL_LANGUAGES
    doc_margins = extract_margins(tex_content)
    main_font = _extract_main_font_from_tex(tex_content)

    out_dir = os.path.dirname(os.path.abspath(output_lyx_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    print(f"[ tex2lyx ] Converting {input_tex_path}")
    print(f"  Language: {resolved_lang} ({'RTL' if apply_rtl else 'LTR'})")
    print(f"  Style   : {resolved_style}")

    # Step 1: Pre-sanitize a temp copy for tex2lyx
    sanitized_tex = _preprocess_tex_for_tex2lyx(tex_content)
    tex_dir = os.path.dirname(os.path.abspath(input_tex_path))
    tmp_tex = os.path.join(tex_dir, f"_tex2lyx_tmp_{uuid.uuid4().hex[:8]}.tex")
    with open(tmp_tex, "w", encoding="utf-8") as f:
        f.write(sanitized_tex)

    try:
        print("[ tex2lyx ] Running LyX's tex2lyx tool...")
        _run_tex2lyx(tmp_tex, output_lyx_path)
    finally:
        if os.path.exists(tmp_tex):
            os.unlink(tmp_tex)

    # Step 2-3: Post-processing
    lyx_content, _ = read_file_robustly(output_lyx_path)

    print("[ Header ] Fixing .lyx header...")
    lyx_content = _fix_lyx_header(lyx_content, resolved_lang, resolved_style, margins=doc_margins, main_font=main_font)

    print("[ Body ] Fixing .lyx body...")
    lyx_content = _fix_lyx_body(lyx_content, resolved_lang)
    lyx_content = _convert_preamble_title(lyx_content)

    if resolved_style == "ipho":
        print("[ IPhO ] Converting raw ERT to native IPhO layouts...")
        from ...custom_styles.ipho.tex2lyx import postprocess_ipho_lyx
        lyx_content = postprocess_ipho_lyx(lyx_content)
    elif resolved_style == "review":
        print("[ Review ] Cleaning Olympiad Review layouts...")
        from ...custom_styles.review.tex2lyx import postprocess_review_lyx
        lyx_content = postprocess_review_lyx(lyx_content)

    with open(output_lyx_path, "w", encoding="utf-8") as f:
        f.write(lyx_content)

    print(f"[ tex2lyx ] Done! Output: {output_lyx_path}")
    return output_lyx_path
