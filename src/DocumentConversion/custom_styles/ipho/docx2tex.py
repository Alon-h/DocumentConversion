"""
IPhO Word (DOCX) -> LaTeX (.tex) reverse transformation handlers (v1.1).

Reconstructs:
- \\iphoTitle{...}
- \\iphoPart{...}
- \\iphoqbox[lbl]{pts}{...} / \\begin{iphoqblock}[lbl]{pts}...\\end{iphoqblock}
- \\begin{iphoSolution}...\\end{iphoSolution} (properly closed!)
- \\begin{iphomarkingscheme}...\\end{iphomarkingscheme} with \\iphomarksection & \\iphomarkitem
- Proper package load order (ipho_olympiad_style BEFORE hebrew_settings!)
"""

import re
from typing import Dict, List, Optional, Tuple
from ...config import RTL_LANGUAGES
from ...core.tex_utils import replace_latex_command, extract_balanced_group
from .styles import (
    LATEX_PACKAGE_NAME,
    WORD_STYLE_TITLE,
    WORD_STYLE_PART,
    WORD_STYLE_SOLUTION,
    WORD_TBL_STYLE_QBOX,
    WORD_TBL_STYLE_RUBRIC,
)


def _ensure_ipho_preamble(tex: str, lang: str) -> str:
    """Ensure physics_macros + ipho_olympiad_style load BEFORE hebrew_settings."""
    if LATEX_PACKAGE_NAME in tex:
        return tex

    is_rtl = (lang or "hebrew").lower() in RTL_LANGUAGES
    if r"\begin{document}" not in tex:
        return tex

    preamble, body = tex.split(r"\begin{document}", 1)
    additions = []
    if "physics_macros" not in preamble:
        additions.append(r"\usepackage{physics_macros}")
    additions.append(r"\usepackage{ipho_olympiad_style}")

    hs_m = re.search(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", preamble, re.MULTILINE)
    if hs_m:
        # Insert BEFORE hebrew_settings (v1.2 load order)
        idx = hs_m.start()
        preamble = preamble[:idx] + "\n".join(additions) + "\n" + preamble[idx:]
    else:
        if is_rtl:
            additions.append(r"\usepackage{hebrew_settings}")
        preamble = preamble.rstrip() + "\n" + "\n".join(additions) + "\n"

    return preamble + r"\begin{document}" + body


def _extract_table_rows(table_body: str):
    """Extract cleaned data rows (each row is a list of cell strings) from Pandoc longtable/tabular."""
    body = table_body
    # Strip outer {\def\LTcaptype{none} ... } wrapper if present
    body = re.sub(r"^\{\\def\\LTcaptype\{none\}[^\n]*\n?", "", body)
    body = re.sub(r"\}\s*$", "", body) if body.rstrip().endswith("}") and r"\end{longtable}" in body else body
    if r"\endlastfoot" in body:
        if r"\endfirsthead" in body:
            head_part = body.split(r"\endfirsthead", 1)[0]
        elif r"\endhead" in body:
            head_part = body.split(r"\endhead", 1)[0]
        else:
            head_part = ""
        tail_part = body.split(r"\endlastfoot", 1)[1]
        body = (head_part + "\n" + tail_part) if head_part.strip() else tail_part
    elif r"\endhead" in body:
        parts = body.split(r"\endhead", 1)
        head_part = parts[0].split(r"\endfirsthead", 1)[0] if r"\endfirsthead" in parts[0] else parts[0]
        body = head_part + "\n" + parts[1]
    while True:
        m_beg = re.search(r"\\begin\{(?:longtable|tabular)\}(?:\[[^\]]*\])?", body)
        if not m_beg:
            break
        j = m_beg.end()
        while j < len(body) and body[j] in " \t\r\n":
            j += 1
        end_pos = m_beg.end()
        if j < len(body) and body[j] == "{":
            grp = extract_balanced_group(body, j, "{", "}")
            if grp:
                end_pos = grp[1]
        body = body[:m_beg.start()] + body[end_pos:]
    body = re.sub(r"\\end\{(?:longtable|tabular)\}", "", body)
    body = re.sub(r"\\noalign\{\}", "", body)
    body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|endfoot|endlastfoot|strut)\b", "", body)
    body = re.sub(r"\\begin\{minipage\}\[[^\]]*\]\{\\linewidth\}(?:\\(?:raggedright|raggedleft|centering))?", "", body)
    body = re.sub(r"\\end\{minipage\}", "", body)
    # Unwrap \multicolumn{N}{spec}{content} -> content (balanced-brace safe for nested \real{...})
    body = replace_latex_command(
        body,
        "multicolumn",
        lambda _o, args: re.sub(r"^%\s*", "", args[2].lstrip()).strip(),
        num_mandatory=3,
    )

    raw_rows = re.split(r"\\tabularnewline|\\\\", body)
    rows = []
    for rr in raw_rows:
        rr = rr.strip()
        if not rr:
            continue
        cells = [c.strip() for c in rr.split("&")]
        rows.append(cells)
    return rows


def _close_open_solutions(tex: str) -> str:
    """Insert matching \\end{iphoSolution} before the next IPhO block, part, rubric, or \\end{document}."""
    if r"\begin{iphoSolution}" not in tex:
        return tex

    # Split into chunks at every structural boundary
    boundary_re = re.compile(
        r"(?=\\begin\{iphoSolution\}|\\begin\{iphomarkingscheme\}|\\begin\{iphoqblock\}|"
        r"\\iphoqbox\b|\\iphoPart\b|\\iphoTitle\b|\\end\{document\})"
    )
    parts = boundary_re.split(tex)
    out = []
    in_sol = False

    for part in parts:
        starts_sol = part.startswith(r"\begin{iphoSolution}")
        starts_boundary = bool(re.match(
            r"\\(?:begin\{(?:iphoSolution|iphomarkingscheme|iphoqblock)\}|iphoqbox\b|iphoPart\b|iphoTitle\b|end\{document\})",
            part,
        ))

        if in_sol and starts_boundary:
            out.append("\n\\end{iphoSolution}\n\n")
            in_sol = False

        out.append(part)
        if starts_sol:
            in_sol = True
        if r"\end{iphoSolution}" in part:
            in_sol = False

    if in_sol:
        out.append("\n\\end{iphoSolution}\n")

    return "".join(out)


def postprocess_ipho_tex_from_docx(tex: str, lang: str = "hebrew",
                                   docx_meta: Optional[Dict] = None) -> str:
    """Transform Pandoc LaTeX output into clean IPhO v1.1 LaTeX commands."""
    # 1. Preamble injection (respecting lang & hebrew_settings late load order)
    tex = _ensure_ipho_preamble(tex, lang)
    meta = docx_meta or {}
    custom_paras: Dict[str, str] = meta.get("custom_para_styles") or {}
    tbl_styles: List[Tuple[Optional[str], str]] = meta.get("table_styles") or []
    rubric_tbl_to_color = {v: k for k, v in WORD_TBL_STYLE_RUBRIC.items()}
    detected_rubric_colors: List[str] = []

    def _clean_ipho_title_text(raw: str) -> str:
        clean = re.sub(r'\\textenglish\{([^}]*)\}', r'\1', raw)
        clean = re.sub(r'\s*\(\d+(?:\.\d+)?\s*(?:נקודות|points)\)', '', clean).strip()
        return clean

    def _clean_ipho_part_text(raw: str) -> Optional[str]:
        plain = re.sub(r'\\textenglish\{([^}]*)\}', r'\1', raw)
        m_part = re.search(r'(?:חלק|Part)\s+[A-Za-z0-9]+\s*[-–—]+\s*(.*?)(?:\s*\([^)]*\))?$', plain)
        if m_part:
            return m_part.group(1).strip()
        return None

    # 1b. Promote plain paragraphs that carried named IPhO_Title / IPhO_Part / IPhO_Solution styles
    if custom_paras and r"\begin{document}" in tex:
        ipho_style_set = {WORD_STYLE_TITLE, WORD_STYLE_PART, WORD_STYLE_SOLUTION}
        if any(s in ipho_style_set for s in custom_paras.values()):
            preamble, body = tex.split(r"\begin{document}", 1)
            out_lines = []
            for line in body.split("\n"):
                st = line.strip()
                if st and not st.startswith("\\"):
                    plain = re.sub(r"\\(?:textbf|textenglish|texthebrew|L|R)\{([^{}]*)\}", r"\1", st)
                    plain_norm = re.sub(r"\s+", " ", plain).strip()
                    pstyle = custom_paras.get(plain_norm)
                    if pstyle == WORD_STYLE_TITLE:
                        out_lines.append(f"\n\\iphoTitle{{{_clean_ipho_title_text(st)}}}\n")
                        continue
                    if pstyle == WORD_STYLE_PART:
                        part_nm = _clean_ipho_part_text(st) or st
                        out_lines.append(f"\n\\iphoPart{{{part_nm}}}\n")
                        continue
                    if pstyle == WORD_STYLE_SOLUTION:
                        out_lines.append("\n\\begin{iphoSolution}\n")
                        continue
                out_lines.append(line)
            tex = preamble + r"\begin{document}" + "\n".join(out_lines)

    # 2. Reconstruct \iphoTitle (balanced-brace safe)
    def _repl_sec_title(_opt, args, orig_cmd="section"):
        raw = args[0].strip()
        if re.search(r"(?:נקודות|points)", raw):
            return f"\n\\iphoTitle{{{_clean_ipho_title_text(raw)}}}\n"
        return f"\\{orig_cmd}{{{raw}}}"

    for scmd in ("section*", "section", "title"):
        tex = replace_latex_command(tex, scmd, lambda o, a, c=scmd: _repl_sec_title(o, a, c), num_mandatory=1)

    # 3. Reconstruct \iphoPart (balanced-brace safe — handles \textenglish{A} inside heading!)
    def _repl_subsec_part(_opt, args, orig_cmd="subsection"):
        raw = args[0].strip()
        part_name = _clean_ipho_part_text(raw)
        if part_name is not None:
            return f"\n\\iphoPart{{{part_name}}}\n"
        return f"\\{orig_cmd}{{{raw}}}"

    for sscmd in ("subsection*", "subsection"):
        tex = replace_latex_command(tex, sscmd, lambda o, a, c=sscmd: _repl_subsec_part(o, a, c), num_mandatory=1)

    # 4. Reconstruct \iphoqbox / iphoqblock AND \begin{iphomarkingscheme} from tables
    used_tbl_indices = set()

    def _match_ipho_table_style(rows: List[List[str]]) -> Optional[str]:
        if not rows or not tbl_styles:
            return None
        r0_plain = " ".join(re.sub(r"\\(?:textbf|textenglish|texthebrew|L|R)\{([^{}]*)\}", r"\1", c) for c in rows[0])
        r0_norm = re.sub(r"\s+", " ", r0_plain).strip()
        for idx, (sid, preview) in enumerate(tbl_styles):
            if idx in used_tbl_indices:
                continue
            if sid != WORD_TBL_STYLE_QBOX and sid not in rubric_tbl_to_color:
                continue
            if not preview or preview in r0_norm or r0_norm in preview:
                used_tbl_indices.add(idx)
                return sid
        return None

    def repl_table(m):
        table_body = m.group(0)
        rows = _extract_table_rows(table_body)
        if not rows:
            return table_body

        matched_sid = _match_ipho_table_style(rows)
        if matched_sid in rubric_tbl_to_color:
            detected_rubric_colors.append(rubric_tbl_to_color[matched_sid])

        # 4a. Check for 2-column IPhO Marking Scheme rubric table
        if len(rows) >= 2 and len(rows[0]) == 2:
            hdr_joined = " ".join(rows[0])
            is_rubric_by_style = matched_sid in rubric_tbl_to_color
            is_rubric_by_text = bool(
                re.search(r"(?:מחוון|Marking\s+Scheme)", hdr_joined, re.IGNORECASE)
                and re.search(r"(?:נקודות|Points)", hdr_joined, re.IGNORECASE)
            )
            if is_rubric_by_style or is_rubric_by_text:
                c0_is_pts = bool(re.fullmatch(r"(?:\\textbf\{)?(?:נקודות|Points)\}?", rows[0][0].strip(), re.IGNORECASE))
                hdr_title = rows[0][1] if c0_is_pts else rows[0][0]
                hdr_title = " ".join(re.sub(r"^\\textbf\{([\s\S]*)\}$", r"\1", hdr_title.strip()).split())
                lines = [f"\n\\begin{{iphomarkingscheme}}[{hdr_title}]"]
                for r in rows[1:]:
                    if len(r) == 1:
                        sec = re.sub(r"^\\textbf\{(.*)\}$", r"\1", r[0].strip()).strip()
                        lines.append(f"  \\iphomarksection{{{sec}}}")
                    elif len(r) >= 2:
                        pts_cell = r[0] if c0_is_pts else r[1]
                        crit_cell = r[1] if c0_is_pts else r[0]
                        pts_clean = re.sub(r"^\\textbf\{(.*)\}$", r"\1", pts_cell.strip()).strip()
                        if not pts_clean and crit_cell.strip():
                            sec = re.sub(r"^\\textbf\{(.*)\}$", r"\1", crit_cell.strip()).strip()
                            lines.append(f"  \\iphomarksection{{{sec}}}")
                        else:
                            lines.append(f"  \\iphomarkitem{{{crit_cell.strip()}}}{{{pts_clean}}}")
                lines.append("\\end{iphomarkingscheme}\n")
                return "\n".join(lines)

        # 4b. Check for 1-row 3-column IPhO Question Box table
        plain_tbl = re.sub(r'\\textenglish\{([^}]*)\}', r'\1', table_body)
        m_pts = re.search(r'(\d+(?:\.\d+)?)\s*(?:נק[\'\"]?|pts)', plain_tbl)
        m_lbl = re.search(r'\b([A-Z]\.\d+)\b', plain_tbl)
        if matched_sid == WORD_TBL_STYLE_QBOX and len(rows[0]) >= 3:
            c0_raw = re.sub(r"\\(?:textbf|textenglish|texthebrew|L|R)\{([^{}]*)\}", r"\1", rows[0][0]).strip()
            c2_raw = re.sub(r"\\(?:textbf|textenglish|texthebrew|L|R)\{([^{}]*)\}", r"\1", rows[0][2]).strip()
            lbl = m_lbl.group(1) if m_lbl else c0_raw
            m_num = re.search(r'(\d+(?:\.\d+)?)', c2_raw)
            pts = m_pts.group(1) if m_pts else (m_num.group(1) if m_num else "0")
            q_content = rows[0][1].strip()
            if '\n\n' in q_content:
                return f"\n\\begin{{iphoqblock}}[{lbl}]{{{pts}}}\n{q_content}\n\\end{{iphoqblock}}\n"
            return f"\n\\iphoqbox[{lbl}]{{{pts}}}{{{q_content}}}\n"
        if m_pts and m_lbl and len(rows[0]) >= 3:
            pts = m_pts.group(1)
            lbl = m_lbl.group(1)
            q_content = rows[0][1].strip()
            if '\n\n' in q_content:
                return f"\n\\begin{{iphoqblock}}[{lbl}]{{{pts}}}\n{q_content}\n\\end{{iphoqblock}}\n"
            return f"\n\\iphoqbox[{lbl}]{{{pts}}}{{{q_content}}}\n"

        return table_body

    tex = re.sub(
        r'(?:\{\\def\\LTcaptype\{none\}[^\n]*\n\s*)?\\begin\{(?:longtable|tabular)\}[\s\S]*?\\end\{(?:longtable|tabular)\}(?:\s*\})?',
        repl_table,
        tex,
    )

    if detected_rubric_colors and detected_rubric_colors[0] != "red" and r"\setrubriccolor" not in tex and r"\begin{document}" in tex:
        tex = tex.replace(r"\begin{document}", f"\\setrubriccolor{{{detected_rubric_colors[0]}}}\n\\begin{{document}}", 1)

    # 5. Reconstruct \begin{iphoSolution} ... \end{iphoSolution} (balanced-brace & properly closed!)
    def _repl_subsub_sol(_opt, args, orig_cmd="subsubsection"):
        raw = args[0].strip()
        if re.search(r"(?:פתרון סעיף|Solution)", raw):
            return "\n\\begin{iphoSolution}\n"
        return f"\\{orig_cmd}{{{raw}}}"

    for ssscmd in ("subsubsection*", "subsubsection"):
        tex = replace_latex_command(tex, ssscmd, lambda o, a, c=ssscmd: _repl_subsub_sol(o, a, c), num_mandatory=1)
    tex = _close_open_solutions(tex)

    # Clean stray \label{...} directly following \iphoTitle/\iphoPart/\begin{iphoSolution}
    tex = re.sub(r"(\\ipho(?:Title|Part)\{[^{}]*\})\s*\\label\{[^}]+\}", r"\1", tex)
    tex = re.sub(r"(\\begin\{iphoSolution\})\s*\\label\{[^}]+\}", r"\1", tex)

    return tex
