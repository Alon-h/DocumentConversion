"""
IPhO LaTeX -> Markdown transformation handlers (v1.1).

Maps:
- \\iphoTitle{...}               -> # Title (<total points>)
- \\iphoPart{...}                -> ## חלק A — Name (<part points>) / Part A — ...
- \\iphoqbox / iphoqblock        -> > [!QUESTION] A.1 (1.5 נק') callout
- \\begin{iphoSolution}          -> #### פתרון סעיף A.1 / #### Solution A.1
- \\begin{iphomarkingscheme}     -> 2-column GFM pipe table
"""

import re
from typing import Dict, List, Tuple

from .styles import (
    format_part_points,
    format_points_label,
    parse_points,
    part_number_to_letter,
)
from .tex2docx import (
    _iter_ipho_events,
    _parse_rubric_rows,
    extract_ipho_header_metadata,
)
from ..common.tex_utils import replace_latex_command


def extract_ipho_metadata(tex: str) -> Dict[str, str]:
    """Extract IPhO header metadata + optional rubric color from raw LaTeX."""
    meta = extract_ipho_header_metadata(tex)
    m_rc = re.search(r"\\setrubriccolor\{([^}]+)\}", tex)
    if m_rc:
        meta["rubriccolor"] = m_rc.group(1).strip()
    return meta


def _strip_tex_lang_wrappers(text: str) -> str:
    """Balanced-brace unwrap \\textenglish, \\en, \\texthebrew, \\he, \\L, \\R, \\RL, \\LR."""
    for cmd in ("textenglish", "texthebrew", "en", "he", "RL", "LR", "L", "R", "mbox"):
        text = replace_latex_command(text, cmd, lambda _o, a: a[0], num_mandatory=1)
    return text


def _format_rubric_cell_md(cell_tex: str) -> str:
    """Clean a rubric criterion LaTeX fragment for single-line GFM pipe table Markdown."""
    s = cell_tex.strip()
    s = _strip_tex_lang_wrappers(s)
    # Collapse display math \[...\] or \begin{equation*}...\end{equation*} into inline $...$
    s = re.sub(r"\\\[\s*([\s\S]*?)\s*\\\]", lambda m: "$" + " ".join(m.group(1).split()) + "$", s)
    s = re.sub(r"\$\$\s*([\s\S]*?)\s*\$\$", lambda m: "$" + " ".join(m.group(1).split()) + "$", s)
    s = re.sub(
        r"\\begin\{(?:equation|align|gather)\*?\}([\s\S]*?)\\end\{(?:equation|align|gather)\*?\}",
        lambda m: "$" + " ".join(m.group(1).split()) + "$",
        s,
    )
    # Normalize \(...\) -> $...$
    s = re.sub(r"\\\(\s*([\s\S]*?)\s*\\\)", lambda m: f"${m.group(1).strip()}$", s)
    # Basic inline LaTeX formatting inside table cells
    s = replace_latex_command(s, "textbf", lambda _o, a: f"**{a[0].strip()}**", num_mandatory=1)
    s = replace_latex_command(s, "textit", lambda _o, a: f"*{a[0].strip()}*", num_mandatory=1)
    s = replace_latex_command(s, "emph", lambda _o, a: f"*{a[0].strip()}*", num_mandatory=1)
    # Flatten itemize lists inside rubric cells
    s = re.sub(r"\\begin\{(?:itemize|enumerate)\}(?:\[[^\]]*\])?", "", s)
    s = re.sub(r"\\end\{(?:itemize|enumerate)\}", "", s)
    s = re.sub(r"[ \t]*\\item(?:\[[^\]]*\])?\s*", " • ", s)
    # Collapse paragraph breaks / newlines into <br> so GFM pipe tables stay valid
    s = re.sub(r"\r?\n\s*\r?\n+", " <br> ", s)
    s = re.sub(r"\s*\r?\n\s*", " ", s)
    s = s.replace("|", "\\|")
    s = re.sub(r" {2,}", " ", s).strip()
    return s


def preprocess_ipho_tex_for_md(tex: str, lang: str = "hebrew") -> Tuple[str, Dict[str, str]]:
    """Replace IPhO constructs with Pandoc-safe pure-alphanumeric placeholders.

    Returns:
        (modified_tex, store_dict) where store_dict maps placeholder tokens to
        the Markdown payloads restored after Pandoc conversion.
    """
    is_heb = (lang or "hebrew").lower() == "hebrew"
    store: Dict[str, str] = {}
    tok_idx = [0]

    def _new_pair(prefix: str) -> Tuple[str, str]:
        idx = tok_idx[0]
        tok_idx[0] += 1
        return f"MD{prefix}START{idx}X", f"MD{prefix}END{idx}X"

    def _new_tok(prefix: str) -> str:
        tok = f"MD{prefix}{tok_idx[0]}X"
        tok_idx[0] += 1
        return tok
    for cmd in ("qprefix", "qnumber", "examtype", "olympiadname", "languagever", "setrubriccolor"):
        tex = replace_latex_command(tex, cmd, lambda _o, _a: "", num_mandatory=1)

    if r"\begin{document}" in tex:
        preamble, body = tex.split(r"\begin{document}", 1)
        has_doc = True
    else:
        preamble, body = "", tex
        has_doc = False

    events = list(_iter_ipho_events(body))

    # Pass 1: Compute per-part and exam point totals
    part_totals: Dict[int, float] = {}
    part_q_counters: Dict[int, int] = {}
    cur_part_idx = 0
    total_pts = 0.0

    for kind, _s, _e, data in events:
        if kind == "part":
            cur_part_idx += 1
            part_totals[cur_part_idx] = 0.0
            part_q_counters[cur_part_idx] = 0
        elif kind in ("qbox", "qblock"):
            pts_val, _ = parse_points(data["pts"])
            total_pts += pts_val
            if cur_part_idx > 0:
                part_totals[cur_part_idx] += pts_val
                part_q_counters[cur_part_idx] += 1
            else:
                part_q_counters[0] = part_q_counters.get(0, 0) + 1

    # Pass 2: Build Pandoc-safe marker replacements
    cur_part_idx = 0
    q_in_part = 0
    standalone_q = 0
    cur_q_label = "1"
    part_word = "חלק" if is_heb else "Part"
    sol_word = "פתרון סעיף" if is_heb else "Solution"
    pts_col_hdr = "נקודות" if is_heb else "Points"

    out_chunks: List[str] = []
    last_pos = 0

    for kind, start, end, data in events:
        out_chunks.append(body[last_pos:start])
        last_pos = end

        if kind == "rubriccolor":
            continue

        elif kind == "title":
            t_txt = _strip_tex_lang_wrappers(data["text"]).strip()
            has_questions = total_pts > 0 or len(part_totals) > 0
            if has_questions:
                tot_str = format_part_points(total_pts, lang)
                md_line = f"# {t_txt} ({tot_str})"
            else:
                md_line = f"# {t_txt}"
            tok = _new_tok("IPHOTITLE")
            store[tok] = md_line
            out_chunks.append(f"\n\n{tok}\n\n")

        elif kind == "part":
            cur_part_idx += 1
            q_in_part = 0
            letter = part_number_to_letter(cur_part_idx)
            ptot_str = format_part_points(part_totals.get(cur_part_idx, 0.0), lang)
            p_txt = _strip_tex_lang_wrappers(data["text"]).strip()
            tok = _new_tok("IPHOPART")
            store[tok] = f"## {part_word} {letter} — {p_txt} ({ptot_str})"
            out_chunks.append(f"\n\n{tok}\n\n")

        elif kind in ("qbox", "qblock"):
            if cur_part_idx > 0:
                q_in_part += 1
                default_lbl = f"{part_number_to_letter(cur_part_idx)}.{q_in_part}"
            else:
                standalone_q += 1
                default_lbl = str(standalone_q)
            lbl = _strip_tex_lang_wrappers(data.get("lbl") or default_lbl).strip()
            cur_q_label = lbl
            pts_val, _ = parse_points(data["pts"])
            pts_lbl, _ = format_points_label(pts_val, lang)
            s_tok, e_tok = _new_pair("IPHOQ")
            store[s_tok] = f"> [!QUESTION] {lbl} ({pts_lbl})"
            store[e_tok] = ""
            out_chunks.append(f"\n\n{s_tok}\n\n{data['content']}\n\n{e_tok}\n\n")

        elif kind == "solution":
            s_tok, e_tok = _new_pair("IPHOSOL")
            store[s_tok] = f"#### {sol_word} {cur_q_label}"
            store[e_tok] = ""
            out_chunks.append(f"\n\n{s_tok}\n\n{data['content']}\n\n{e_tok}\n\n")

        elif kind == "marking":
            raw_title = data.get("title")
            if raw_title:
                rubric_title = _strip_tex_lang_wrappers(raw_title).strip()
                # Collapse excessive spacing from \texthebrew{...} \textenglish{...}
                rubric_title = re.sub(r"\s{2,}", " ", rubric_title)
            else:
                rubric_title = f"{'מחוון סעיף' if is_heb else 'Marking Scheme'} {cur_q_label}"

            rows = _parse_rubric_rows(data["content"])
            md_lines = [
                f"| {rubric_title} | {pts_col_hdr} |",
                "|---|---|",
            ]
            for rkind, a, b in rows:
                if rkind in ("sec", "section"):
                    sec_txt = _format_rubric_cell_md(a)
                    md_lines.append(f"| **{sec_txt}** | |")
                else:
                    crit_txt = _format_rubric_cell_md(a)
                    _, pts_disp = parse_points(b)
                    md_lines.append(f"| {crit_txt} | **{pts_disp}** |")

            tok = _new_tok("IPHORUBRIC")
            store[tok] = "\n".join(md_lines)
            out_chunks.append(f"\n\n{tok}\n\n")

    out_chunks.append(body[last_pos:])
    new_body = "".join(out_chunks)
    if has_doc:
        return preamble + r"\begin{document}" + new_body, store
    return new_body, store


def postprocess_ipho_md(md: str, store: Dict[str, str]) -> str:
    """Restore IPhO headings, > [!QUESTION] callouts, solutions, and rubric pipe tables."""
    # 1. Replace question callout blocks: MDIPHOQSTART...X .. MDIPHOQEND...X
    q_blocks = []
    for tok, hdr in store.items():
        if tok.startswith("MDIPHOQSTART"):
            idx = tok[len("MDIPHOQSTART"):-1]
            e_tok = f"MDIPHOQEND{idx}X"
            q_blocks.append((tok, e_tok, hdr))

    for s_tok, e_tok, hdr in q_blocks:
        pat = re.compile(rf"[ \t]*{re.escape(s_tok)}[ \t]*\r?\n([\s\S]*?)\r?\n[ \t]*{re.escape(e_tok)}[ \t]*")

        def _repl_q(m, header=hdr):
            inner = m.group(1).strip()
            lines = inner.splitlines() if inner else [""]
            quoted = "\n".join(f"> {ln}" if ln.strip() else ">" for ln in lines)
            return f"{header}\n{quoted}"

        md = pat.sub(_repl_q, md)

    # 2. Replace solution headings and close markers
    for tok, val in store.items():
        if tok.startswith("MDIPHOSOLSTART"):
            md = md.replace(tok, val)
        elif tok.startswith("MDIPHOSOLEND"):
            md = re.sub(rf"\r?\n?[ \t]*{re.escape(tok)}[ \t]*\r?\n?", "\n", md)

    # 3. Replace single-line tokens (Title, Part, Rubric pipe table)
    for tok, val in store.items():
        if tok.startswith(("MDIPHOTITLE", "MDIPHOPART", "MDIPHORUBRIC")):
            md = md.replace(tok, val)

    return md
