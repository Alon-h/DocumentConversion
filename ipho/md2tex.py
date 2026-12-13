"""
IPhO Markdown -> LaTeX transformation handlers (v1.1).

Reconstructs:
- # Title (<N נקודות|points>)       -> \\iphoTitle{Title}
- ## חלק A — Name (<N ...>)         -> \\iphoPart{Name}
- > [!QUESTION] A.1 (1.5 נק')       -> \\iphoqbox / \\begin{iphoqblock}
- #### פתרון סעיף A.1 / Solution A.1 -> \\begin{iphoSolution}...\\end{iphoSolution}
- 2-col GFM pipe table (מחוון/Marking Scheme) -> \\begin{iphomarkingscheme}...\\end{iphomarkingscheme}
"""

import re
from typing import Dict, List, Tuple

from .styles import LATEX_PACKAGE_NAME, parse_points
from .docx2tex import _close_open_solutions


def _clean_ipho_heading_title(raw: str) -> str:
    return re.sub(r"\s*\(\s*\d+(?:\.\d+)?\s*(?:נקודות|points)\s*\)\s*$", "", raw.strip()).strip()


def _md_inline_to_latex(text: str) -> str:
    """Convert basic inline Markdown (**bold**, *italic*, <br>, escaped pipes) inside rubric cells."""
    s = text.replace(r"\|", "|").strip()
    s = re.sub(r"\s*<br\s*/?>\s*", "\n\n", s)
    # Protect math spans so * or _ inside math are never touched
    math_spans: List[str] = []

    def _prot(m):
        math_spans.append(m.group(0))
        return f"@@@MDM{len(math_spans) - 1}@@@"

    s = re.sub(r"\$\$[\s\S]*?\$\$|\$[^$\n]+\$", _prot, s)
    s = re.sub(r"\*\*([^\n*]+?)\*\*", r"\\textbf{\1}", s)
    s = re.sub(r"\*([^\n*]+?)\*", r"\\textit{\1}", s)
    for idx, val in enumerate(math_spans):
        s = s.replace(f"@@@MDM{idx}@@@", val)
    return s.strip()


def _split_pipe_row(line: str) -> List[str]:
    """Split a GFM pipe table row handling escaped pipes \\|."""
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith(r"\|"):
        s = s[:-1]
    parts = re.split(r"(?<!\\)\|", s)
    return [p.strip() for p in parts]


def preprocess_ipho_md(md: str, lang: str = "hebrew") -> Tuple[str, Dict[str, str]]:
    """Scan Markdown lines for IPhO structures and replace headers/rubrics/wrappers
    with Pandoc-safe placeholders so inner Markdown still compiles through Pandoc.

    Returns:
        (preprocessed_md, store_dict)
    """
    store: Dict[str, str] = {}
    tok_idx = [0]

    def _new_tok(prefix: str) -> str:
        tok = f"MD2TEX{prefix}{tok_idx[0]}X"
        tok_idx[0] += 1
        return tok

    lines = md.splitlines()
    out: List[str] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]

        # 1. # Title (<N נקודות|points>)
        m_title = re.match(r"^#\s+(.+)$", line.strip())
        if m_title and re.search(r"\(\s*\d+(?:\.\d+)?\s*(?:נקודות|points)\s*\)\s*$", m_title.group(1)):
            clean = _clean_ipho_heading_title(m_title.group(1))
            tok = _new_tok("IPHOTITLE")
            store[tok] = f"\\iphoTitle{{{clean}}}"
            out.append(tok)
            i += 1
            continue

        # 2. ## חלק A — Name (...) OR ## Part A — Name (...)
        m_part = re.match(r"^##\s+(?:חלק|Part)\s+[A-Za-z0-9]+\s*[-–—]+\s*(.+)$", line.strip())
        if m_part:
            clean = _clean_ipho_heading_title(m_part.group(1))
            tok = _new_tok("IPHOPART")
            store[tok] = f"\\iphoPart{{{clean}}}"
            out.append(tok)
            i += 1
            continue

        # 3. > [!QUESTION] A.1 (1.5 נק') callout block
        m_q = re.match(r"^>\s*\[!QUESTION\]\s*(.*)$", line.strip(), re.IGNORECASE)
        if m_q:
            hdr_rest = m_q.group(1).strip()
            lbl = ""
            pts_val_str = "0"
            m_lp = re.match(
                r"^([A-Za-z0-9.]+)?\s*\(\s*(\d+(?:\.\d+)?)\s*(?:נק['׳\"]?|pts?)?\s*\)$",
                hdr_rest,
                re.IGNORECASE,
            )
            if m_lp:
                lbl = (m_lp.group(1) or "").strip()
                _, pts_val_str = parse_points(m_lp.group(2))
            else:
                # Fallback: grab first numeric token
                m_num = re.search(r"(\d+(?:\.\d+)?)", hdr_rest)
                if m_num:
                    _, pts_val_str = parse_points(m_num.group(1))
                m_l = re.match(r"^([A-Z]\.\d+)\b", hdr_rest)
                if m_l:
                    lbl = m_l.group(1)

            body_lines: List[str] = []
            i += 1
            while i < n and lines[i].lstrip().startswith(">"):
                q_ln = re.sub(r"^\s*>\s?", "", lines[i])
                body_lines.append(q_ln)
                i += 1

            idx_q = tok_idx[0]
            tok_idx[0] += 1
            s_tok = f"MD2TEXIPHOQSTART{idx_q}X"
            e_tok = f"MD2TEXIPHOQEND{idx_q}X"
            lbl_opt = f"[{lbl}]" if lbl else ""
            store[s_tok] = f"__QMETA__{lbl_opt}{{{pts_val_str}}}"
            store[e_tok] = ""
            out.append(f"{s_tok}\n\n" + "\n".join(body_lines) + f"\n\n{e_tok}")
            continue

        # 4. #### פתרון סעיף A.1 / #### Solution A.1
        m_sol = re.match(r"^#{3,5}\s+(?:פתרון(?:\s+סעיף)?|Solution)\b.*$", line.strip(), re.IGNORECASE)
        if m_sol:
            tok = _new_tok("IPHOSOL")
            store[tok] = r"\begin{iphoSolution}"
            out.append(tok)
            i += 1
            continue

        # 5. 2-column GFM Marking Scheme pipe table
        if line.strip().startswith("|") and i + 1 < n and re.match(r"^\|[\s:\-|]+\|\s*$", lines[i + 1].strip()):
            hdr_cells = _split_pipe_row(line)
            if len(hdr_cells) == 2 and any(re.search(r"(?:מחוון|Marking\s+Scheme)", c, re.I) for c in hdr_cells):
                c0_is_pts = bool(re.fullmatch(r"\*{0,2}(?:נקודות|Points)\*{0,2}", hdr_cells[0], re.I))
                rubric_title = hdr_cells[1] if c0_is_pts else hdr_cells[0]
                rubric_title = _md_inline_to_latex(re.sub(r"^\*\*(.*)\*\*$", r"\1", rubric_title).strip())

                j = i + 2
                tbl_rows: List[List[str]] = []
                while j < n and lines[j].strip().startswith("|"):
                    cells = _split_pipe_row(lines[j])
                    if len(cells) >= 2:
                        tbl_rows.append(cells[:2])
                    elif len(cells) == 1:
                        tbl_rows.append([cells[0], ""])
                    j += 1

                tex_lines = [f"\\begin{{iphomarkingscheme}}[{rubric_title}]"]
                for r in tbl_rows:
                    pts_raw = r[0] if c0_is_pts else r[1]
                    crit_raw = r[1] if c0_is_pts else r[0]
                    pts_clean = re.sub(r"^\*\*(.*)\*\*$", r"\1", pts_raw.strip()).strip()
                    if not pts_clean:
                        sec = _md_inline_to_latex(re.sub(r"^\*\*(.*)\*\*$", r"\1", crit_raw.strip()).strip())
                        tex_lines.append(f"  \\iphomarksection{{{sec}}}")
                    else:
                        crit_tex = _md_inline_to_latex(crit_raw)
                        tex_lines.append(f"  \\iphomarkitem{{{crit_tex}}}{{{pts_clean}}}")
                tex_lines.append("\\end{iphomarkingscheme}")

                tok = _new_tok("IPHORUBRIC")
                store[tok] = "\n".join(tex_lines)
                out.append(tok)
                i = j
                continue

        out.append(line)
        i += 1

    return "\n".join(out), store


def postprocess_ipho_tex_from_md(tex: str, store: Dict[str, str], is_hebrew: bool = True) -> str:
    """Restore IPhO placeholders in Pandoc-generated LaTeX and close open solutions."""
    # 1. Restore question blocks (choosing \iphoqbox vs \begin{iphoqblock})
    q_pairs = []
    for tok, val in store.items():
        if tok.startswith("MD2TEXIPHOQSTART"):
            idx = tok[len("MD2TEXIPHOQSTART"):-1]
            e_tok = f"MD2TEXIPHOQEND{idx}X"
            meta_str = val.replace("__QMETA__", "", 1)
            q_pairs.append((tok, e_tok, meta_str))

    for s_tok, e_tok, meta_str in q_pairs:
        pat = re.compile(rf"[ \t]*{re.escape(s_tok)}[ \t]*\r?\n?([\s\S]*?)\r?\n?[ \t]*{re.escape(e_tok)}[ \t]*")

        def _repl_q(m, ms=meta_str):
            inner = m.group(1).strip()
            has_multi = ("\n\n" in inner) or bool(re.search(r"\\begin\{(?:itemize|enumerate|center|figure)\}", inner))
            if has_multi:
                return f"\n\\begin{{iphoqblock}}{ms}\n{inner}\n\\end{{iphoqblock}}\n"
            return f"\n\\iphoqbox{ms}{{{inner}}}\n"

        tex = pat.sub(_repl_q, tex)

    # 2. Restore Title, Part, Solution start, Rubric tables
    for tok, val in store.items():
        if tok.startswith(("MD2TEXIPHOTITLE", "MD2TEXIPHOPART", "MD2TEXIPHOSOL", "MD2TEXIPHORUBRIC")):
            tex = tex.replace(tok, lambda _m=None, v=val: v) if False else tex.replace(tok, val)

    # 3. Close any open \begin{iphoSolution} before next part / QBox / rubric / \end{document}
    tex = _close_open_solutions(tex)

    # Clean stray \label immediately following IPhO commands if Pandoc inserted one
    tex = re.sub(r"(\\ipho(?:Title|Part)\{[^{}]*\})\s*\\label\{[^}]+\}", r"\1", tex)
    return tex
