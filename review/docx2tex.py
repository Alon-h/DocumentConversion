"""
Olympiad Review Word (DOCX) -> LaTeX (.tex) reverse transformation handlers.

Detects 1-column 2-row callout box tables produced by review/tex2docx and
reconstructs \\begin{summarybox|examplebox|ideabox|remarkbox|warningbox}{Title}...\\end{...}.
"""

import re
from ..config import RTL_LANGUAGES
from .styles import LATEX_PACKAGE_NAME


_BOX_PREFIX_PATTERNS = [
    ("examplebox", re.compile(r"^(?:Example|דוגמה)\s+[\d\.]+\s*:\s*(.*)$", re.IGNORECASE)),
    ("ideabox", re.compile(r"^(?:Idea|רעיון)\s+[\d\.]+\s*:\s*(.*)$", re.IGNORECASE)),
    ("remarkbox", re.compile(r"^(?:Remark|הערה)\s+[\d\.]+\s*:\s*(.*)$", re.IGNORECASE)),
    ("warningbox", re.compile(r"^(?:Warning|אזהרה)\s+[\d\.]+\s*:\s*(.*)$", re.IGNORECASE)),
]


def _ensure_review_preamble(tex: str, lang: str) -> str:
    if LATEX_PACKAGE_NAME in tex or r"\begin{document}" not in tex:
        return tex

    is_rtl = (lang or "english").lower() in RTL_LANGUAGES
    pkg_line = r"\usepackage[hebrew]{olympiad_review}" if is_rtl else r"\usepackage{olympiad_review}"
    preamble, body = tex.split(r"\begin{document}", 1)

    hs_m = re.search(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", preamble, re.MULTILINE)
    if hs_m:
        idx = hs_m.start()
        preamble = preamble[:idx] + pkg_line + "\n" + preamble[idx:]
    else:
        preamble = preamble.rstrip() + "\n" + pkg_line + "\n"
        if is_rtl:
            preamble += r"\usepackage{hebrew_settings}" + "\n"

    return preamble + r"\begin{document}" + body


def postprocess_review_tex_from_docx(tex: str, lang: str = "english") -> str:
    """Reconstruct olympiad_review.sty environments from Pandoc's DOCX->LaTeX output."""
    tex = _ensure_review_preamble(tex, lang)

    def _repl_box_table(m):
        block = m.group(0)
        body = block
        body = re.sub(r"^\{\\def\\LTcaptype\{none\}[^\n]*\n?", "", body)
        body = re.sub(r"\}\s*$", "", body) if body.rstrip().endswith("}") and r"\end{longtable}" in body else body
        if r"\endlastfoot" in body:
            head_part = body.split(r"\endfirsthead", 1)[0] if r"\endfirsthead" in body else ""
            tail_part = body.split(r"\endlastfoot", 1)[1]
            body = (head_part + "\n" + tail_part) if head_part.strip() else tail_part
        elif r"\endhead" in body:
            parts = body.split(r"\endhead", 1)
            head_part = parts[0].split(r"\endfirsthead", 1)[0] if r"\endfirsthead" in parts[0] else parts[0]
            body = head_part + "\n" + parts[1]

        body = re.sub(r"\\begin\{(?:longtable|tabular)\}(?:\[[^\]]*\])?\{[\s\S]*?@\s*\}\}", "", body)
        body = re.sub(r"\\begin\{(?:longtable|tabular)\}(?:\[[^\]]*\])?\{[^\n]*\}", "", body)
        body = re.sub(r"\\end\{(?:longtable|tabular)\}", "", body)
        body = re.sub(r"\\noalign\{\}", "", body)
        body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|endfoot|endlastfoot|strut)\b", "", body)
        body = re.sub(r"\\begin\{minipage\}\[[^\]]*\]\{\\linewidth\}(?:\\(?:raggedright|raggedleft|centering))?", "", body)
        body = re.sub(r"\\end\{minipage\}", "", body)

        rows = [r.strip() for r in re.split(r"\\tabularnewline|\\\\", body) if r.strip()]
        if len(rows) != 2 or "&" in rows[0] or "&" in rows[1]:
            return block

        title_raw = re.sub(r"^\\textbf\{(.*)\}$", r"\1", rows[0].strip()).strip()
        title_clean = re.sub(r"\\textenglish\{([^}]*)\}", r"\1", title_raw)
        box_body = rows[1].strip()

        for env_name, pat in _BOX_PREFIX_PATTERNS:
            pm = pat.match(title_clean)
            if pm:
                clean_title = pm.group(1).strip()
                return f"\n\\begin{{{env_name}}}{{{clean_title}}}\n{box_body}\n\\end{{{env_name}}}\n"

        if rows[0].strip().startswith(r"\textbf{"):
            return f"\n\\begin{{summarybox}}{{{title_raw}}}\n{box_body}\n\\end{{summarybox}}\n"

        return block

    tex = re.sub(
        r"(?:\{\\def\\LTcaptype\{none\}[^\n]*\n\s*)?\\begin\{(?:longtable|tabular)\}[\s\S]*?\\end\{(?:longtable|tabular)\}(?:\s*\})?",
        _repl_box_table,
        tex,
    )
    return tex
