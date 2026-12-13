"""
Olympiad Review Markdown -> LaTeX transformation handlers (olympiad_review.sty v1.1).

Reconstructs:
- # Title (+ > *Subtitle — Org*)          -> \\makereviewtitle
- > [!SUMMARY|EXAMPLE|TIP|NOTE|WARNING]   -> \\begin{summarybox|examplebox|ideabox|remarkbox|warningbox}
"""

import re
from typing import Dict, List, Tuple

CALLOUT_TO_REVIEW_ENV = {
    "SUMMARY": "summarybox",
    "EXAMPLE": "examplebox",
    "TIP": "ideabox",
    "NOTE": "remarkbox",
    "WARNING": "warningbox",
}

_BOX_TITLE_NUM_STRIP = re.compile(
    r"^(?:Example|דוגמה|Idea|רעיון|Remark|הערה|Warning|אזהרה)\s+[\d.]+\s*:\s*(.*)$",
    re.IGNORECASE,
)


def preprocess_review_md(md: str, meta: Dict[str, str]) -> Tuple[str, Dict[str, str]]:
    """Convert Olympiad Review Markdown title + callouts into Pandoc-safe placeholders.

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
    title_seen = False

    while i < n:
        line = lines[i]

        # 1. Top-level # Review Title (+ optional italic > *subtitle — org* line)
        if not title_seen and re.match(r"^#\s+.+$", line.strip()):
            title_seen = True
            h1_txt = re.sub(r"^#\s+", "", line.strip()).strip()
            if not meta.get("reviewtitle"):
                meta["reviewtitle"] = h1_txt
            tok = _new_tok("REVTITLE")
            store[tok] = r"\makereviewtitle"
            out.append(tok)
            i += 1
            # Consume blank line + optional > *subtitle — org* quote line
            j = i
            while j < n and not lines[j].strip():
                j += 1
            if j < n and re.match(r"^>\s*\*[^*\n]+\*\s*$", lines[j].strip()):
                sub_line = re.sub(r"^>\s*\*|\*\s*$", "", lines[j].strip()).strip()
                if "—" in sub_line:
                    parts = [p.strip() for p in sub_line.split("—", 1)]
                    if not meta.get("reviewsubtitle"):
                        meta["reviewsubtitle"] = parts[0]
                    if not meta.get("revieworg"):
                        meta["revieworg"] = parts[1]
                elif not meta.get("reviewsubtitle"):
                    meta["reviewsubtitle"] = sub_line
                i = j + 1
            continue

        # 2. Optional <a id="lbl"></a> immediately preceding a review callout
        pending_lbl = ""
        m_anc = re.match(r'^<a\s+id=["\']([^"\']+)["\']\s*>\s*</a>\s*$', line.strip(), re.I)
        if m_anc and i + 1 < n and re.match(r"^>\s*\[!(?:SUMMARY|EXAMPLE|TIP|NOTE|WARNING)\b", lines[i + 1].strip(), re.I):
            pending_lbl = m_anc.group(1).strip()
            i += 1
            line = lines[i]

        # 3. > [!SUMMARY|EXAMPLE|TIP|NOTE|WARNING] <title>
        m_box = re.match(r"^>\s*\[!(SUMMARY|EXAMPLE|TIP|NOTE|WARNING)\]\s*(.*)$", line.strip(), re.IGNORECASE)
        if m_box:
            ctype = m_box.group(1).upper()
            env_name = CALLOUT_TO_REVIEW_ENV[ctype]
            raw_title = m_box.group(2).strip()
            nm = _BOX_TITLE_NUM_STRIP.match(raw_title)
            clean_title = nm.group(1).strip() if nm else raw_title

            body_lines: List[str] = []
            i += 1
            while i < n and lines[i].lstrip().startswith(">"):
                body_lines.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1

            opt_lbl = f"[label={pending_lbl}]" if pending_lbl else ""
            s_tok = _new_tok("REVBOXSTART")
            e_tok = _new_tok("REVBOXEND")
            store[s_tok] = f"\\begin{{{env_name}}}{opt_lbl}{{{clean_title}}}"
            store[e_tok] = f"\\end{{{env_name}}}"
            out.append(f"{s_tok}\n\n" + "\n".join(body_lines) + f"\n\n{e_tok}")
            continue

        out.append(line)
        i += 1

    return "\n".join(out), store


def postprocess_review_tex_from_md(tex: str, store: Dict[str, str]) -> str:
    """Restore \\makereviewtitle and review box environments in Pandoc LaTeX output."""
    for tok, val in store.items():
        if tok.startswith(("MD2TEXREVTITLE", "MD2TEXREVBOXSTART", "MD2TEXREVBOXEND")):
            tex = tex.replace(tok, val)
    return tex
