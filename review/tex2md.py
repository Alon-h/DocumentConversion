"""
Olympiad Review LaTeX -> Markdown transformation handlers (olympiad_review.sty v1.1).

Converts:
- \\reviewtitle, \\reviewsubtitle, \\revieworg, \\makereviewtitle -> # Title + subtitle/org banner
- \\begin{summarybox|examplebox|ideabox|remarkbox|warningbox}[opts]{Title} ... \\end{...}
  -> <a id="label"></a> + Obsidian/GitHub callouts (> [!SUMMARY|EXAMPLE|TIP|NOTE|WARNING])
"""

import re
from typing import Dict, List, Tuple

from .styles import REVIEW_BOX_ENVS, format_box_title
from .tex2docx import _extract_review_metadata
from ..common.tex_utils import parse_latex_command_args, replace_latex_command

REVIEW_ENV_TO_CALLOUT = {
    "summarybox": "SUMMARY",
    "examplebox": "EXAMPLE",
    "ideabox": "TIP",
    "remarkbox": "NOTE",
    "warningbox": "WARNING",
}


def extract_review_metadata(tex: str, is_hebrew: bool) -> Dict[str, str]:
    """Extract \\reviewtitle, \\reviewsubtitle, \\revieworg with defaults."""
    return _extract_review_metadata(tex, is_hebrew)


def _strip_lang_wrappers(text: str) -> str:
    for cmd in ("textenglish", "texthebrew", "en", "he", "RL", "LR", "L", "R"):
        text = replace_latex_command(text, cmd, lambda _o, a: a[0], num_mandatory=1)
    return text


def preprocess_review_tex_for_md(tex: str, lang: str = "english") -> Tuple[str, Dict[str, str], Dict[str, str]]:
    """Replace \\makereviewtitle and all 5 review boxes with Pandoc-safe placeholders.

    Returns:
        (modified_tex, store_dict, meta_dict)
    """
    is_heb = (lang or "english").lower() == "hebrew"
    meta = _extract_review_metadata(tex, is_heb)
    store: Dict[str, str] = {}
    tok_idx = [0]

    def _new_tok(prefix: str) -> str:
        tok = f"MD{prefix}{tok_idx[0]}X"
        tok_idx[0] += 1
        return tok

    # Strip preamble metadata macros so Pandoc doesn't render duplicate text
    for cmd in ("reviewtitle", "reviewsubtitle", "revieworg"):
        tex = replace_latex_command(tex, cmd, lambda _o, _a: "", num_mandatory=1)

    if r"\begin{document}" in tex:
        preamble, body = tex.split(r"\begin{document}", 1)
        has_doc = True
    else:
        preamble, body = "", tex
        has_doc = False

    def _repl_maketitle(_m):
        tok = _new_tok("REVTITLE")
        banner = f"# {_strip_lang_wrappers(meta['title'])}"
        sub = _strip_lang_wrappers(meta.get("subtitle", "")).strip()
        org = _strip_lang_wrappers(meta.get("org", "")).strip()
        if sub and org:
            banner += f"\n\n> *{sub} — {org}*"
        elif sub or org:
            banner += f"\n\n> *{sub or org}*"
        store[tok] = banner
        return f"\n\n{tok}\n\n"

    body = re.sub(r"\\makereviewtitle\b", _repl_maketitle, body)

    section_num = 0
    box_counters = {env: 0 for env in REVIEW_BOX_ENVS}
    env_alt = "|".join(REVIEW_BOX_ENVS)
    token_re = re.compile(r"\\section(?:\[[^\]]*\])?\{|\\begin\{(" + env_alt + r")\}")

    out: List[str] = []
    i = 0
    n = len(body)
    while i < n:
        m = token_re.search(body, i)
        if not m:
            out.append(body[i:])
            break

        if m.group(1) is None:
            section_num += 1
            box_counters["examplebox"] = 0
            out.append(body[i:m.end()])
            i = m.end()
            continue

        env_name = m.group(1)
        parsed = parse_latex_command_args(body, m.end(), num_mandatory=1, allow_optional=True)
        end_tag = f"\\end{{{env_name}}}"
        if not parsed:
            out.append(body[i:m.end()])
            i = m.end()
            continue

        opt_str, args, after_args = parsed
        end_idx = body.find(end_tag, after_args)
        if end_idx == -1:
            out.append(body[i:m.end()])
            i = m.end()
            continue

        raw_title = _strip_lang_wrappers(args[0].strip())
        inner_body = body[after_args:end_idx].strip()

        lbl_id = ""
        if opt_str:
            lm = re.search(r"\blabel\s*=\s*([^,\]]+)", opt_str)
            if lm:
                lbl_id = lm.group(1).strip()

        from .styles import get_box_palette
        pal = get_box_palette(env_name)
        num_str = ""
        if pal["numbered"]:
            box_counters[env_name] += 1
            if pal["within_section"] and section_num > 0:
                num_str = f"{section_num}.{box_counters[env_name]}"
            else:
                num_str = str(box_counters[env_name])

        if lbl_id:
            meta.setdefault("_label_map", {})[lbl_id] = (env_name.replace("box", ""), num_str or lbl_id)

        full_title = format_box_title(env_name, raw_title, num_str, is_heb)
        ctype = REVIEW_ENV_TO_CALLOUT.get(env_name, "NOTE")

        idx_r = tok_idx[0]
        tok_idx[0] += 1
        s_tok = f"MDREVBOXSTART{idx_r}X"
        e_tok = f"MDREVBOXEND{idx_r}X"
        anchor = f'<a id="{lbl_id}"></a>\n' if lbl_id else ""
        store[s_tok] = f"{anchor}> [!{ctype}] {full_title}".rstrip()
        store[e_tok] = ""

        out.append(body[i:m.start()])
        out.append(f"\n\n{s_tok}\n\n{inner_body}\n\n{e_tok}\n\n")
        i = end_idx + len(end_tag)

    new_body = "".join(out)
    if has_doc:
        return preamble + r"\begin{document}" + new_body, store, meta
    return new_body, store, meta


def postprocess_review_md(md: str, store: Dict[str, str]) -> str:
    """Restore Review title banner and wrap box contents in Obsidian callout blockquotes."""
    box_pairs = []
    for tok, val in store.items():
        if tok.startswith("MDREVBOXSTART"):
            idx = tok[len("MDREVBOXSTART"):-1]
            e_tok = f"MDREVBOXEND{idx}X"
            box_pairs.append((tok, e_tok, val))

    for s_tok, e_tok, header in box_pairs:
        pat = re.compile(rf"[ \t]*{re.escape(s_tok)}[ \t]*\r?\n([\s\S]*?)\r?\n[ \t]*{re.escape(e_tok)}[ \t]*")

        def _repl_box(m, hdr=header):
            inner = m.group(1).strip()
            lines = inner.splitlines() if inner else [""]
            quoted = "\n".join(f"> {ln}" if ln.strip() else ">" for ln in lines)
            return f"{hdr}\n{quoted}"

        md = pat.sub(_repl_box, md)

    for tok, val in store.items():
        if tok.startswith("MDREVTITLE"):
            md = md.replace(tok, val)

    return md
