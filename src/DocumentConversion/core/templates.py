"""
Word template and document geometry utilities.

Provides helper functions for resolving template paths, smart auto-template
selection, parsing margin dimensions into Word twips, and extracting geometry
settings from LaTeX.
"""

import os
import re
from typing import Dict, Optional

from ..config import TEMPLATES_DIR, STYLES_DIR, DEFAULT_MARGIN_TWIPS, A4_WIDTH_TWIPS, RTL_LANGUAGES


def get_twips(value_str: str) -> Optional[int]:
    """Convert cm, mm, in, or pt into Word's native twips (1/1440 of an inch)."""
    m = re.match(r'([\d\.]+)\s*(cm|mm|in|pt)', value_str.strip().lower())
    if not m:
        return None
    val, unit = float(m.group(1)), m.group(2)
    if unit == 'in':
        return int(round(val * 1440))
    if unit == 'cm':
        return int(round(val * 567))
    if unit == 'mm':
        return int(round(val * 56.7))
    if unit == 'pt':
        return int(round(val * 20))
    return None


def extract_margins(tex: str) -> Dict[str, Optional[int]]:
    r"""Find \geometry{} or \usepackage[...]{geometry} settings and return margins as twips."""
    margins: Dict[str, Optional[int]] = {'top': None, 'bottom': None, 'left': None, 'right': None}
    for geom_m in re.finditer(r'\\(?:usepackage\[([^\]]+)\]\{geometry\}|geometry\{([^}]+)\})', tex):
        params = geom_m.group(1) or geom_m.group(2)
        uni_m = re.search(r'(?<![a-zA-Z])margin\s*=\s*([0-9\.]+\s*[a-z]+)', params)
        if uni_m:
            twips = get_twips(uni_m.group(1))
            if twips:
                margins = {k: twips for k in margins}
        for side in ('top', 'bottom', 'left', 'right'):
            side_m = re.search(rf'\b(?:{side}|{side[0]}margin)\s*=\s*([0-9\.]+\s*[a-z]+)', params)
            if side_m:
                twips = get_twips(side_m.group(1))
                if twips:
                    margins[side] = twips
    return margins


def calculate_text_width_pt(doc_margins: Dict[str, Optional[int]]) -> float:
    """Calculate printable body text width in points based on page margins (A4 default)."""
    left_twips = doc_margins.get('left') or DEFAULT_MARGIN_TWIPS
    right_twips = doc_margins.get('right') or DEFAULT_MARGIN_TWIPS
    return (A4_WIDTH_TWIPS - left_twips - right_twips) / 20.0


def resolve_template_path(template_name_or_path: Optional[str],
                          search_dir: Optional[str] = None) -> Optional[str]:
    """Find a Word template by exact path, relative path, or bundled name."""
    if not template_name_or_path or template_name_or_path.lower() in ("none", "auto"):
        return None

    # 1. Direct file
    if os.path.isfile(template_name_or_path):
        return os.path.abspath(template_name_or_path)

    # 2. In search_dir
    if search_dir:
        cand = os.path.join(search_dir, template_name_or_path)
        if os.path.isfile(cand):
            return os.path.abspath(cand)

    # 3. In bundled templates dir
    bundled = os.path.join(TEMPLATES_DIR, template_name_or_path)
    if os.path.isfile(bundled):
        return os.path.abspath(bundled)

    # 4. Try adding .docx extension if missing
    if not template_name_or_path.lower().endswith(".docx"):
        return resolve_template_path(template_name_or_path + ".docx", search_dir)

    return None


def needs_numbered_section_template(tex_content: str) -> bool:
    """Return True if the LaTeX document has numbered sections that benefit from a Word template."""
    secnumdepth = 3
    for sm in re.finditer(r'\\setcounter\{secnumdepth\}\{\s*(-?\d+)\s*\}', tex_content):
        secnumdepth = int(sm.group(1))
    body = tex_content.split(r'\begin{document}', 1)[1] if r'\begin{document}' in tex_content else tex_content
    sec_levels = {'chapter': 0, 'section': 1, 'subsection': 2, 'subsubsection': 3}
    for m in re.finditer(r'\\(chapter|section|subsection|subsubsection)\s*(?:\[[^\]]*\])?\{', body):
        if sec_levels[m.group(1)] <= secnumdepth:
            return True
    return False


def select_smart_template(tex_content: str,
                          *,
                          lang: str = "english",
                          style: str = "general",
                          explicit_template: Optional[str] = "auto",
                          search_dir: Optional[str] = None) -> Optional[str]:
    """Choose the best Word template automatically when explicit_template == 'auto'.

    Behavior:
    - explicit_template == 'none' or None -> return None (no template).
    - explicit_template == <path/name> -> resolve explicitly.
    - explicit_template == 'auto':
      1. If style == 'ipho' -> prefer template_ipho_hebrew.docx (if present)
      2. If style == 'review' -> prefer template_review_{hebrew|english}.docx (if present)
      3. Else if document has numbered sections -> use template_{hebrew|english}.docx
      4. Else -> None (simple document without numbered sections).
    """
    if not explicit_template or explicit_template.lower() == "none":
        return None

    if explicit_template.lower() != "auto":
        return resolve_template_path(explicit_template, search_dir)

    is_rtl = lang.lower() in RTL_LANGUAGES
    lang_suffix = "hebrew" if is_rtl else "english"

    if style == "ipho":
        cand = resolve_template_path(f"template_ipho_{lang_suffix}.docx", search_dir)
        if cand:
            return cand
        cand = resolve_template_path("template_ipho_hebrew.docx", search_dir)
        if cand:
            return cand

    if style == "review":
        cand = resolve_template_path(f"template_review_{lang_suffix}.docx", search_dir)
        if cand:
            return cand

    # Declarative custom YAML style template
    if style not in ("general", "ipho", "review"):
        from ..custom_styles.yaml_loader import get_custom_style
        extra_dirs = [search_dir] if search_dir else None
        cspec = get_custom_style(style, extra_dirs=extra_dirs)
        if cspec and cspec.template:
            tpl_pattern = cspec.template
            candidates = []
            if "{lang}" in tpl_pattern:
                candidates.append(tpl_pattern.format(lang=lang_suffix))
            else:
                stem, ext = os.path.splitext(tpl_pattern)
                candidates.append(f"{stem}_{lang_suffix}{ext or '.docx'}")
                candidates.append(tpl_pattern)
            spec_dir = os.path.dirname(cspec.source_path) if cspec.source_path else None
            for cand_name in candidates:
                cand = resolve_template_path(cand_name, search_dir) or (
                    resolve_template_path(cand_name, spec_dir) if spec_dir else None
                )
                if cand:
                    return cand

    # General style: always apply template_{hebrew|english}.docx when available
    # (unnumbered sections still stay unnumbered via UNNUMMARKERX).
    cand = resolve_template_path(f"template_{lang_suffix}.docx", search_dir)
    if cand:
        return cand

    return None
