"""
LaTeX preprocessing pipeline before Pandoc conversion (and standalone TeX cleaning).

Split cleanly into two distinct stages:
1. `clean_standalone_tex(...)` — Produces clean, valid, compilable LaTeX with
   NO Pandoc marker tokens (used by `--to tex` / `export_standalone_tex`).
2. `preprocess_tex(...)` — Full Pandoc preparation pipeline: detects language &
   style BEFORE injecting any localized markers, expands physics macros, handles
   custom styles (IPhO / Olympiad Review), resolves relative widths, extracts
   colors, injects numbering/ref markers, compiles TikZ, and resolves image paths.
"""

import os
import re
from typing import Tuple, List, Dict, Optional

from ...config import RTL_LANGUAGES
from ...core.lang_detect import detect_tex_language, detect_style_from_text
from ...core.tex_utils import (
    read_file_robustly, flatten_latex, fix_lyx_macros, replace_lyx_symbols,
    fix_latex, extract_textcolor_spans, resolve_relative_widths, expand_physics_macros
)
from ...core.images import resolve_image_paths
from ...core.templates import extract_margins, calculate_text_width_pt
from ...core.numbering import resolve_numbering
from ...core.tikz import extract_and_render_tikz


def clean_standalone_tex(input_tex_path: str, *,
                         style: str = "auto",
                         extra_search_dirs: Optional[List[str]] = None) -> Tuple[str, str]:
    """Produce clean, flattened, compilable LaTeX without any Pandoc-only markers.

    Returns:
        (clean_tex_content, resolved_style)
    """
    tex_dir = os.path.dirname(os.path.abspath(input_tex_path))
    content, detected_enc = read_file_robustly(input_tex_path)
    print(f"[ Encoding ] Read as {detected_enc.upper()}")

    # Normalize inputenc to UTF-8
    content = re.sub(r'\\usepackage\[[^]]+]\{inputenc}', r'\\usepackage[utf8]{inputenc}', content)

    # Flatten \input and \include
    print("[ Flattener ] Assembling multi-file document...")
    content = flatten_latex(content, tex_dir)

    resolved_style = detect_style_from_text(content, style)

    # Fix LyX macros and symbols
    print("[ Macros ] Translating LyX definitions to standard LaTeX...")
    content = fix_lyx_macros(content)
    content = replace_lyx_symbols(content)

    # Disable problematic esint package
    content = re.sub(r'\\usepackage(?:\[[^\]]*\])?\{esint\}', r'% \\usepackage{esint}', content)
    if r'\oiint' in content and r'\providecommand{\oiint}' not in content and r'\begin{document}' in content:
        content = content.replace(
            r'\begin{document}',
            "\\providecommand{\\oiint}{\\oint\\mkern-13mu\\oint}\n\\begin{document}",
            1,
        )

    # Resolve image paths to portable local relative paths when available
    content = resolve_image_paths(
        content, tex_dir, prefer_relative=True, extra_search_dirs=extra_search_dirs
    )

    if resolved_style == "ipho":
        from ...custom_styles.ipho.lyx2tex import clean_ipho_lyx_exported_tex
        content = clean_ipho_lyx_exported_tex(content)

    return content, resolved_style


def preprocess_tex(input_tex_path: str, *,
                   lang: str = "auto",
                   style: str = "auto",
                   no_tikz: bool = False,
                   tikz_format: str = "png",
                   tikz_dpi: int = 300,
                   extra_search_dirs: Optional[List[str]] = None
                   ) -> Tuple[str, List[Tuple[str, str]], Dict[str, Optional[int]], str, str]:
    """Run the complete LaTeX preprocessing pipeline for Pandoc -> DOCX conversion.

    Language and style are detected BEFORE any localized markers are injected!

    Returns:
        (preprocessed_tex_content, text_color_spans, doc_margins, resolved_lang, resolved_style)
    """
    tex_dir = os.path.dirname(os.path.abspath(input_tex_path))

    content, detected_enc = read_file_robustly(input_tex_path)
    print(f"[ Encoding ] Read as {detected_enc.upper()}")

    # Normalize inputenc to UTF-8
    content = re.sub(r'\\usepackage\[[^]]+]\{inputenc}', r'\\usepackage[utf8]{inputenc}', content)

    # Flatten \input and \include BEFORE language/style detection
    print("[ Flattener ] Assembling multi-file document...")
    content = flatten_latex(content, tex_dir)

    # Detect language & style BEFORE injecting any localized strings or markers!
    resolved_lang = detect_tex_language(content) if (not lang or lang.lower() == "auto") else lang.lower()
    resolved_style = detect_style_from_text(content, style)
    apply_rtl = resolved_lang in RTL_LANGUAGES
    print(f"[ Detect ] Language={resolved_lang} ({'RTL' if apply_rtl else 'LTR'}), Style={resolved_style}")

    # Fix LyX macros and symbols
    print("[ Macros ] Translating LyX definitions & physics macros to standard LaTeX...")
    content = fix_lyx_macros(content)
    content = replace_lyx_symbols(content)
    content = expand_physics_macros(content)

    # Custom style preprocessing (IPhO / Olympiad Review / declarative YAML styles)
    if resolved_style == "ipho":
        print("[ Style ] IPhO Olympiad question style active.")
        from ...custom_styles.ipho.tex2docx import preprocess_ipho_tex
        content = preprocess_ipho_tex(content, resolved_lang)
    elif resolved_style == "review":
        print("[ Style ] Olympiad Review style active.")
        from ...custom_styles.review.tex2docx import preprocess_review_tex
        content = preprocess_review_tex(content, resolved_lang)
    elif resolved_style != "general":
        from ...custom_styles.yaml_loader import get_custom_style, preprocess_custom_style_tex
        extra_style_dirs = [tex_dir] + list(extra_search_dirs or [])
        cspec = get_custom_style(resolved_style, extra_dirs=extra_style_dirs)
        if cspec:
            print(f"[ Style ] Custom style '{resolved_style}' active.")
            content = preprocess_custom_style_tex(content, cspec, resolved_lang)

    # Extract margins for text width calculation
    doc_margins = extract_margins(content)
    if any(doc_margins.values()):
        print("[ Margins ] Custom geometry detected.")

    text_width_pt = calculate_text_width_pt(doc_margins)

    # Resolve relative widths
    content = resolve_relative_widths(content, text_width_pt)

    # Extract text colors
    content, text_color_spans = extract_textcolor_spans(content)
    if text_color_spans:
        print(f"[ Colors ] Found {len(text_color_spans)} \\textcolor span(s).")

    # Replace \tableofcontents with an inline TOCMARKERX so Word places the TOC at the
    # EXACT document position (e.g. AFTER \makereviewtitle), not at the very top of the file!
    content = re.sub(r'\\tableofcontents\b', '\n\nTOCMARKERX\n\n', content)

    # Numbering and cross-references
    print("[ Numbering ]")
    content = resolve_numbering(content, apply_rtl)

    # TikZ rendering
    if not no_tikz and "\\begin{tikzpicture}" in content:
        print("[ TikZ ]")
        content = extract_and_render_tikz(content, tex_dir, tikz_format, tikz_dpi)
    elif "\\begin{tikzpicture}" in content and no_tikz:
        print("[ TikZ ] skipped (--no-tikz)")
        content = re.sub(r"\\begin\{tikzpicture}.*?\\end\{tikzpicture}", "", content, flags=re.DOTALL)

    # Resolve image paths (absolute paths for Pandoc)
    content = resolve_image_paths(
        content, tex_dir, prefer_relative=False, extra_search_dirs=extra_search_dirs
    )

    # Fix non-standard LaTeX commands for Pandoc
    content = fix_latex(content)

    return content, text_color_spans, doc_margins, resolved_lang, resolved_style


def export_standalone_tex(input_tex_or_lyx_path: str,
                          output_tex_path: str,
                          *,
                          lang: str = "auto",
                          style: str = "auto",
                          no_tikz: bool = False) -> str:
    """Clean/flatten a .tex or .lyx file and save as a clean, compilable standalone .tex.

    Never injects Pandoc-only marker tokens (EQMARKER, CAPMARKER, REFMARKER, etc.).
    """
    ext = os.path.splitext(input_tex_or_lyx_path)[1].lower()
    temp_tex = None

    try:
        if ext == ".lyx":
            from ...converters.lyx2tex.converter import convert as lyx2tex_convert
            temp_tex = os.path.splitext(input_tex_or_lyx_path)[0] + "_lyx_temp.tex"
            lyx2tex_convert(input_tex_or_lyx_path, temp_tex, style=style)
            source_tex = temp_tex
        else:
            source_tex = input_tex_or_lyx_path

        content, _ = clean_standalone_tex(source_tex, style=style)

        out_dir = os.path.dirname(os.path.abspath(output_tex_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(output_tex_path, "w", encoding="utf-8") as f:
            f.write(content)

        print(f"[ Preprocessor ] Standalone TeX saved to: {output_tex_path}")
        return output_tex_path

    finally:
        if temp_tex and os.path.exists(temp_tex):
            os.unlink(temp_tex)
