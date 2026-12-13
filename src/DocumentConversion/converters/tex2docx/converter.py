"""
LaTeX -> Word (.docx) converter.

Orchestrates the full pipeline:
  1. Preprocess TeX (with language & style auto-detected BEFORE injecting markers)
  2. Smart template selection (auto-applies language/style template when needed)
  3. Pandoc conversion (--mathml, --citeproc, --toc, --reference-doc)
  4. DOCX OOXML patching (equations, SEQ/REF/PAGEREF fields, bidi/LTR safety,
     lxml text colors, margins, custom styles)
"""

import os
import re
import uuid
from typing import List, Optional

from ...config import RTL_LANGUAGES
from ...core.tools import check_pandoc
from ...core.templates import select_smart_template
from .preprocessor import preprocess_tex
from .pandoc import convert_with_pandoc
from .postprocessor import patch_docx


def _find_bib_file(raw_bib_name: str, search_dirs: List[str]) -> Optional[str]:
    clean_path = raw_bib_name.replace(r'\string"', '').replace('"', '').strip()
    if not clean_path.endswith('.bib'):
        clean_path += '.bib'
    if os.path.isabs(clean_path) and os.path.isfile(clean_path):
        return clean_path
    for d in search_dirs:
        if not d:
            continue
        cand = os.path.join(d, clean_path)
        if os.path.isfile(cand):
            return cand
        base_cand = os.path.join(d, os.path.basename(clean_path))
        if os.path.isfile(base_cand):
            return base_cand
    return None


def convert(input_tex_path, output_docx_path, *,
            lang="auto",
            style="auto",
            template_path="auto",
            no_tikz=False,
            tikz_format="png",
            tikz_dpi=300,
            extra_search_dirs: Optional[List[str]] = None,
            prefer_template_margins: bool = False,
            header_source: str = "auto",
            update_fields: bool = False,
            save_roundtrip_meta: bool = False):
    """Convert a .tex file to .docx.

    Args:
        input_tex_path: Path to the input .tex file.
        output_docx_path: Path for the output .docx file.
        lang: 'auto' (default), 'hebrew', 'english', etc.
        style: 'auto' (default), 'general', 'ipho', or 'review'.
        template_path: 'auto' (default), 'none'/None, or path/name of a Word template.
        no_tikz: If True, skip TikZ rendering.
        tikz_format: 'png' or 'svg' for TikZ images.
        tikz_dpi: Resolution for PNG TikZ rendering.
        extra_search_dirs: Additional directories to search for images/.bib files.
    """
    check_pandoc()

    out_dir = os.path.dirname(os.path.abspath(output_docx_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    tex_dir = os.path.dirname(os.path.abspath(input_tex_path))
    search_dirs = [tex_dir] + list(extra_search_dirs or []) + [out_dir, os.path.dirname(tex_dir)]

    # --- Preprocess TeX (detects language & style BEFORE any markers) ---
    content, text_color_spans, doc_margins, resolved_lang, resolved_style = preprocess_tex(
        input_tex_path,
        lang=lang,
        style=style,
        no_tikz=no_tikz,
        tikz_format=tikz_format,
        tikz_dpi=tikz_dpi,
        extra_search_dirs=extra_search_dirs,
    )

    apply_rtl = resolved_lang.lower() in RTL_LANGUAGES

    # Resolve Word template (smart auto-selection if template_path == 'auto')
    active_template = select_smart_template(
        content,
        lang=resolved_lang,
        style=resolved_style,
        explicit_template=template_path,
        search_dir=tex_dir,
    )
    if active_template:
        print(f"[ Template ] Selected: {os.path.basename(active_template)}")

    # Detect Table of Contents (placed inline via TOCMARKERX in postprocessor, NOT Pandoc --toc)
    has_toc = "TOCMARKERX" in content
    if has_toc:
        print("  Table of Contents detected (inline placement).")

    # --- Write unique temp file and run Pandoc ---
    tmp_tex = os.path.join(tex_dir, f"_tex2docx_tmp_{uuid.uuid4().hex[:8]}.tex")
    with open(tmp_tex, "w", encoding="utf-8") as f:
        f.write(content)

    try:
        print("[ Pandoc ]")

        # Detect bibliography
        bib_path = None
        csl_path = None
        is_english_bib = False

        bib_m = re.search(r'\\(?:bibliography|addbibresource)\{([^}]+)\}', content)
        if bib_m:
            if apply_rtl:
                pre_text = content[max(0, bib_m.start() - 250): bib_m.start()]
                if re.search(r'\\(?:selectlanguage|begin)\s*\{(?:english|american|british)\}',
                             pre_text, re.IGNORECASE):
                    is_english_bib = True
                elif re.search(r'\\text(?:english|american|british)\b', pre_text, re.IGNORECASE):
                    is_english_bib = True

            raw_path = bib_m.group(1).split(',')[0].strip()
            b_full = _find_bib_file(raw_path, search_dirs)

            if b_full:
                bib_path = b_full
                csl_path = "ieee"
                lang_status = "English" if is_english_bib else "Native"
                print(f"  Found bibliography ({lang_status} mode): {b_full}")
            else:
                print(f"  Warning: Bibliography file '{raw_path}' not found.")

        # Extract raw header/footer metadata for Olympiad styles (ipho / review) and fancyhdr
        from ...core.tex_utils import read_file_robustly
        from .headers import extract_latex_headers_footers
        raw_src, _ = read_file_robustly(input_tex_path)
        fancyhdr_spec = extract_latex_headers_footers(raw_src)

        header_meta = None
        if resolved_style == "ipho":
            from ...custom_styles.ipho.tex2docx import extract_ipho_header_metadata
            header_meta = extract_ipho_header_metadata(raw_src)
        elif resolved_style == "review":
            from ...custom_styles.review.tex2docx import _extract_review_metadata
            header_meta = _extract_review_metadata(raw_src, apply_rtl)

        actual_docx_path = convert_with_pandoc(
            tmp_tex, output_docx_path, tex_dir, bib_path, csl_path,
            is_english_bib, active_template, has_toc=False
        )

        # --- Patch the docx ---
        print("[ Patching ]")
        use_template_bool = bool(active_template)
        patch_docx(
            actual_docx_path,
            text_color_spans,
            apply_rtl,
            doc_margins,
            is_english_bib,
            use_template_bool,
            is_ipho=(resolved_style == "ipho"),
            doc_style=resolved_style,
            header_meta=header_meta,
            extra_style_dirs=[tex_dir] + list(extra_search_dirs or []),
            prefer_template_margins=prefer_template_margins,
            header_source=header_source,
            fancyhdr_spec=fancyhdr_spec,
        )

        if update_fields:
            print("[ Word COM ] Refreshing fields & TOC...")
            from ...core.word_com import refresh_docx_fields
            refresh_docx_fields(actual_docx_path, save_docx=True)

        if save_roundtrip_meta:
            from ...core.roundtrip_meta import extract_roundtrip_meta_from_tex, write_roundtrip_meta_to_docx
            rt_meta = extract_roundtrip_meta_from_tex(
                raw_src, lang=resolved_lang, style=resolved_style, header_meta=header_meta,
            )
            write_roundtrip_meta_to_docx(actual_docx_path, rt_meta)
            print("[ Metadata ] Saved opt-in round-trip sidecar (docProps/custom.xml).")

        print()
        print(f"Done! Saved to: {actual_docx_path}")
        return actual_docx_path

    finally:
        if os.path.exists(tmp_tex):
            os.unlink(tmp_tex)
