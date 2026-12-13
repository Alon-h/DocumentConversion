"""
Common utilities shared across DocumentConversion converters.
"""

from .tools import (
    check_pandoc, check_lyx, find_latex,
    find_pdf_to_png, find_pdf_to_svg, pdf_to_png, pdf_to_svg
)
from .tex_utils import (
    read_file_robustly, flatten_latex, fix_lyx_macros, replace_lyx_symbols,
    sanitize_pandoc_unsupported_math, fix_latex, extract_textcolor_spans,
    resolve_relative_widths, resolve_image_paths, extract_margins, get_twips,
    extract_balanced_group, parse_latex_command_args, replace_latex_command,
    transform_math_only, expand_physics_macros,
)
from .docx_utils import (
    parse_xml, serialize_xml, get_max_existing_bookmark_id,
    make_ltr_rpr, get_para_text, read_docx_xml, rewrite_docx
)
from .bidi import (
    is_rtl_language, contains_rtl_chars,
    add_bidi_to_paragraphs, add_rtl_to_runs, strip_stray_bidi_for_ltr
)
from .lang_detect import (
    detect_tex_language, detect_lyx_language, detect_docx_language,
    detect_language, detect_style_from_text, detect_docx_style, detect_style
)
from .numbering import resolve_numbering
from .tikz import extract_and_render_tikz
from .images import find_image_candidate, extract_docx_images
from .templates import (
    resolve_template_path, calculate_text_width_pt,
    needs_numbered_section_template, select_smart_template
)
