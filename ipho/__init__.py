"""
IPhO style extensions for DocumentConversion.
"""

from .styles import (
    COLOR_IPHO_BLUE, COLOR_QBOX_BG, COLOR_UNASSIGNED_RED,
    LYX_MODULE_NAME, LATEX_PACKAGE_NAME
)
from .tex2docx import preprocess_ipho_tex, patch_ipho_docx_xml
from .docx2tex import postprocess_ipho_tex_from_docx
from .lyx2tex import clean_ipho_lyx_exported_tex
from .tex2lyx import postprocess_ipho_lyx
