"""
External tool detection and invocation helpers.

Provides functions to find and validate external tools (Pandoc, LyX, LaTeX,
Poppler, Ghostscript) and to invoke PDF-to-image converters.
"""

import os
import shutil
import subprocess
import sys

from ..config import LYX_PATH, PANDOC_PATH


# ---------------------------------------------------------------------------
# Tool availability checks
# ---------------------------------------------------------------------------

def check_pandoc():
    """Exit with an error if Pandoc is not installed or not on PATH."""
    is_available = shutil.which(PANDOC_PATH) is not None
    if not is_available and os.path.isabs(PANDOC_PATH):
        try:
            is_available = os.path.isfile(PANDOC_PATH)
        except Exception:
            is_available = False
    if not is_available:
        print("Error: pandoc is not installed or not on PATH.")
        print("Install it from https://pandoc.org")
        sys.exit(1)


def check_lyx():
    """Exit with an error if LyX is not installed or not on PATH."""
    if shutil.which(LYX_PATH) is None:
        print("Error: LyX is not installed or not on PATH.")
        print("Install it from https://www.lyx.org")
        sys.exit(1)


def find_latex():
    """Return the path to pdflatex, xelatex, or lualatex (first found), or None."""
    for name in ("pdflatex", "xelatex", "lualatex"):
        p = shutil.which(name)
        if p:
            return p
    return None


def find_pdf_to_png():
    """Return (tool_name, tool_path) for the first available PNG converter.

    Searches for pdftoppm (Poppler), then gswin64c/gs (Ghostscript).
    Returns (None, None) if neither is found.
    """
    for name in ("pdftoppm",):
        p = shutil.which(name)
        if p:
            return name, p
    for name in ("gswin64c", "gs"):
        p = shutil.which(name)
        if p:
            return name, p
    return None, None


def find_pdf_to_svg():
    """Return (tool_name, tool_path) for the first available SVG converter.

    Searches for pdftocairo (Poppler), then dvisvgm.
    Returns (None, None) if neither is found.
    """
    for name in ("pdftocairo",):
        p = shutil.which(name)
        if p:
            return name, p
    for name in ("dvisvgm",):
        p = shutil.which(name)
        if p:
            return name, p
    return None, None


def pdf_to_png(tool_name, tool_path, pdf_path, png_output_base, dpi=300):
    """Convert a PDF to PNG using the specified tool.

    Args:
        tool_name: 'pdftoppm' or 'gswin64c'/'gs'
        tool_path: Full path to the tool executable
        pdf_path: Path to the input PDF
        png_output_base: Output base path (without extension)
        dpi: Resolution for rendering

    Returns:
        Path to the generated PNG file, or None on failure.
    """
    if tool_name == "pdftoppm":
        subprocess.run(
            [tool_path, "-png", "-r", str(dpi), "-singlefile",
             pdf_path, png_output_base],
            capture_output=True
        )
        out = png_output_base + ".png"
        return out if os.path.exists(out) else None

    elif tool_name in ("gswin64c", "gs"):
        out = png_output_base + ".png"
        subprocess.run(
            [tool_path, "-sDEVICE=png16m", f"-r{dpi}",
             "-dBATCH", "-dNOPAUSE", "-dSAFER",
             f"-sOutputFile={out}", pdf_path],
            capture_output=True
        )
        return out if os.path.exists(out) else None

    return None


def pdf_to_svg(tool_name, tool_path, pdf_path, svg_output_path):
    """Convert a PDF to SVG using the specified tool.

    Args:
        tool_name: 'pdftocairo' or 'dvisvgm'
        tool_path: Full path to the tool executable
        pdf_path: Path to the input PDF
        svg_output_path: Path for the output SVG file

    Returns:
        True on success, False on failure.
    """
    if tool_name == "pdftocairo":
        result = subprocess.run(
            [tool_path, "-svg", pdf_path, svg_output_path],
            capture_output=True
        )
    elif tool_name == "dvisvgm":
        result = subprocess.run(
            [tool_path, "--pdf", f"--output={svg_output_path}", pdf_path],
            capture_output=True
        )
    else:
        return False

    return result.returncode == 0 and os.path.exists(svg_output_path)
