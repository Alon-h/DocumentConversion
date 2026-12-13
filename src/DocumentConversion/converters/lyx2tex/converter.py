"""
LyX -> LaTeX converter.

Exports a .lyx file to .tex using LyX's command-line export, then applies
cleanup fixes (macro translation, symbol normalization, local image path remapping,
esint disable, and style-specific fixes) to produce a clean, compilable .tex file.
"""

import os
import re
import subprocess
import sys

from ...config import LYX_EXPORT_FORMATS, LYX_PATH
from ...core.tools import check_lyx
from ...core.lang_detect import detect_style_from_text
from ...core.tex_utils import (
    read_file_robustly, flatten_latex, fix_lyx_macros, replace_lyx_symbols,
)
from ...core.images import resolve_image_paths


def lyx_to_tex(lyx_path):
    """Export a .lyx file to .tex, trying several format names."""
    result = None
    for fmt in LYX_EXPORT_FORMATS:
        result = subprocess.run(
            [LYX_PATH, "--export", fmt, lyx_path],
            capture_output=True, encoding="utf-8", errors="replace"
        )
        if result.returncode == 0:
            tex_path = os.path.splitext(lyx_path)[0] + ".tex"
            if os.path.isfile(tex_path):
                print(f"  LyX exported using format '{fmt}'.")
                return tex_path
    print("Error: Could not export from LyX. Tried:", ", ".join(LYX_EXPORT_FORMATS))
    if result:
        print("Last LyX output:", result.stderr)
    print("Tip: export manually via File -> Export -> LaTeX (XeLaTeX).")
    sys.exit(1)


def _enforce_hebrew_settings_load_order(tex: str) -> str:
    """Ensure \\usepackage{hebrew_settings} loads AFTER geometry, xcolor, titlesec,
    fancyhdr, array, colortbl, ipho_olympiad_style, and olympiad_review (per v1.2 spec).
    """
    if r"\begin{document}" not in tex or "hebrew_settings" not in tex:
        return tex

    preamble, body = tex.split(r"\begin{document}", 1)
    hs_pat = re.compile(r"^[ \t]*\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}[ \t]*\r?\n?", re.MULTILINE)
    m = hs_pat.search(preamble)
    if not m:
        return tex

    hs_line = m.group(0).strip()
    preamble_without = hs_pat.sub("", preamble)

    # Place hebrew_settings at the VERY END of preamble (after geometry, xcolor, titlesec,
    # array, colortbl, ipho_olympiad_style, olympiad_review, AND hyperref!)
    preamble_fixed = preamble_without.rstrip() + "\n" + hs_line + "\n"
    return preamble_fixed + r"\begin{document}" + body


def convert(input_lyx_path, output_tex_path=None, *, style="auto", cleanup=True):
    """Convert a .lyx file to a clean, compilable .tex file.

    Args:
        input_lyx_path: Path to the input .lyx file.
        output_tex_path: Path for the output .tex file. If None, uses same name with .tex.
        style: Document style ('auto', 'general', 'ipho', 'review').
        cleanup: If True (default), apply all LyX-specific fixes.

    Returns:
        Path to the output .tex file.
    """
    check_lyx()

    print("[ LyX export ]")
    raw_tex_path = lyx_to_tex(input_lyx_path)

    if output_tex_path is None:
        output_tex_path = raw_tex_path

    content, detected_enc = read_file_robustly(raw_tex_path)
    print(f"[ Encoding ] Read as {detected_enc.upper()}")

    lyx_dir = os.path.dirname(os.path.abspath(input_lyx_path))
    out_dir = os.path.dirname(os.path.abspath(output_tex_path)) or lyx_dir
    os.makedirs(out_dir, exist_ok=True)

    resolved_style = detect_style_from_text(content, style)

    if cleanup:
        # Normalize inputenc
        content = re.sub(r'\\usepackage\[[^]]+]\{inputenc}',
                         r'\\usepackage[utf8]{inputenc}', content)

        # Flatten \input/\include
        print("[ Flattener ] Assembling multi-file document...")
        content = flatten_latex(content, lyx_dir)

        # Fix LyX macros
        print("[ Macros ] Translating LyX definitions to standard LaTeX...")
        content = fix_lyx_macros(content)

        # Replace LyX-specific symbols (also cleans image and include path quotes)
        content = replace_lyx_symbols(content)

        # Without fontspec/hebrew_settings (T1 fontenc under XeLaTeX), literal U+00B0 (°) renders as ř
        if r"\begin{document}" in content:
            pre, bdy = content.split(r"\begin{document}", 1)
            if r"\usepackage{fontspec}" not in pre and r"\usepackage{hebrew_settings}" not in pre:
                bdy = bdy.replace("°", r"\ensuremath{^\circ}")
                content = pre + r"\begin{document}" + bdy

        # Remap stale external image paths (e.g. hardcoded OneDrive paths) to local copies
        content = resolve_image_paths(
            content, out_dir, prefer_relative=True, extra_search_dirs=[lyx_dir]
        )

        # Disable problematic esint package to ensure clean XeLaTeX compilation
        content = re.sub(r'\\usepackage(?:\[[^\]]*\])?\{esint\}', r'% \\usepackage{esint}', content)
        if r'\oiint' in content and r'\providecommand{\oiint}' not in content and r'\begin{document}' in content:
            content = content.replace(
                r'\begin{document}',
                "\\providecommand{\\oiint}{\\oint\\mkern-13mu\\oint}\n\\begin{document}",
                1,
            )

        # Clean IPhO styling if detected
        if resolved_style == "ipho":
            from ...custom_styles.ipho.lyx2tex import clean_ipho_lyx_exported_tex
            content = clean_ipho_lyx_exported_tex(content)

        # Enforce hebrew_settings.sty v1.2 late load order
        content = _enforce_hebrew_settings_load_order(content)

    # Write output
    if os.path.abspath(output_tex_path) != os.path.abspath(raw_tex_path):
        with open(output_tex_path, "w", encoding="utf-8") as f:
            f.write(content)
        if os.path.exists(raw_tex_path):
            os.unlink(raw_tex_path)
    else:
        with open(output_tex_path, "w", encoding="utf-8") as f:
            f.write(content)

    print(f"[ lyx2tex ] Done! Output: {output_tex_path}")
    return output_tex_path
