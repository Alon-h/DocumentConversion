"""
Pandoc invocation for LaTeX → Word conversion.
"""

import os
import re
import subprocess
import sys

from ...config import PANDOC_PATH


def convert_with_pandoc(tex_path, docx_path, resource_dir, bib_path=None,
                        csl_path=None, is_english_bib=False, template_path=None,
                        has_toc=False):
    """Run Pandoc to convert a preprocessed .tex file into a .docx.

    Args:
        tex_path: Path to the preprocessed .tex file.
        docx_path: Path for the output .docx file.
        resource_dir: Directory for resolving relative paths (images, etc.).
        bib_path: Optional path to a .bib bibliography file.
        csl_path: Optional CSL style name or path.
        is_english_bib: If True, force lang=en-US metadata for bibliography.
        template_path: Optional path to a Word reference template (.docx).
        has_toc: If True, generate a Word native Table of Contents.

    Returns:
        Actual path to the generated .docx file.
    """
    tmp_out = docx_path + f".tmp_{os.getpid()}.docx"
    cmd = [PANDOC_PATH, tex_path, "-o", tmp_out, "--mathml",
           f"--resource-path={resource_dir}"]

    # Table of Contents
    if has_toc:
        cmd.extend(["--toc"])

    # Smart Template vs. Static Numbering Toggle
    if template_path and os.path.exists(template_path):
        print(f"  Using reference template: {template_path}")
        cmd.extend([f"--reference-doc={template_path}"])
    else:
        # Fallback to static text numbering if no template is used
        cmd.extend(["--number-sections"])

    if is_english_bib:
        cmd.extend(["--metadata", "lang=en-US"])

    if bib_path:
        cmd.extend(["--citeproc", f"--bibliography={bib_path}"])
        cmd.extend(["--metadata", "link-citations=true"])

    if csl_path:
        cmd.extend([f"--csl={csl_path}"])

    result = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")

    # Smart CSL Fallback Logic
    if result.returncode != 0 and csl_path == "ieee" and "csl" in result.stderr.lower():
        print("  Warning: Pandoc native 'ieee' CSL not found. Downloading fallback...")
        import urllib.request
        fallback_csl = os.path.join(resource_dir, "ieee.csl")
        try:
            url = "https://raw.githubusercontent.com/citation-style-language/styles/master/ieee.csl"
            urllib.request.urlretrieve(url, fallback_csl)
            cmd[-1] = f"--csl={fallback_csl}"
            result = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")
        except Exception as e:
            print(f"  CSL Download failed: {e}. Citations will be unformatted.")
            cmd.pop()
            result = subprocess.run(cmd, capture_output=True, encoding="utf-8", errors="replace")

    if result.returncode != 0:
        if os.path.exists(tmp_out):
            try:
                os.unlink(tmp_out)
            except OSError:
                pass
        print("Pandoc error:")
        print(result.stderr)
        sys.exit(1)

    if result.stderr:
        warnings = [l for l in result.stderr.splitlines()
                    if "replacing image with description" not in l]
        if warnings:
            print("  Pandoc warnings:")
            print("  " + "\n  ".join(warnings))

    # Move temporary file to target path
    try:
        os.replace(tmp_out, docx_path)
    except PermissionError:
        print(f"  Warning: Output file '{docx_path}' is open or locked by another program.")
        alt_path = os.path.splitext(docx_path)[0] + "_new.docx"
        try:
            os.replace(tmp_out, alt_path)
            print(f"  Saved output to '{alt_path}' instead.")
            docx_path = alt_path
        except Exception:
            print(f"  Could not save to alternate file; output remains at '{tmp_out}'.")
            docx_path = tmp_out

    return docx_path
