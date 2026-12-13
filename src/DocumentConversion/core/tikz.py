"""
TikZ diagram extraction and rendering.

Extracts tikzpicture environments from LaTeX, compiles each as a standalone
document, and converts the resulting PDF to PNG or SVG.
"""

import os
import re
import shutil
import subprocess
import tempfile

from .tools import find_latex, find_pdf_to_png, find_pdf_to_svg, pdf_to_png, pdf_to_svg


def extract_and_render_tikz(tex, tex_dir, fmt="png", dpi=300, output_dir=None):
    r"""Render each tikzpicture environment to PNG or SVG and replace with \includegraphics.

    PNG is the default because Word renders PNGs consistently across all versions.
    SVG is available but Word's SVG import quality varies.

    Tool priority:
      PNG (default): pdftoppm (Poppler) -> gswin64c/gs (Ghostscript)
      SVG (optional): pdftocairo (Poppler) -> dvisvgm (bundled with MiKTeX/TeXLive)

    Args:
        tex: The LaTeX source string.
        tex_dir: Directory containing the .tex file.
        fmt: Output format — 'png' or 'svg'.
        dpi: Resolution for PNG rendering.

    Returns:
        Modified LaTeX string with tikzpicture replaced by \\includegraphics.
    """
    latex_path = find_latex()
    if not latex_path:
        print("  Warning: pdflatex/xelatex not found on PATH — TikZ pictures skipped.")
        print("  Install MiKTeX (https://miktex.org) and add to PATH.")
        return re.sub(r'\\begin\{tikzpicture\}.*?\\end\{tikzpicture\}', '', tex, flags=re.DOTALL)

    latex_cmd = os.path.basename(latex_path).replace(".exe", "")

    png_tool, png_tool_path = find_pdf_to_png()
    svg_tool, svg_tool_path = find_pdf_to_svg()

    # Gather TikZ-relevant packages, libraries, colors, and settings from the preamble
    preamble = tex.split(r'\begin{document}', 1)[0] if r'\begin{document}' in tex else tex
    preamble_pkgs = re.findall(r'\\usepackage(?:\[[^\]]*\])?\{[^}]+\}', preamble)
    extra_lines = [
        p for p in preamble_pkgs
        if any(kw in p for kw in ['tikz', 'pgf', 'amsmath', 'amssymb', 'xcolor', 'siunitx', 'bm', 'physics_macros'])
    ]
    # If olympiad_review is loaded, carry over its TikZ libraries and named colors
    if 'olympiad_review' in preamble:
        extra_lines.append(r'\usepackage{xcolor}')
        extra_lines.append(r'\usetikzlibrary{arrows.meta, patterns, calc}')
        extra_lines.extend([
            r'\definecolor{iphoblue}{RGB}{0, 75, 135}',
            r'\definecolor{myblue}{RGB}{29, 78, 216}',
            r'\definecolor{mylightblue}{RGB}{235, 243, 255}',
            r'\definecolor{mygreen}{RGB}{5, 120, 85}',
            r'\definecolor{mylightgreen}{RGB}{236, 250, 244}',
            r'\definecolor{myred}{RGB}{210, 35, 35}',
            r'\definecolor{mylightred}{RGB}{254, 238, 238}',
            r'\definecolor{mypurple}{RGB}{107, 33, 168}',
            r'\definecolor{mylightpurple}{RGB}{247, 240, 255}',
            r'\definecolor{mygray}{RGB}{90, 102, 120}',
            r'\definecolor{mydark}{RGB}{20, 30, 48}',
        ])
    extra_lines.extend(re.findall(r'\\usetikzlibrary\{[^}]+\}', preamble))
    extra_lines.extend(re.findall(r'\\definecolor\{[^}]+\}\{[^}]+\}\{[^}]+\}', preamble))
    extra_lines.extend(re.findall(r'\\pgfplotsset\{[^}]+\}', preamble))
    extra_pkgs = "\n".join(dict.fromkeys(extra_lines))

    # Prefer xelatex when TikZ diagram contains Hebrew/non-ASCII labels
    xelatex_path = shutil.which("xelatex")

    tikz_index = [0]

    def render_one(m):
        full_tikz_env = m.group(1)
        idx = tikz_index[0]
        tikz_index[0] += 1

        has_heb = bool(re.search(r'[\u0590-\u05FF]', full_tikz_env))
        diagram_pkgs = extra_pkgs
        cmd_to_use = latex_cmd
        if has_heb and xelatex_path:
            cmd_to_use = os.path.basename(xelatex_path).replace(".exe", "")
            diagram_pkgs += (
                "\n\\usepackage{polyglossia}\n"
                "\\setdefaultlanguage{hebrew}\n"
                "\\setotherlanguage{english}\n"
                "\\usepackage{fontspec}\n"
                "\\setmainfont{David CLM}[Script=Hebrew]\n"
                "\\newfontfamily\\hebrewfont{David CLM}[Script=Hebrew]\n"
                "\\newfontfamily\\englishfont{David CLM}\n"
            )
            # Also provide \en{} helper in case TikZ labels use \en{...}
            diagram_pkgs += "\\providecommand{\\en}[1]{\\textenglish{#1}}\n"

        standalone = (
            f"\\documentclass[tikz,border=4pt]{{standalone}}\n"
            f"{diagram_pkgs}\n"
            f"\\begin{{document}}\n"
            f"{full_tikz_env}\n"
            f"\\end{{document}}\n"
        )

        with tempfile.TemporaryDirectory() as tmp:
            tex_path = os.path.join(tmp, "tikz.tex")
            with open(tex_path, "w", encoding="utf-8") as f:
                f.write(standalone)

            from ..config import STYLES_DIR
            env = os.environ.copy()
            sep = ";" if os.name == "nt" else ":"
            existing_texinputs = env.get("TEXINPUTS", "")
            env["TEXINPUTS"] = f".{sep}{tex_dir}{sep}{STYLES_DIR}{sep}{existing_texinputs}{sep}"

            subprocess.run(
                [cmd_to_use, "-interaction=nonstopmode", "tikz.tex"],
                cwd=tmp, capture_output=True, encoding="utf-8", errors="replace", env=env
            )

            pdf_path = os.path.join(tmp, "tikz.pdf")
            if not os.path.exists(pdf_path):
                log_path = os.path.join(tmp, "tikz.log")
                errors = ""
                if os.path.exists(log_path):
                    with open(log_path) as lf:
                        errors = "".join(l for l in lf if l.startswith("!"))
                print(f"  Warning: TikZ picture {idx} failed to compile.")
                if errors:
                    print(f"  LaTeX errors: {errors[:200]}")
                return ""

            current_fmt = fmt

            # --- PNG path (default) ---
            if current_fmt == "png":
                if not png_tool:
                    print(f"  Note: No PNG tool found, trying SVG fallback for TikZ {idx}.")
                    current_fmt = "svg"
                else:
                    png_base = os.path.join(tmp, f"_tikz_generated_{idx}")
                    tmp_png = pdf_to_png(png_tool, png_tool_path, pdf_path, png_base, dpi)
                    if tmp_png:
                        target_dir = output_dir or tex_dir
                        os.makedirs(target_dir, exist_ok=True)
                        final_png = os.path.join(target_dir, os.path.basename(tmp_png))
                        shutil.copy(tmp_png, final_png)
                        print(f"  Rendered TikZ {idx} to PNG ({png_tool}) at {dpi} DPI.")
                        return f"\\includegraphics{{{final_png.replace(chr(92), '/')}}}"
                    else:
                        print(f"  Warning: TikZ {idx} PNG conversion failed, trying SVG fallback.")
                        current_fmt = "svg"

            # --- SVG path (explicit request or fallback) ---
            if current_fmt == "svg":
                if not svg_tool:
                    print(f"  Warning: No SVG tool found (pdftocairo/dvisvgm) — TikZ {idx} skipped.")
                    print("  Install Poppler (pdftocairo) or ensure dvisvgm is on PATH.")
                    return ""
                svg_filename = f"_tikz_generated_{idx}.svg"
                tmp_svg = os.path.join(tmp, svg_filename)
                target_dir = output_dir or tex_dir
                os.makedirs(target_dir, exist_ok=True)
                final_svg = os.path.join(target_dir, svg_filename)
                if pdf_to_svg(svg_tool, svg_tool_path, pdf_path, tmp_svg):
                    shutil.copy(tmp_svg, final_svg)
                    print(f"  Rendered TikZ {idx} to SVG ({svg_tool}).")
                    return f"\\includegraphics{{{final_svg.replace(chr(92), '/')}}}"
                else:
                    print(f"  Warning: TikZ {idx} SVG conversion failed ({svg_tool}).")
                    return ""

        return ""

    return re.sub(r'(\\begin\{tikzpicture\}.*?\\end\{tikzpicture\})', render_one, tex, flags=re.DOTALL)
