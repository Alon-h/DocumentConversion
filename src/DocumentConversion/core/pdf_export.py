"""
PDF compilation and export helpers for `.tex`, `.lyx`, `.md`, and `.docx`.

- `.tex` -> PDF via XeLaTeX (fallback LuaLaTeX/pdfLaTeX) with clean aux cleanup
- `.docx` -> PDF via Microsoft Word COM (`export_docx_to_pdf`)
- `.lyx` / `.md` -> clean intermediate `.tex` -> XeLaTeX PDF
"""

import os
import shutil
import subprocess
import tempfile
import uuid

from ..config import STYLES_DIR
from .word_com import export_docx_to_pdf


_AUX_EXTS = (".aux", ".log", ".out", ".toc", ".lof", ".lot", ".fls", ".fdb_latexmk", ".synctex.gz")


def _find_xelatex_first() -> str:
    for name in ("xelatex", "lualatex", "pdflatex"):
        p = shutil.which(name)
        if p:
            return p
    raise RuntimeError("No LaTeX engine (xelatex / lualatex / pdflatex) found on PATH.")


def compile_tex_to_pdf(tex_path: str,
                       pdf_output_path: str,
                       passes: int = 2,
                       timeout: int = 180) -> str:
    """Compile a `.tex` file to PDF cleanly, removing newly created build artifacts."""
    abs_tex = os.path.abspath(tex_path)
    if not os.path.isfile(abs_tex):
        raise FileNotFoundError(f"TeX file not found: {abs_tex}")

    abs_pdf = os.path.abspath(pdf_output_path)
    out_dir = os.path.dirname(abs_pdf)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    engine = _find_xelatex_first()
    tex_dir = os.path.dirname(abs_tex)
    tex_name = os.path.basename(abs_tex)
    stem = os.path.splitext(tex_name)[0]

    env = os.environ.copy()
    sep = ";" if os.name == "nt" else ":"
    existing = env.get("TEXINPUTS", "")
    env["TEXINPUTS"] = f".{sep}{tex_dir}{sep}{STYLES_DIR}{sep}{existing}{sep}"

    pre_existing_aux = {
        ext: os.path.exists(os.path.join(tex_dir, stem + ext))
        for ext in _AUX_EXTS
    }
    produced_pdf_in_tex_dir = os.path.join(tex_dir, stem + ".pdf")
    keep_tex_dir_pdf = os.path.abspath(produced_pdf_in_tex_dir) == abs_pdf

    try:
        res = None
        for _ in range(max(1, passes)):
            res = subprocess.run(
                [engine, "-interaction=nonstopmode", "-halt-on-error", tex_name],
                cwd=tex_dir,
                env=env,
                capture_output=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout,
            )
            if res.returncode != 0:
                log_p = os.path.join(tex_dir, stem + ".log")
                errs = []
                if os.path.isfile(log_p):
                    with open(log_p, encoding="utf-8", errors="replace") as f:
                        errs = [l.strip() for l in f if l.startswith("!")]
                first_err = errs[0] if errs else (res.stderr or res.stdout or "").strip()[-300:]
                raise RuntimeError(f"LaTeX PDF compilation failed ({os.path.basename(engine)}): {first_err}")

        if not os.path.isfile(produced_pdf_in_tex_dir):
            raise RuntimeError(f"LaTeX completed without producing expected PDF: {produced_pdf_in_tex_dir}")

        if not keep_tex_dir_pdf:
            shutil.move(produced_pdf_in_tex_dir, abs_pdf)

        return abs_pdf
    finally:
        for ext, existed in pre_existing_aux.items():
            if not existed:
                cand = os.path.join(tex_dir, stem + ext)
                if os.path.isfile(cand):
                    try:
                        os.unlink(cand)
                    except OSError:
                        pass


def convert_to_pdf(input_path: str,
                   pdf_output_path: str,
                   *,
                   lang: str = "auto",
                   style: str = "auto",
                   preamble_path=None,
                   update_fields: bool = True) -> str:
    """Export `.tex`, `.docx`, `.lyx`, or `.md` directly to `.pdf`."""
    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".tex":
        return compile_tex_to_pdf(input_path, pdf_output_path)

    if ext == ".docx":
        export_docx_to_pdf(input_path, pdf_output_path, update_fields=update_fields)
        return os.path.abspath(pdf_output_path)

    uid = uuid.uuid4().hex[:8]
    in_dir = os.path.dirname(os.path.abspath(input_path))
    tmp_tex = os.path.join(in_dir, f"_dc_pdf_{uid}.tex")
    try:
        if ext == ".lyx":
            from ..converters.lyx2tex.converter import convert as lyx2tex_convert
            lyx2tex_convert(input_path, tmp_tex, style=style)
        elif ext in (".md", ".markdown"):
            from ..converters.md2tex.converter import convert as md2tex_convert
            md2tex_convert(input_path, tmp_tex, lang=lang, style=style, preamble_path=preamble_path)
        else:
            raise ValueError(f"Unsupported input format for PDF export: '{ext}'")
        return compile_tex_to_pdf(tmp_tex, pdf_output_path)
    finally:
        if os.path.exists(tmp_tex):
            try:
                os.unlink(tmp_tex)
            except OSError:
                pass
