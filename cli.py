#!/usr/bin/env python3
"""
DocumentTranslator — Master CLI for four-way conversion between LaTeX, LyX, Word, and Markdown.

Usage:
    python -m DocumentConversion input_file --to {tex,lyx,docx,md} [options]

Routing (via canonical LaTeX hub):
    .tex  -> tex    standalone clean/flattened LaTeX (no Pandoc markers)
    .tex  -> docx   tex2docx converter
    .tex  -> lyx    tex2lyx converter
    .tex  -> md     tex2md converter
    .lyx  -> tex    lyx2tex converter
    .lyx  -> docx   lyx2tex -> tex2docx  (chained)
    .lyx  -> md     lyx2tex -> tex2md    (chained)
    .docx -> tex    docx2tex converter
    .docx -> lyx    docx2tex -> tex2lyx  (chained)
    .docx -> md     docx2tex -> tex2md   (chained)
    .md   -> tex    md2tex converter
    .md   -> docx   md2tex -> tex2docx   (chained)
    .md   -> lyx    md2tex -> tex2lyx    (chained)
"""

import argparse
import os
import sys
import uuid

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def main():
    parser = argparse.ArgumentParser(
        prog="DocumentTranslator",
        description="Four-way conversion between LaTeX, LyX, Word (DOCX), and Markdown.",
    )
    parser.add_argument("input", help="Input file (.tex, .lyx, .docx, or .md)")
    parser.add_argument("--to", required=True, choices=["tex", "lyx", "docx", "md", "markdown"],
                        help="Target format")
    parser.add_argument("-o", "--output",
                        help="Output file path (default: same name, new extension)")
    parser.add_argument("--lang", default="auto",
                        help="Document language (default: auto). Use 'hebrew' or 'english' to override.")
    parser.add_argument("--style", default="auto", choices=["auto", "general", "ipho", "review"],
                        help="Document style (default: auto). Supports general, ipho, review.")
    parser.add_argument("--template", default="auto",
                        help="Word template: 'auto' (default, uses template when needed), 'none', or path/name.")
    parser.add_argument("--preamble", default=None,
                        help="Path to custom preamble .tex file (used for docx->tex).")
    parser.add_argument("--no-tikz", action="store_true",
                        help="Skip TikZ rendering")
    parser.add_argument("--tikz-format", choices=["png", "svg"], default="png",
                        help="Format for TikZ images (default: png)")
    parser.add_argument("--tikz-dpi", type=int, default=300,
                        help="Resolution for PNG TikZ rendering (default: 300)")

    args = parser.parse_args()

    # --- Validate input ---
    input_path = args.input
    if not os.path.isfile(input_path):
        print(f"Error: file not found: {input_path}")
        sys.exit(1)

    ext = os.path.splitext(input_path)[1].lower()
    target = args.to.lower()
    if target == "markdown":
        target = "md"

    if ext not in (".tex", ".lyx", ".docx", ".md", ".markdown"):
        print(f"Error: unsupported input format '{ext}'. Must be .tex, .lyx, .docx, or .md.")
        sys.exit(1)

    source_fmt = "md" if ext in (".md", ".markdown") else ext.lstrip(".")
    if source_fmt == target and source_fmt != "tex":
        print(f"Error: input is already .{target}. Nothing to convert.")
        sys.exit(1)

    # --- Determine output path ---
    output_path = args.output or os.path.splitext(input_path)[0] + (
        "_clean.tex" if source_fmt == target else f".{target}"
    )

    if os.path.abspath(input_path) == os.path.abspath(output_path):
        print(f"Error: output path cannot be the same as input path when target is {target}.")
        sys.exit(1)

    # --- Auto-detect language & style once at entry ---
    from .common.lang_detect import detect_language, detect_style
    from .config import RTL_LANGUAGES

    resolved_lang = detect_language(input_path, args.lang)
    resolved_style = detect_style(input_path, args.style)
    apply_rtl = resolved_lang.lower() in RTL_LANGUAGES

    # Validate explicit template path if given (not 'auto' or 'none')
    template_arg = args.template
    if template_arg and template_arg.lower() not in ("auto", "none"):
        from .common.templates import resolve_template_path
        resolved_t = resolve_template_path(template_arg, os.path.dirname(os.path.abspath(input_path)))
        if not resolved_t:
            print(f"Error: template '{template_arg}' not found.")
            sys.exit(1)
        template_arg = resolved_t

    # --- Print header ---
    print("DocumentTranslator v0.3.0")
    print(f"  Input    : {input_path} (.{source_fmt})")
    print(f"  Output   : {output_path} (.{target})")
    lang_note = " (auto)" if args.lang.lower() == "auto" else ""
    style_note = " (auto)" if args.style.lower() == "auto" else ""
    print(f"  Language : {resolved_lang}{lang_note} ({'RTL' if apply_rtl else 'LTR'})")
    print(f"  Style    : {resolved_style}{style_note}")
    if template_arg and template_arg.lower() not in ("auto", "none"):
        print(f"  Template : {template_arg}")
    elif template_arg:
        print(f"  Template : {template_arg}")
    print()

    # --- Route to the correct converter(s) ---
    uid = uuid.uuid4().hex[:8]
    input_dir = os.path.dirname(os.path.abspath(input_path))
    out_dir = os.path.dirname(os.path.abspath(output_path)) or input_dir

    if source_fmt == "tex" and target == "tex":
        from .tex2docx.preprocessor import export_standalone_tex
        export_standalone_tex(input_path, output_path,
                              lang=resolved_lang, style=resolved_style,
                              no_tikz=args.no_tikz)

    elif source_fmt == "tex" and target == "docx":
        from .tex2docx.converter import convert as tex2docx_convert
        tex2docx_convert(input_path, output_path,
                         lang=resolved_lang, style=resolved_style,
                         template_path=template_arg,
                         no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                         tikz_dpi=args.tikz_dpi)

    elif source_fmt == "lyx" and target == "tex":
        from .lyx2tex.converter import convert as lyx2tex_convert
        lyx2tex_convert(input_path, output_path, style=resolved_style)

    elif source_fmt == "lyx" and target == "docx":
        from .lyx2tex.converter import convert as lyx2tex_convert
        from .tex2docx.converter import convert as tex2docx_convert

        intermediate_tex = os.path.join(input_dir, f"_dc_tmp_{uid}.tex")
        try:
            lyx2tex_convert(input_path, intermediate_tex, style=resolved_style)
            tex2docx_convert(intermediate_tex, output_path,
                             lang=resolved_lang, style=resolved_style,
                             template_path=template_arg,
                             no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                             tikz_dpi=args.tikz_dpi,
                             extra_search_dirs=[input_dir, out_dir])
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    elif source_fmt == "docx" and target == "tex":
        from .docx2tex.converter import convert as docx2tex_convert
        docx2tex_convert(input_path, output_path,
                         lang=resolved_lang, style=resolved_style,
                         preamble_path=args.preamble)

    elif source_fmt == "tex" and target == "lyx":
        from .tex2lyx.converter import convert as tex2lyx_convert
        tex2lyx_convert(input_path, output_path,
                        lang=resolved_lang, style=resolved_style)

    elif source_fmt == "docx" and target == "lyx":
        from .docx2tex.converter import convert as docx2tex_convert
        from .tex2lyx.converter import convert as tex2lyx_convert

        os.makedirs(out_dir, exist_ok=True)
        intermediate_tex = os.path.join(out_dir, f"_dc_tmp_{uid}.tex")
        try:
            docx2tex_convert(input_path, intermediate_tex,
                             lang=resolved_lang, style=resolved_style,
                             preamble_path=args.preamble)
            tex2lyx_convert(intermediate_tex, output_path,
                            lang=resolved_lang, style=resolved_style)
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    elif source_fmt == "tex" and target == "md":
        from .tex2md.converter import convert as tex2md_convert
        tex2md_convert(input_path, output_path,
                       lang=resolved_lang, style=resolved_style,
                       no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                       tikz_dpi=args.tikz_dpi)

    elif source_fmt == "lyx" and target == "md":
        from .lyx2tex.converter import convert as lyx2tex_convert
        from .tex2md.converter import convert as tex2md_convert

        intermediate_tex = os.path.join(input_dir, f"_dc_tmp_{uid}.tex")
        try:
            lyx2tex_convert(input_path, intermediate_tex, style=resolved_style)
            tex2md_convert(intermediate_tex, output_path,
                           lang=resolved_lang, style=resolved_style,
                           no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                           tikz_dpi=args.tikz_dpi,
                           extra_search_dirs=[input_dir, out_dir])
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    elif source_fmt == "docx" and target == "md":
        from .docx2tex.converter import convert as docx2tex_convert
        from .tex2md.converter import convert as tex2md_convert

        os.makedirs(out_dir, exist_ok=True)
        intermediate_tex = os.path.join(out_dir, f"_dc_tmp_{uid}.tex")
        try:
            docx2tex_convert(input_path, intermediate_tex,
                             lang=resolved_lang, style=resolved_style,
                             preamble_path=args.preamble)
            tex2md_convert(intermediate_tex, output_path,
                           lang=resolved_lang, style=resolved_style,
                           no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                           tikz_dpi=args.tikz_dpi,
                           extra_search_dirs=[input_dir, out_dir])
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    elif source_fmt == "md" and target == "tex":
        from .md2tex.converter import convert as md2tex_convert
        md2tex_convert(input_path, output_path,
                       lang=resolved_lang, style=resolved_style,
                       preamble_path=args.preamble)

    elif source_fmt == "md" and target == "docx":
        from .md2tex.converter import convert as md2tex_convert
        from .tex2docx.converter import convert as tex2docx_convert

        os.makedirs(out_dir, exist_ok=True)
        intermediate_tex = os.path.join(out_dir, f"_dc_tmp_{uid}.tex")
        try:
            md2tex_convert(input_path, intermediate_tex,
                           lang=resolved_lang, style=resolved_style,
                           preamble_path=args.preamble)
            tex2docx_convert(intermediate_tex, output_path,
                             lang=resolved_lang, style=resolved_style,
                             template_path=template_arg,
                             no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                             tikz_dpi=args.tikz_dpi,
                             extra_search_dirs=[input_dir, out_dir])
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    elif source_fmt == "md" and target == "lyx":
        from .md2tex.converter import convert as md2tex_convert
        from .tex2lyx.converter import convert as tex2lyx_convert

        os.makedirs(out_dir, exist_ok=True)
        intermediate_tex = os.path.join(out_dir, f"_dc_tmp_{uid}.tex")
        try:
            md2tex_convert(input_path, intermediate_tex,
                           lang=resolved_lang, style=resolved_style,
                           preamble_path=args.preamble)
            tex2lyx_convert(intermediate_tex, output_path,
                            lang=resolved_lang, style=resolved_style)
        finally:
            if os.path.exists(intermediate_tex):
                os.unlink(intermediate_tex)

    else:
        print(f"Error: conversion from .{source_fmt} to .{target} is not supported.")
        sys.exit(1)


if __name__ == "__main__":
    main()
