#!/usr/bin/env python3
"""
DocumentTranslator — Master CLI for four-way conversion between LaTeX, LyX, Word, and Markdown (+ PDF export).

Usage:
    python -m DocumentConversion input_file --to {tex,lyx,docx,md,pdf} [options]
    docconv input_file --to docx,pdf --verify

Utility subcommands:
    docconv install-word-blocks    [--dir PATH]
    docconv uninstall-word-blocks  [--dir PATH]
    docconv sync-word-blocks       [--install] [--dir PATH] [--styles-dir PATH]
    docconv refresh-docx           <file.docx> [--pdf [OUT.pdf]] [--no-save]
    docconv check                  <file> [--lang auto|hebrew|english] [--compile]
    docconv list-styles
    docconv rebuild-templates
"""

import argparse
import os
import sys
import uuid
from typing import Dict, List

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


_SUBCOMMANDS = (
    "install-word-blocks",
    "uninstall-word-blocks",
    "sync-word-blocks",
    "refresh-docx",
    "check",
    "list-styles",
    "rebuild-templates",
)

_VALID_TARGETS = ("tex", "lyx", "docx", "md", "pdf")


def _run_management_command(cmd_name: str, argv: list) -> None:
    """Handle utility subcommands."""
    sub = argparse.ArgumentParser(prog=f"DocumentTranslator {cmd_name}")

    if cmd_name in ("install-word-blocks", "uninstall-word-blocks"):
        sub.add_argument("--dir", default=None, help="Target Word STARTUP folder (default: %%APPDATA%%\\Microsoft\\Word\\STARTUP)")
        sub_args = sub.parse_args(argv)
        from .core.template_builder import install_word_building_blocks
        is_uninstall = cmd_name == "uninstall-word-blocks"
        dest = install_word_building_blocks(target_dir=sub_args.dir, uninstall=is_uninstall)
        if is_uninstall:
            print(f"Removed Word Building Blocks from: {dest}")
        else:
            print(f"Installed Word Building Blocks to: {dest}")
            print("Restart Microsoft Word (if open) to see Quick Tables, Quick Parts, and Numbered Equations.")

    elif cmd_name == "sync-word-blocks":
        sub.add_argument("--install", action="store_true", help="Also copy the synced .dotx to Word's STARTUP folder")
        sub.add_argument("--dir", default=None, help="Target Word STARTUP folder")
        sub.add_argument("--styles-dir", action="append", default=None, help="Extra directory containing custom *.yaml styles")
        sub_args = sub.parse_args(argv)
        from .core.template_builder import sync_word_building_blocks
        res = sync_word_building_blocks(
            extra_style_dirs=sub_args.styles_dir,
            target_dir=sub_args.dir,
            force_install=sub_args.install,
            install_if_present=True,
        )
        print(f"Synced Word Building Blocks ({res['block_count']} entries): {res['dotx_path']}")
        if res["installed_path"]:
            print(f"Updated STARTUP copy: {res['installed_path']}")

    elif cmd_name == "refresh-docx":
        sub.add_argument("docx", help="Path to .docx file to refresh")
        sub.add_argument("--pdf", nargs="?", const="__AUTO__", default=None,
                         help="Also export PDF via Word COM (optional output path)")
        sub.add_argument("--no-save", action="store_true", help="Do not overwrite the .docx file")
        sub_args = sub.parse_args(argv)
        if not os.path.isfile(sub_args.docx):
            print(f"Error: file not found: {sub_args.docx}")
            sys.exit(1)
        pdf_out = None
        if sub_args.pdf == "__AUTO__":
            pdf_out = os.path.splitext(sub_args.docx)[0] + ".pdf"
        elif sub_args.pdf:
            pdf_out = sub_args.pdf
        from .core.word_com import refresh_docx_fields
        res = refresh_docx_fields(sub_args.docx, export_pdf_path=pdf_out, save_docx=(not sub_args.no_save))
        print(f"Refreshed Word fields in: {res['docx_path']} (pages={res['pages']})")
        if res["pdf_path"]:
            print(f"Exported PDF: {res['pdf_path']}")

    elif cmd_name == "check":
        sub.add_argument("file", help="File to verify (.docx, .tex, .lyx, .md, or .pdf)")
        sub.add_argument("--lang", default="auto", help="Expected language (auto, hebrew, english)")
        sub.add_argument("--compile", action="store_true", help="For .tex files, test XeLaTeX compilation")
        sub_args = sub.parse_args(argv)
        exp_lang = None if sub_args.lang.lower() == "auto" else sub_args.lang.lower()
        if exp_lang is None and os.path.isfile(sub_args.file) and not sub_args.file.lower().endswith(".pdf"):
            from .core.lang_detect import detect_language
            exp_lang = detect_language(sub_args.file, "auto")
        from .core.verifier import verify_file
        report = verify_file(sub_args.file, expected_lang=exp_lang, compile_check=sub_args.compile)
        print(report.format_report())
        if report.status == "FAIL":
            sys.exit(1)

    elif cmd_name == "rebuild-templates":
        sub.parse_args(argv)
        from .core.template_builder import rebuild_all_templates
        paths = rebuild_all_templates()
        print("Rebuilt templates & Building Blocks:")
        for p in paths:
            print(f"  - {p}")

    elif cmd_name == "list-styles":
        sub.parse_args(argv)
        from .custom_styles.yaml_loader import discover_custom_styles
        print("Built-in styles: auto, general, ipho, review")
        custom = discover_custom_styles()
        if custom:
            print("Custom YAML styles:")
            for nm, spec in custom.items():
                print(f"  - {nm} (package={spec.latex_package or '-'}, template={spec.template or '-'})")
        else:
            print("Custom YAML styles: none (add *.yaml under styles/ to define custom styles)")


def _parse_targets(raw_to: str) -> List[str]:
    targets: List[str] = []
    for part in (raw_to or "").split(","):
        t = part.strip().lower()
        if not t:
            continue
        if t == "markdown":
            t = "md"
        if t not in _VALID_TARGETS:
            print(f"Error: unsupported target format '{t}'. Valid formats: {', '.join(_VALID_TARGETS)}.")
            sys.exit(1)
        if t not in targets:
            targets.append(t)
    if not targets:
        print("Error: --to must specify at least one target format.")
        sys.exit(1)
    return targets


def _resolve_output_paths(input_path: str, source_fmt: str, targets: List[str], raw_output: str | None) -> Dict[str, str]:
    multi = len(targets) > 1
    in_dir = os.path.dirname(os.path.abspath(input_path))
    stem = os.path.splitext(os.path.basename(input_path))[0]
    paths: Dict[str, str] = {}

    if multi:
        out_dir = os.path.abspath(raw_output) if raw_output else in_dir
        os.makedirs(out_dir, exist_ok=True)
        for t in targets:
            fname = f"{stem}_clean.tex" if (source_fmt == "tex" and t == "tex") else f"{stem}.{t}"
            paths[t] = os.path.join(out_dir, fname)
    else:
        t = targets[0]
        if raw_output:
            paths[t] = os.path.abspath(raw_output) if raw_output else raw_output
            out_dir = os.path.dirname(paths[t])
            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
        else:
            fname = f"{stem}_clean.tex" if (source_fmt == "tex" and t == "tex") else f"{stem}.{t}"
            paths[t] = os.path.join(in_dir, fname)
    return paths


def main():
    if len(sys.argv) >= 2 and sys.argv[1] in _SUBCOMMANDS:
        _run_management_command(sys.argv[1], sys.argv[2:])
        return

    parser = argparse.ArgumentParser(
        prog="DocumentTranslator",
        description="Four-way conversion between LaTeX, LyX, Word (DOCX), and Markdown (+ PDF export).",
    )
    parser.add_argument("input", help="Input file (.tex, .lyx, .docx, or .md)")
    parser.add_argument("--to", required=True,
                        help="Target format(s), comma-separated (tex, lyx, docx, md, pdf)")
    parser.add_argument("-o", "--output",
                        help="Output file path (or output directory when multiple --to targets are given)")
    parser.add_argument("--lang", default="auto",
                        help="Document language (default: auto). Use 'hebrew' or 'english' to override.")
    parser.add_argument("--style", default="auto",
                        help="Document style (default: auto). Built-in: general, ipho, review, or any custom YAML style name.")
    parser.add_argument("--template", default="auto",
                        help="Word template: 'auto' (default), 'none', or path/name.")
    parser.add_argument("--preamble", default=None,
                        help="Path to custom preamble .tex file (used for docx/md -> tex).")
    parser.add_argument("--prefer-template-margins", action="store_true",
                        help="Keep the Word template's page margins instead of overriding from LaTeX \\geometry.")
    parser.add_argument("--header-source", choices=["auto", "tex", "template"], default="auto",
                        help="Header/footer source for Word output: auto (default), tex, or template.")
    parser.add_argument("--update-fields", action="store_true",
                        help="Refresh Word fields (SEQ, REF, TOC, formulas) via Microsoft Word COM after conversion.")
    parser.add_argument("--save-roundtrip-meta", action="store_true",
                        help="Embed opt-in LaTeX round-trip metadata (labels, macros, packages) in DOCX docProps/custom.xml.")
    parser.add_argument("--verify", action="store_true",
                        help="Run post-conversion integrity checks on every generated output.")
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
    if ext not in (".tex", ".lyx", ".docx", ".md", ".markdown"):
        print(f"Error: unsupported input format '{ext}'. Must be .tex, .lyx, .docx, or .md.")
        sys.exit(1)

    source_fmt = "md" if ext in (".md", ".markdown") else ext.lstrip(".")
    targets = _parse_targets(args.to)

    for t in targets:
        if source_fmt == t and source_fmt != "tex":
            print(f"Error: input is already .{t}. Nothing to convert.")
            sys.exit(1)

    target_paths = _resolve_output_paths(input_path, source_fmt, targets, args.output)
    for t, out_p in target_paths.items():
        if os.path.abspath(input_path) == os.path.abspath(out_p):
            print(f"Error: output path cannot be the same as input path when target is {t}.")
            sys.exit(1)

    # --- Auto-detect language & style once at entry ---
    from .core.lang_detect import detect_language, detect_style
    from .config import RTL_LANGUAGES

    resolved_lang = detect_language(input_path, args.lang)
    if args.style.lower() not in ("auto", "general", "ipho", "review"):
        from .custom_styles.yaml_loader import get_custom_style
        input_dir_chk = os.path.dirname(os.path.abspath(input_path))
        if not get_custom_style(args.style, extra_dirs=[input_dir_chk]):
            print(f"Error: unknown style '{args.style}'. Run `docconv list-styles` to see available styles.")
            sys.exit(1)
    resolved_style = detect_style(input_path, args.style)
    apply_rtl = resolved_lang.lower() in RTL_LANGUAGES

    # Validate explicit template path if given (not 'auto' or 'none')
    template_arg = args.template
    if template_arg and template_arg.lower() not in ("auto", "none"):
        from .core.templates import resolve_template_path
        resolved_t = resolve_template_path(template_arg, os.path.dirname(os.path.abspath(input_path)))
        if not resolved_t:
            print(f"Error: template '{template_arg}' not found.")
            sys.exit(1)
        template_arg = resolved_t

    # --- Print header ---
    print("DocumentTranslator v0.6.0")
    print(f"  Input    : {input_path} (.{source_fmt})")
    if len(targets) == 1:
        only_t = targets[0]
        print(f"  Output   : {target_paths[only_t]} (.{only_t})")
    else:
        print(f"  Targets  : {', '.join(targets)}")
        for t in targets:
            print(f"    -> .{t:<4}: {target_paths[t]}")
    lang_note = " (auto)" if args.lang.lower() == "auto" else ""
    style_note = " (auto)" if args.style.lower() == "auto" else ""
    print(f"  Language : {resolved_lang}{lang_note} ({'RTL' if apply_rtl else 'LTR'})")
    print(f"  Style    : {resolved_style}{style_note}")
    if "docx" in targets:
        print(f"  Template : {template_arg}")
    print()

    # --- Route conversions (sharing canonical LaTeX hub when needed) ---
    uid = uuid.uuid4().hex[:8]
    input_dir = os.path.dirname(os.path.abspath(input_path))
    first_out_dir = os.path.dirname(os.path.abspath(next(iter(target_paths.values())))) or input_dir

    needs_hub_tex = (
        source_fmt != "tex"
        and any(not (source_fmt == "docx" and t == "pdf") for t in targets)
    )
    temp_hub_tex = None
    if source_fmt == "tex":
        hub_tex = input_path
    elif "tex" in target_paths:
        hub_tex = target_paths["tex"]
    elif needs_hub_tex:
        hub_base = input_dir if source_fmt == "lyx" else first_out_dir
        os.makedirs(hub_base, exist_ok=True)
        hub_tex = os.path.join(hub_base, f"_dc_tmp_{uid}.tex")
        temp_hub_tex = hub_tex
    else:
        hub_tex = None

    produced_files: List[str] = []
    try:
        # Produce intermediate/target .tex once if non-tex source uses the LaTeX hub
        if needs_hub_tex and hub_tex is not None:
            if source_fmt == "lyx":
                from .converters.lyx2tex.converter import convert as lyx2tex_convert
                lyx2tex_convert(input_path, hub_tex, style=resolved_style)
            elif source_fmt == "docx":
                from .converters.docx2tex.converter import convert as docx2tex_convert
                docx2tex_convert(input_path, hub_tex,
                                 lang=resolved_lang, style=resolved_style,
                                 preamble_path=args.preamble)
            elif source_fmt == "md":
                from .converters.md2tex.converter import convert as md2tex_convert
                md2tex_convert(input_path, hub_tex,
                               lang=resolved_lang, style=resolved_style,
                               preamble_path=args.preamble)

        for t in targets:
            out_p = target_paths[t]
            out_dir = os.path.dirname(os.path.abspath(out_p)) or input_dir
            search_dirs = [input_dir, out_dir]

            if t == "tex":
                if source_fmt == "tex":
                    from .converters.tex2docx.preprocessor import export_standalone_tex
                    export_standalone_tex(input_path, out_p,
                                          lang=resolved_lang, style=resolved_style,
                                          no_tikz=args.no_tikz)
                produced_files.append(out_p)

            elif t == "docx":
                from .converters.tex2docx.converter import convert as tex2docx_convert
                tex2docx_convert(
                    hub_tex, out_p,
                    lang=resolved_lang, style=resolved_style,
                    template_path=template_arg,
                    no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                    tikz_dpi=args.tikz_dpi,
                    extra_search_dirs=(None if source_fmt == "tex" else search_dirs),
                    prefer_template_margins=args.prefer_template_margins,
                    header_source=args.header_source,
                    update_fields=args.update_fields,
                    save_roundtrip_meta=args.save_roundtrip_meta,
                )
                produced_files.append(out_p)

            elif t == "lyx":
                from .converters.tex2lyx.converter import convert as tex2lyx_convert
                tex2lyx_convert(hub_tex, out_p, lang=resolved_lang, style=resolved_style)
                produced_files.append(out_p)

            elif t == "md":
                from .converters.tex2md.converter import convert as tex2md_convert
                tex2md_convert(
                    hub_tex, out_p,
                    lang=resolved_lang, style=resolved_style,
                    no_tikz=args.no_tikz, tikz_format=args.tikz_format,
                    tikz_dpi=args.tikz_dpi,
                    extra_search_dirs=(None if source_fmt == "tex" else search_dirs),
                )
                produced_files.append(out_p)

            elif t == "pdf":
                if source_fmt == "docx":
                    from .core.word_com import export_docx_to_pdf
                    res = export_docx_to_pdf(input_path, out_p, update_fields=args.update_fields)
                    print(f"[ PDF ] Exported DOCX -> PDF via Word COM: {out_p} (pages={res['pages']})")
                else:
                    from .core.pdf_export import compile_tex_to_pdf
                    compile_tex_to_pdf(hub_tex, out_p)
                    print(f"[ PDF ] Compiled to PDF: {out_p}")
                produced_files.append(out_p)

    finally:
        if temp_hub_tex and os.path.exists(temp_hub_tex):
            try:
                os.unlink(temp_hub_tex)
            except OSError:
                pass

    if args.verify and produced_files:
        from .core.verifier import verify_file
        print()
        any_fail = False
        for pf in produced_files:
            rep = verify_file(pf, expected_lang=resolved_lang)
            print(rep.format_report())
            if rep.status == "FAIL":
                any_fail = True
        if any_fail:
            sys.exit(1)


if __name__ == "__main__":
    main()
