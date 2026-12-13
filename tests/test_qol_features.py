"""
Tests for QoL v0.5.0 features (#1, #2, #3, #4, #7, #8):
  - #1/#2: sync_word_building_blocks harvesting live template edits & YAML boxes + Figure/Table/Blue/Gray blocks
  - #3: Word COM refresh_docx_fields & export_docx_to_pdf
  - #4: fancyhdr/titleps header & footer mirroring + --prefer-template-margins + --header-source
  - #7: --to pdf & multi-target CLI (--to docx,md,pdf)
  - #8: verify_docx / verify_tex / verify_lyx / verify_md / verify_pdf & docconv check
"""

import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile

from DocumentConversion.config import TEMPLATES_DIR, W
from DocumentConversion.core.docx_utils import parse_xml, serialize_xml
from DocumentConversion.core.template_builder import (
    BUILDING_BLOCKS_FILENAME,
    sync_word_building_blocks,
    _make_two_row_box_table_style,
    upsert_style,
    detect_default_table_style,
)
from DocumentConversion.core.verifier import (
    verify_docx,
    verify_tex,
    verify_lyx,
    verify_md,
    verify_pdf,
    verify_file,
)
from DocumentConversion.core.word_com import refresh_docx_fields, export_docx_to_pdf
from DocumentConversion.converters.tex2docx.converter import convert as tex2docx_convert
from DocumentConversion.converters.tex2docx.headers import extract_latex_headers_footers, build_latex_header_footer_xml


REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
SRC_ROOT = os.path.join(REPO_ROOT, "src")


def _run_cli(args):
    env = os.environ.copy()
    existing = env.get("PYTHONPATH", "")
    env["PYTHONPATH"] = f"{SRC_ROOT}{os.pathsep}{existing}" if existing else SRC_ROOT
    return subprocess.run(
        [sys.executable, "-m", "DocumentConversion"] + args,
        cwd=REPO_ROOT,
        env=env,
        capture_output=True,
        encoding="utf-8",
        errors="replace",
    )


class TestQoLFeatures(unittest.TestCase):

    def test_01_sync_word_blocks_harvests_template_edits_and_yaml_styles(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl_dir = os.path.join(tmp, "templates")
            os.makedirs(tpl_dir, exist_ok=True)
            for fname in os.listdir(TEMPLATES_DIR):
                if fname.endswith(".docx"):
                    shutil.copy2(os.path.join(TEMPLATES_DIR, fname), os.path.join(tpl_dir, fname))

            # Simulate user editing Review_ExampleBox border in template_review_english.docx -> AB1234
            rev_en = os.path.join(tpl_dir, "template_review_english.docx")
            tmp_zip = rev_en + ".tmp"
            with zipfile.ZipFile(rev_en, "r") as zin, zipfile.ZipFile(tmp_zip, "w") as zout:
                for item in zin.namelist():
                    data = zin.read(item)
                    if item == "word/styles.xml":
                        root = parse_xml(data)
                        for st in root.findall(W("style")):
                            if st.get(W("styleId")) == "Review_ExampleBox":
                                for el in st.iter():
                                    if el.get(W("color")) == "057855":
                                        el.set(W("color"), "AB1234")
                        data = serialize_xml(root)
                    zout.writestr(item, data)
            os.replace(tmp_zip, rev_en)

            # Add custom YAML style + matching custom template
            styles_dir = os.path.join(tmp, "custom_styles")
            os.makedirs(styles_dir, exist_ok=True)
            with open(os.path.join(styles_dir, "quiz.yaml"), "w", encoding="utf-8") as f:
                f.write(
                    """name: quiz
latex_package: quiz_pkg
template: template_quiz_{lang}.docx
boxes:
  - latex_env: hintbox
    word_table_style: Quiz_HintBox
    title_prefix_en: "Hint"
    title_prefix_he: "רמז"
"""
                )
            quiz_tpl = os.path.join(tpl_dir, "template_quiz_english.docx")
            shutil.copy2(os.path.join(tpl_dir, "template_english.docx"), quiz_tpl)
            tmp_q = quiz_tpl + ".tmp"
            with zipfile.ZipFile(quiz_tpl, "r") as zin, zipfile.ZipFile(tmp_q, "w") as zout:
                for item in zin.namelist():
                    data = zin.read(item)
                    if item == "word/styles.xml":
                        sr = parse_xml(data)
                        bt = detect_default_table_style(sr)
                        upsert_style(sr, _make_two_row_box_table_style(
                            "Quiz_HintBox", "Quiz Hint Box",
                            border_color="0EA5E9", title_bg="0EA5E9", body_bg="E0F2FE",
                            based_on=bt,
                        ))
                        data = serialize_xml(sr)
                    zout.writestr(item, data)
            os.replace(tmp_q, quiz_tpl)

            # Simulate an already-installed STARTUP folder (isolated temp dir)
            startup_dir = os.path.join(tmp, "word_startup")
            os.makedirs(startup_dir, exist_ok=True)
            with open(os.path.join(startup_dir, BUILDING_BLOCKS_FILENAME), "wb") as f:
                f.write(b"stale")

            out_dotx = os.path.join(tpl_dir, BUILDING_BLOCKS_FILENAME)
            res = sync_word_building_blocks(
                extra_style_dirs=[styles_dir],
                template_dir=tpl_dir,
                output_path=out_dotx,
                target_dir=startup_dir,
                install_if_present=True,
            )
            self.assertEqual(res["dotx_path"], out_dotx)
            self.assertEqual(res["installed_path"], os.path.join(startup_dir, BUILDING_BLOCKS_FILENAME))
            self.assertGreaterEqual(res["block_count"], 26)

            with zipfile.ZipFile(out_dotx) as z:
                gdoc = z.read("word/glossary/document.xml").decode("utf-8")
                gstyles = z.read("word/glossary/styles.xml").decode("utf-8")
            self.assertIn("AB1234", gstyles)
            self.assertIn("Quiz_HintBox", gstyles)
            self.assertIn("Figure + Caption (English)", gdoc)
            self.assertIn("Table + Caption (Hebrew)", gdoc)
            self.assertIn("IPhO Marking Scheme - Blue (Hebrew)", gdoc)
            self.assertIn("IPhO Marking Scheme - Gray (English)", gdoc)
            self.assertIn("Quiz - hintbox (Hebrew)", gdoc)

    def test_02_fancyhdr_extraction_and_precedence_flags(self):
        tex = r"""\documentclass{article}
\usepackage[margin=1.5cm]{geometry}
\usepackage{fancyhdr}
\pagestyle{fancy}
\fancyhf{}
\lhead{\textbf{Course 101}}
\chead{\leftmark}
\rhead{Page \thepage\ of \pageref{LastPage}}
\cfoot{CONFIDENTIAL}
\renewcommand{\headrulewidth}{1.0pt}
\thispagestyle{empty}
\begin{document}
\section{Kinematics}
Body paragraph with custom margins and headers.
\end{document}
"""
        spec = extract_latex_headers_footers(tex)
        self.assertTrue(spec["has_custom"])
        self.assertTrue(spec["first_page_empty"])
        self.assertEqual(spec["head"]["L"], r"\textbf{Course 101}")
        self.assertEqual(spec["head"]["R"], r"Page \thepage\ of \pageref{LastPage}")
        self.assertEqual(spec["foot"]["C"], "CONFIDENTIAL")
        self.assertAlmostEqual(spec["head_rule_pt"], 1.0)

        hdr_b, ftr_b = build_latex_header_footer_xml(spec, apply_rtl=False)
        hdr_s = hdr_b.decode("utf-8")
        ftr_s = ftr_b.decode("utf-8")
        self.assertIn("Course 101", hdr_s)
        self.assertIn("STYLEREF", hdr_s)
        self.assertIn("PAGE", hdr_s)
        self.assertIn("NUMPAGES", hdr_s)
        self.assertIn('w:sz="8"', hdr_s)  # 1.0pt = 8 eighths of a point
        self.assertIn("CONFIDENTIAL", ftr_s)

        with tempfile.TemporaryDirectory() as tmp:
            tex_p = os.path.join(tmp, "hdr_test.tex")
            with open(tex_p, "w", encoding="utf-8") as f:
                f.write(tex)

            # Default auto mode: general uses fancyhdr + LaTeX 1.5cm margins (851 twips)
            out_auto = os.path.join(tmp, "out_auto.docx")
            tex2docx_convert(tex_p, out_auto, no_tikz=True)
            with zipfile.ZipFile(out_auto) as z:
                doc_a = z.read("word/document.xml").decode("utf-8")
                hdr_a = z.read("word/header1.xml").decode("utf-8")
                ftr_a = z.read("word/footer1.xml").decode("utf-8")
            self.assertIn("Course 101", hdr_a)
            self.assertIn("CONFIDENTIAL", ftr_a)
            self.assertIn("<w:titlePg/>", doc_a)
            self.assertIn('w:top="850"', doc_a)

            # --prefer-template-margins & --header-source template: keep template 1440 margins, omit fancyhdr header
            out_tpl = os.path.join(tmp, "out_tpl.docx")
            tex2docx_convert(tex_p, out_tpl, no_tikz=True, prefer_template_margins=True, header_source="template")
            with zipfile.ZipFile(out_tpl) as z:
                doc_t = z.read("word/document.xml").decode("utf-8")
                self.assertNotIn('w:top="850"', doc_t)
                if "word/header1.xml" in z.namelist():
                    self.assertNotIn("Course 101", z.read("word/header1.xml").decode("utf-8"))

    def test_03_verifier_catches_defects_and_passes_clean_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Clean DOCX passes; poisoned DOCX fails/warns
            clean_tex = os.path.join(tmp, "sample.tex")
            with open(clean_tex, "w", encoding="utf-8") as f:
                f.write("\\documentclass{article}\n\\begin{document}\n\\section{One}\nHello.\n\\end{document}\n")
            clean_docx = os.path.join(tmp, "sample.docx")
            tex2docx_convert(clean_tex, clean_docx, no_tikz=True)
            rep_ok = verify_docx(clean_docx, expected_lang="english")
            self.assertEqual(rep_ok.status, "PASS", rep_ok.format_report())

            bad_docx = os.path.join(tmp, "bad.docx")
            with zipfile.ZipFile(clean_docx, "r") as zin, zipfile.ZipFile(bad_docx, "w") as zout:
                for item in zin.namelist():
                    data = zin.read(item)
                    if item == "word/document.xml":
                        s = data.decode("utf-8").replace("</w:body>", "<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>EQMARKER9X</w:t></w:r></w:p></w:body>")
                        data = s.encode("utf-8")
                    zout.writestr(item, data)
            rep_bad = verify_docx(bad_docx, expected_lang="english")
            self.assertEqual(rep_bad.status, "FAIL")
            self.assertTrue(any("EQMARKER" in e for e in rep_bad.errors))
            self.assertTrue(any("BiDi leak" in e for e in rep_bad.errors))

            # 2. TeX verifier catches unbalanced env & wrong load order
            bad_tex = os.path.join(tmp, "bad.tex")
            with open(bad_tex, "w", encoding="utf-8") as f:
                f.write(
                    "\\documentclass{article}\n"
                    "\\usepackage{hebrew_settings}\n"
                    "\\usepackage{olympiad_review}\n"
                    "\\begin{document}\n"
                    "\\begin{examplebox}{A}\nUnclosed!\n"
                    "\\includegraphics{does_not_exist.png}\n"
                    "\\end{document}\n"
                )
            rep_tex = verify_tex(bad_tex)
            self.assertEqual(rep_tex.status, "FAIL")
            self.assertTrue(any("Unbalanced" in e for e in rep_tex.errors))
            self.assertTrue(any("hebrew_settings" in w for w in rep_tex.warnings))
            self.assertTrue(any("does_not_exist.png" in w for w in rep_tex.warnings))

            # 3. Markdown & LyX verifiers
            bad_md = os.path.join(tmp, "bad.md")
            with open(bad_md, "w", encoding="utf-8") as f:
                f.write("# Hi\n\n$$\nx=1\n\n![](missing_img.png)\n")
            rep_md = verify_md(bad_md)
            self.assertEqual(rep_md.status, "WARN")

            good_lyx = os.path.join(tmp, "good.lyx")
            with open(good_lyx, "w", encoding="utf-8") as f:
                f.write("\\lyxformat 544\n\\begin_header\n\\language english\n\\end_header\n\\begin_body\n\\begin_layout Standard\nHi\n\\end_layout\n\\end_body\n\\end_document\n")
            self.assertEqual(verify_lyx(good_lyx, expected_lang="english").status, "PASS")
            self.assertEqual(verify_lyx(good_lyx, expected_lang="hebrew").status, "FAIL")

    def test_04_multi_target_cli_pdf_and_word_com_refresh(self):
        with tempfile.TemporaryDirectory() as tmp:
            tex_p = os.path.join(tmp, "multi_doc.tex")
            out_dir = os.path.join(tmp, "out")
            with open(tex_p, "w", encoding="utf-8") as f:
                f.write(
                    r"""\documentclass{article}
\usepackage{amsmath}
\begin{document}
\section{Energy}
\begin{equation}\label{eq:e}
E = mc^2
\end{equation}
See Equation \eqref{eq:e}.
\end{document}
"""
                )

            res = _run_cli([tex_p, "--to", "docx,md,pdf", "-o", out_dir, "--verify"])
            self.assertEqual(res.returncode, 0, res.stdout + "\n" + res.stderr)

            docx_out = os.path.join(out_dir, "multi_doc.docx")
            md_out = os.path.join(out_dir, "multi_doc.md")
            pdf_out = os.path.join(out_dir, "multi_doc.pdf")
            for p in (docx_out, md_out, pdf_out):
                self.assertTrue(os.path.isfile(p), f"Missing target output: {p}")
            self.assertEqual(verify_pdf(pdf_out).status, "PASS")
            self.assertEqual(verify_file(docx_out, expected_lang="english").status, "PASS")

            # Word COM refresh + DOCX->PDF export
            word_pdf = os.path.join(out_dir, "from_word.pdf")
            com_res = refresh_docx_fields(docx_out, export_pdf_path=word_pdf, save_docx=True)
            self.assertGreaterEqual(com_res["pages"], 1)
            self.assertTrue(os.path.isfile(word_pdf))
            self.assertEqual(verify_pdf(word_pdf).status, "PASS")

    def test_05_opt_in_roundtrip_meta_default_off_and_word_com_preservation(self):
        from DocumentConversion.core.roundtrip_meta import CUSTOM_PROPS_PART, read_roundtrip_meta_from_docx
        from DocumentConversion.converters.docx2tex.converter import convert as docx2tex_convert

        tex_src = r"""\documentclass{article}
\usepackage{amsmath}
\usepackage{bm}
\newcommand{\ket}[1]{\left|#1\right\rangle}
\begin{document}
\section{Quantum States}\label{sec:quantum-states}
Consider state $\ket{\psi}$ in \eqref{eq:schrodinger-time}.
\begin{equation}\label{eq:schrodinger-time}
i\hbar \frac{\partial}{\partial t}\ket{\psi} = H \ket{\psi}
\end{equation}
\end{document}
"""
        with tempfile.TemporaryDirectory() as tmp:
            tex_p = os.path.join(tmp, "meta_doc.tex")
            with open(tex_p, "w", encoding="utf-8") as f:
                f.write(tex_src)

            # 1. Default conversion: NO DocumentConversionMeta written (minimal output)
            docx_min = os.path.join(tmp, "minimal.docx")
            tex2docx_convert(tex_p, docx_min, no_tikz=True)
            with zipfile.ZipFile(docx_min) as z:
                if CUSTOM_PROPS_PART in z.namelist():
                    self.assertNotIn("DocumentConversionMeta", z.read(CUSTOM_PROPS_PART).decode("utf-8", errors="replace"))
            self.assertIsNone(read_roundtrip_meta_from_docx(docx_min))

            # 2. Opt-in via CLI `--save-roundtrip-meta`: sidecar present, survives Word COM save, restores labels/macros
            docx_rt = os.path.join(tmp, "with_meta.docx")
            res = _run_cli([tex_p, "--to", "docx", "-o", docx_rt, "--save-roundtrip-meta"])
            self.assertEqual(res.returncode, 0, res.stdout + "\n" + res.stderr)
            meta = read_roundtrip_meta_from_docx(docx_rt)
            self.assertIsNotNone(meta)
            self.assertEqual(meta["label_map"].get("BKMK_eq_schrodinger_time"), "eq:schrodinger-time")

            # Verify Word COM opens, refreshes fields, and saves cleanly preserving custom.xml
            refresh_docx_fields(docx_rt, save_docx=True)
            meta_after = read_roundtrip_meta_from_docx(docx_rt)
            self.assertIsNotNone(meta_after)

            # Convert back docx -> tex and verify restored exact labels, macro & package
            tex_back = os.path.join(tmp, "restored.tex")
            docx2tex_convert(docx_rt, tex_back, lang="auto", style="auto")
            with open(tex_back, encoding="utf-8") as f:
                back = f.read()
            self.assertIn(r"\usepackage{bm}", back)
            self.assertIn(r"\newcommand{\ket}[1]{\left|#1\right\rangle}", back)
            self.assertIn(r"\label{eq:schrodinger-time}", back)
            self.assertIn(r"\label{sec:quantum-states}", back)


if __name__ == "__main__":
    unittest.main()
