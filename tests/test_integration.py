"""
Tier 2 Integration Tests: Full conversion pipelines on synthetic canonical fixtures
covering all 14 real-world document archetypes:
- OOXML structural/BiDi invariants, headers/footers, dynamic point summing,
  RTL math borderBox unwrapping, strict TOC styles
- LyX native layouts, TikZ/image centering & Hebrew English-switch wrapping,
  Title preservation, secnumdepth=-1/-2, FormulaMacro, degree symbol, stale images
- Synthetic DOCX (English Cambria + equations + Unicode math, Hebrew no-bidi Narkisim,
  Hebrew bidi Arial + margins + caption above image) -> TeX -> LyX -> XeLaTeX
- Every pipeline writes into isolated temp directories (never mutating tests/fixtures/).

Run with external tools (pandoc, lyx, tex2lyx, xelatex) available:
    python -m unittest DocumentConversion.tests.test_integration -v
"""

import os
import re
import shutil
import subprocess
import tempfile
import unittest
import zipfile
from typing import Dict, Optional

from lxml import etree

from DocumentConversion.config import (
    LYX_EXPORT_FORMATS, LYX_PATH, STYLES_DIR, TEMPLATES_DIR,
)
from DocumentConversion.converters.tex2docx.converter import convert as tex2docx_convert
from DocumentConversion.converters.tex2docx.preprocessor import export_standalone_tex
from DocumentConversion.converters.tex2lyx.converter import convert as tex2lyx_convert
from DocumentConversion.converters.lyx2tex.converter import convert as lyx2tex_convert
from DocumentConversion.converters.docx2tex.converter import convert as docx2tex_convert
from DocumentConversion.converters.tex2md.converter import convert as tex2md_convert
from DocumentConversion.converters.md2tex.converter import convert as md2tex_convert

FIX_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")

_LEFTOVER_MARKERS = (
    "EQMARKER", "CAPMARKER", "LBLMARKER", "REFMARKER", "PAGEREFMARKER",
    "UNNUMMARKERX", "IPHOTITLESTART", "IPHOPARTMARKER", "IPHOQBOXSTART",
    "IPHORUBRICSTART", "REVTITLEMARKER", "REVBOXSTART", "REVBOXBODY", "REVBOXEND",
    "TOCMARKERX",
    "MDDMATH", "MDANCHOR", "MDREF", "MDCLRSTART", "MDTOC", "MDIPHO", "MDREV",
    "MD2TEX",
)

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _copy_fixtures_to_tmp(tmp: str, filenames):
    for name in filenames:
        shutil.copy2(os.path.join(FIX_DIR, name), os.path.join(tmp, name))


def _compile_xelatex(tex_path: str):
    xelatex = shutil.which("xelatex")
    if not xelatex:
        raise unittest.SkipTest("xelatex not on PATH")
    tex_dir = os.path.dirname(os.path.abspath(tex_path))
    env = os.environ.copy()
    sep = ";" if os.name == "nt" else ":"
    env["TEXINPUTS"] = f".{sep}{tex_dir}{sep}{STYLES_DIR}{sep}{env.get('TEXINPUTS', '')}{sep}"
    res = subprocess.run(
        [xelatex, "-interaction=nonstopmode", "-halt-on-error", os.path.basename(tex_path)],
        cwd=tex_dir, capture_output=True, encoding="utf-8", errors="replace", env=env, timeout=90,
    )
    log_path = os.path.splitext(tex_path)[0] + ".log"
    errs = []
    if os.path.isfile(log_path):
        with open(log_path, encoding="utf-8", errors="replace") as f:
            errs = [l.strip() for l in f if l.startswith("!")]
    pdf_path = os.path.splitext(tex_path)[0] + ".pdf"
    return res.returncode, errs, os.path.isfile(pdf_path)


def _export_lyx_and_compile_xelatex(tc: unittest.TestCase, lyx_path: str) -> str:
    lyx_bin = shutil.which(LYX_PATH) if LYX_PATH else None
    if not lyx_bin and LYX_PATH and os.path.isfile(LYX_PATH):
        lyx_bin = LYX_PATH
    if not lyx_bin:
        tc.skipTest("LyX executable not found")
    base = os.path.splitext(lyx_path)[0]
    exported_tex = base + "_lyx_export.tex"
    raw_tex = base + ".tex"
    if os.path.exists(raw_tex):
        os.unlink(raw_tex)
    exported = False
    for fmt in LYX_EXPORT_FORMATS:
        res = subprocess.run(
            [lyx_bin, "--export", fmt, lyx_path],
            capture_output=True, encoding="utf-8", errors="replace", timeout=90,
        )
        if res.returncode == 0 and os.path.isfile(raw_tex):
            exported = True
            break
    tc.assertTrue(exported, f"LyX failed to export {os.path.basename(lyx_path)} using {LYX_EXPORT_FORMATS}")
    shutil.move(raw_tex, exported_tex)
    with open(exported_tex, encoding="utf-8", errors="replace") as f:
        tex_txt = f.read()
    rc, errs, has_pdf = _compile_xelatex(exported_tex)
    tc.assertEqual(rc, 0, f"XeLaTeX failed on LyX-exported {os.path.basename(lyx_path)}: {errs[:5]}")
    tc.assertEqual(errs, [], f"XeLaTeX errors on {os.path.basename(lyx_path)}: {errs[:5]}")
    tc.assertTrue(has_pdf)
    return tex_txt


def _read_docx_xmls(docx_path: str):
    with zipfile.ZipFile(docx_path, "r") as z:
        names = z.namelist()
        doc = z.read("word/document.xml").decode("utf-8")
        styles = z.read("word/styles.xml").decode("utf-8")
        settings = z.read("word/settings.xml").decode("utf-8")
        footnotes = z.read("word/footnotes.xml").decode("utf-8") if "word/footnotes.xml" in names else ""
        header = z.read("word/header1.xml").decode("utf-8") if "word/header1.xml" in names else ""
        media = [n for n in names if n.startswith("word/media/")]
        etree.fromstring(doc.encode("utf-8"))
        etree.fromstring(styles.encode("utf-8"))
        etree.fromstring(settings.encode("utf-8"))
        if header:
            etree.fromstring(header.encode("utf-8"))
    return doc, styles, settings, footnotes, media, header


def _build_synthetic_docx(
    out_path: str,
    base_template_path: str,
    document_xml: str,
    styles_xml: Optional[str] = None,
    media_map: Optional[Dict[str, bytes]] = None,
    extra_rels_xml: Optional[str] = None,
):
    """Clone a template DOCX and replace word/document.xml (and optionally styles, media, rels)."""
    replacements = {"word/document.xml": document_xml.encode("utf-8")}
    if styles_xml is not None:
        replacements["word/styles.xml"] = styles_xml.encode("utf-8")

    with zipfile.ZipFile(base_template_path, "r") as zin, zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in replacements:
                data = replacements[item.filename]
            elif item.filename == "[Content_Types].xml" and media_map:
                ct = data.decode("utf-8")
                if 'Extension="png"' not in ct:
                    ct = ct.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')
                data = ct.encode("utf-8")
            elif item.filename == "word/_rels/document.xml.rels" and extra_rels_xml:
                rels = data.decode("utf-8")
                rels = rels.replace("</Relationships>", extra_rels_xml + "</Relationships>")
                data = rels.encode("utf-8")
            zout.writestr(item, data)
        if media_map:
            for arc_name, raw_bytes in media_map.items():
                zout.writestr(arc_name, raw_bytes)


def _inline_image_drawing_xml(rel_id: str = "rId99", width_emu: int = 2971800, height_emu: int = 1828800) -> str:
    return (
        '<w:r><w:drawing>'
        '<wp:inline distT="0" distB="0" distL="0" distR="0" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
        f'<wp:extent cx="{width_emu}" cy="{height_emu}"/>'
        '<wp:docPr id="1" name="Picture 1"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:nvPicPr><pic:cNvPr id="0" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill>'
        f'<a:blip r:embed="{rel_id}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
        '<a:stretch><a:fillRect/></a:stretch>'
        '</pic:blipFill>'
        '<pic:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{width_emu}" cy="{height_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
    )


def _lyx_doc(header_extra: str, body: str, *, lang: str = "hebrew", use_non_tex_fonts: bool = True,
             preamble: str = "", local_layout: str = "", modules: str = "") -> str:
    font_block = (
        '\\font_roman "default" "David CLM"\n'
        '\\font_sans "default" "Simple CLM"\n'
        '\\font_typewriter "default" "Miriam Mono CLM"\n'
        '\\use_non_tex_fonts true\n'
        if use_non_tex_fonts
        else '\\font_roman "default" "default"\n'
             '\\font_sans "default" "default"\n'
             '\\font_typewriter "default" "default"\n'
             '\\use_non_tex_fonts false\n'
    )
    pre_blk = f"\\begin_preamble\n{preamble}\n\\end_preamble\n" if preamble else ""
    loc_blk = f"\\begin_local_layout\n{local_layout}\n\\end_local_layout\n" if local_layout else ""
    mod_blk = f"\\begin_modules\n{modules}\n\\end_modules\n" if modules else ""
    return (
        "#LyX 2.4 created this file. For more info see https://www.lyx.org/\n"
        "\\lyxformat 620\n"
        "\\begin_document\n"
        "\\begin_header\n"
        "\\save_transient_properties true\n"
        "\\textclass article\n"
        f"{pre_blk}"
        f"\\language {lang}\n"
        "\\language_package default\n"
        "\\inputencoding utf8\n"
        "\\fontencoding auto\n"
        f"{font_block}"
        "\\papersize a4\n"
        "\\secnumdepth 3\n"
        "\\tocdepth 3\n"
        f"{header_extra}\n"
        f"{mod_blk}"
        f"{loc_blk}"
        "\\end_header\n\n"
        "\\begin_body\n"
        f"{body}\n"
        "\\end_body\n"
        "\\end_document\n"
    )


class TestIntegrationPipelines(unittest.TestCase):

    def test_canonical_english_tex2docx_zero_rtl_leak(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_english.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            src = os.path.join(tmp, "canonical_english.tex")
            out_docx = os.path.join(tmp, "canonical_english.docx")
            tex2docx_convert(src, out_docx, lang="auto", style="auto", template_path="auto")
            doc, styles, settings, _, media, _ = _read_docx_xmls(out_docx)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, doc, f"Leftover marker {m} in English docx")
            self.assertEqual(len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)
            self.assertEqual(len(re.findall(r'<w:rtl(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)
            self.assertNotIn("<w:bidiVisual", doc)
            self.assertIn("Figure ", doc)
            self.assertIn("Table ", doc)
            self.assertNotIn("איור", doc)
            self.assertIn("SEQ Equation", doc)
            self.assertIn("REF BKMK_", doc)
            self.assertIn("updateFields", settings)
            self.assertGreaterEqual(len(media), 2)

    def test_canonical_hebrew_tex2docx_full_features(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_hebrew.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            src = os.path.join(tmp, "canonical_hebrew.tex")
            out_docx = os.path.join(tmp, "canonical_hebrew.docx")
            tex2docx_convert(src, out_docx, lang="auto", style="auto", template_path="auto")
            doc, styles, settings, footnotes, media, _ = _read_docx_xmls(out_docx)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, doc, f"Leftover marker {m} in Hebrew docx")
            self.assertIn("<w:bidi/>", doc)
            self.assertIn("<w:rtl/>", doc)
            self.assertIn("<w:bidiVisual/>", doc)
            # <w:sectPr><w:bidi/> enabled
            sect_m = re.search(r"<w:sectPr\b[\s\S]*?</w:sectPr>", doc)
            self.assertIsNotNone(sect_m)
            self.assertIn("<w:bidi/>", sect_m.group(0))
            # Centered figure/caption styles
            st_root = etree.fromstring(styles.encode("utf-8"))
            self.assertEqual(st_root.xpath('//w:style[@w:styleId="Figure"]/w:pPr/w:jc/@w:val', namespaces={"w": _W_NS}), ["center"])
            self.assertIn("איור ", doc)
            self.assertIn("טבלה ", doc)
            self.assertIn("תקציר", doc)
            self.assertIn("SEQ Equation", doc)
            self.assertIn("REF BKMK_", doc)
            self.assertIn('w:val="FF0000"', doc)
            self.assertIn('w:val="0000FF"', doc)
            self.assertIn("updateFields", settings)
            if footnotes:
                self.assertIn("<w:bidi/>", footnotes)
            self.assertGreaterEqual(len(media), 2)

    def test_multifile_standalone_tex_flattening(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_multifile_main.tex", "sub_chapter.tex", "sample_plot.png"))
            out_tex = os.path.join(tmp, "flat.tex")
            export_standalone_tex(os.path.join(tmp, "canonical_multifile_main.tex"), out_tex)
            with open(out_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("Included Subchapter", c)
            self.assertNotIn(r"\input{sub_chapter}", c)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, c)
            rc, errs, has_pdf = _compile_xelatex(out_tex)
            self.assertEqual(rc, 0, f"XeLaTeX failed: {errs}")
            self.assertTrue(has_pdf)

    def test_canonical_ipho_v11_tex2docx_and_tex2lyx(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_ipho_he.tex", "sample_plot.png"))
            src = os.path.join(tmp, "canonical_ipho_he.tex")
            out_docx = os.path.join(tmp, "canonical_ipho_he.docx")
            tex2docx_convert(src, out_docx, lang="auto", style="auto", template_path="auto")
            doc, styles, _, _, _, hdr = _read_docx_xmls(out_docx)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, doc)
            self.assertIn('w:tblStyle w:val="IPhO_QuestionBoxTable"', doc)
            self.assertIn('w:rStyle w:val="IPhO_UnassignedPts"', doc)
            self.assertIn('w:tblStyle w:val="IPhO_RubricRed"', doc)
            self.assertIn('w:fill="FEE2E2"', doc)
            self.assertIn('w:fill="F7F7F7"', styles)
            self.assertIn('w:val="D20000"', styles)
            self.assertIn('w:fill="B91C1C"', styles)
            self.assertIn("<w:tblCellMar>", styles)
            # Header XML invariants
            self.assertIn("Q1-", hdr)
            self.assertIn("<w:tblGrid>", hdr)
            self.assertIn('w:type="dxa"', hdr)
            self.assertIn('w:space="0"', hdr)
            # Dynamic point bookmarks & formulas
            self.assertIn('w:name="PTS_A_1"', doc)
            self.assertIn('w:name="PTS_A_2"', doc)
            self.assertIn('w:name="PART_PTS_A"', doc)
            self.assertIn("= PART_PTS_A", doc)
            # Hebrew boxed math unwrapped out of <m:borderBox> into 1x1 table
            self.assertIn("נכנס פנימה", doc)
            self.assertIsNotNone(re.search(r"N</m:t></m:r><m:r>.*?</m:r>\s*</m:e><m:sup>.*?\+</m:t>", doc, re.DOTALL))
            for bb in re.findall(r"<m:borderBox>[\s\S]*?</m:borderBox>", doc):
                self.assertFalse(re.search(r"[\u0590-\u05FF]", bb), "Hebrew char remained inside <m:borderBox>")
            # Adjacent rubric & next QBox separated by spacer <w:p>
            self.assertIn("</w:tbl><w:p><w:pPr><w:spacing", doc)

            # tex -> lyx + LyX -> XeLaTeX compile
            out_lyx = os.path.join(tmp, "canonical_ipho_he.lyx")
            tex2lyx_convert(src, out_lyx, lang="auto", style="auto")
            with open(out_lyx, encoding="utf-8") as f:
                lyx = f.read()
            self.assertIn(r"\language hebrew", lyx)
            self.assertIn("ipho_styling", lyx)
            self.assertIn(r"\begin_layout IPhO Title", lyx)
            self.assertIn(r"\begin_layout IPhO Part", lyx)
            self.assertIn(r"\begin_layout Question Box", lyx)
            self.assertIn(r"\begin_layout Question Block", lyx)
            self.assertIn("Flex IPhO Marking Scheme", lyx)
            arg_block = lyx.split(r"\begin_inset Argument item:1", 1)[1].split(r"\end_inset", 1)[0]
            self.assertNotIn(r"\end_deeper", arg_block)

            exported_tex = _export_lyx_and_compile_xelatex(self, out_lyx)
            # Ensure iphoqblock closes BEFORE its following iphoSolution
            qblk_end = exported_tex.find(r"\end{iphoqblock}")
            sol_after_a2 = exported_tex.find(r"\begin{iphoSolution}", exported_tex.find(r"\begin{iphoqblock}"))
            self.assertGreater(qblk_end, 0)
            self.assertGreater(sol_after_a2, qblk_end)

    def test_canonical_review_en_and_he_tex2docx_and_tex2lyx(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_review_en.tex", "canonical_review_he.tex"))
            # English Review
            en_src = os.path.join(tmp, "canonical_review_en.tex")
            en_docx = os.path.join(tmp, "review_en.docx")
            tex2docx_convert(en_src, en_docx, lang="auto", style="auto")
            doc_en, styles_en, _, _, _, hdr_en = _read_docx_xmls(en_docx)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, doc_en)
            self.assertEqual(len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc_en)), 0)
            for sid in ("Review_SummaryBox", "Review_ExampleBox", "Review_IdeaBox", "Review_RemarkBox", "Review_WarningBox"):
                self.assertIn(f'w:tblStyle w:val="{sid}"', doc_en)
            for fill in ("004B87", "057855", "1D4ED8", "6B21A8", "D22323"):
                self.assertIn(f'w:fill="{fill}"', styles_en)
            self.assertIn("Example 1.1: Stretched Wire", doc_en)
            # TOC placed AFTER title & intro remarkbox
            self.assertLess(doc_en.find("Notation Overview"), doc_en.find("Contents"))
            self.assertIn('w:outlineLvl w:val="9"', doc_en)
            self.assertIn('w:numId w:val="0"', doc_en)
            self.assertIn("<w:tblGrid>", hdr_en)
            self.assertIn('w:space="0"', hdr_en)

            en_lyx = os.path.join(tmp, "review_en.lyx")
            tex2lyx_convert(en_src, en_lyx, lang="auto", style="auto")
            with open(en_lyx, encoding="utf-8") as f:
                en_lyx_txt = f.read()
            self.assertIn(r"\align center", en_lyx_txt)
            _export_lyx_and_compile_xelatex(self, en_lyx)

            # Hebrew Review
            he_src = os.path.join(tmp, "canonical_review_he.tex")
            he_docx = os.path.join(tmp, "review_he.docx")
            tex2docx_convert(he_src, he_docx, lang="auto", style="auto")
            doc_he, styles_he, _, _, _, hdr_he = _read_docx_xmls(he_docx)
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, doc_he)
            self.assertIn("<w:bidi/>", doc_he)
            sect_he = re.search(r"<w:sectPr\b[\s\S]*?</w:sectPr>", doc_he)
            self.assertIsNotNone(sect_he)
            self.assertIn("<w:bidi/>", sect_he.group(0))
            st_root = etree.fromstring(styles_he.encode("utf-8"))
            for sid in ("TOC1", "TOC2", "TOC3"):
                ppr = st_root.xpath(f'//w:style[@w:styleId="{sid}"]/w:pPr', namespaces={"w": _W_NS})[0]
                tags = [ch.tag.split("}")[-1] for ch in ppr]
                self.assertLess(tags.index("bidi"), tags.index("spacing"))
            self.assertLess(doc_he.find("סימונים מוסכמים"), doc_he.find("תוכן עניינים"))
            for sid in ("Review_SummaryBox", "Review_ExampleBox", "Review_IdeaBox", "Review_RemarkBox", "Review_WarningBox"):
                self.assertIn(f'w:tblStyle w:val="{sid}"', doc_he)
            for fill in ("004B87", "057855", "1D4ED8", "6B21A8", "D22323"):
                self.assertIn(f'w:fill="{fill}"', styles_he)
            self.assertIn("דוגמה 1.1: תיל מתוח", doc_he)
            self.assertIn("<w:tblGrid>", hdr_he)
            self.assertIn('w:space="0"', hdr_he)

            he_lyx = os.path.join(tmp, "review_he.lyx")
            tex2lyx_convert(he_src, he_lyx, lang="auto", style="auto")
            with open(he_lyx, encoding="utf-8") as f:
                he_lyx_txt = f.read()
            self.assertIn(r"\align center", he_lyx_txt)
            exported_he_tex = _export_lyx_and_compile_xelatex(self, he_lyx)
            fig_slice = exported_he_tex.split(r"\begin{figure}", 1)[1]
            self.assertIn(r"\begin{centering}", fig_slice)
            self.assertIn(r"\begin{tikzpicture}", fig_slice)
            self.assertNotIn(r"\textenglish", fig_slice)
            self.assertNotIn(r"\selectlanguage{english}", fig_slice)

    def test_russian_problems_package_tex2docx_and_tex2lyx(self):
        """Regression test for Q4_patch_clamp_solution.tex using russian_problems.sty overlay."""
        tex = r"""\documentclass[12pt,a4paper]{article}
\usepackage{russian_problems}

\qprefix{Q}
\qnumber{4}
\examtype{תאוריה}
\olympiadname{בעיות רוסיות}
\languagever{עברית}

\begin{document}
\iphoTitle{תעלת יונים בקרום התא}
\iphoPart{מודל חשמלי}
\iphoqbox{2.5}{חשבו את המתח על הממברנה $V_m$.}
\begin{iphoSolution}
משיווי משקל נרנסט $V_m = 60\text{ mV}$.
\end{iphoSolution}
\end{document}
"""
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "rp_sample.tex")
            with open(src, "w", encoding="utf-8") as f:
                f.write(tex)
            docx_p = os.path.join(tmp, "rp.docx")
            tex2docx_convert(src, docx_p, lang="auto", style="auto")
            doc, _, _, _, _, hdr = _read_docx_xmls(docx_p)
            self.assertIn("<w:bidi/>", doc)
            self.assertIn("Q4-", hdr)
            lyx_p = os.path.join(tmp, "rp.lyx")
            tex2lyx_convert(src, lyx_p, lang="auto", style="auto")
            _export_lyx_and_compile_xelatex(self, lyx_p)

    def test_lyx_hebrew_unnumbered_secnumdepth_toc_and_macro(self):
        """Regression test for FluidsDerivations.lyx: secnumdepth=-1 + FormulaMacro + RTL TOC."""
        body = r"""
\begin_layout Standard
\begin_inset CommandInset toc
LatexCommand tableofcontents
\end_inset
\end_layout

\begin_layout Standard
\begin_inset FormulaMacro
\newcommand{\dd}{\mathrm{d}}
\end_inset
\end_layout

\begin_layout Subsection
משוואת רציפות
\end_layout

\begin_layout Standard
מתקיים $\dd m / \dd t = 0$.
\end_layout
"""
        lyx_content = _lyx_doc("", body, lang="hebrew", use_non_tex_fonts=True, preamble=r"\setcounter{secnumdepth}{-1}")
        with tempfile.TemporaryDirectory() as tmp:
            lyx_p = os.path.join(tmp, "fluids.lyx")
            tex_p = os.path.join(tmp, "fluids.tex")
            docx_p = os.path.join(tmp, "fluids.docx")
            with open(lyx_p, "w", encoding="utf-8") as f:
                f.write(lyx_content)
            lyx2tex_convert(lyx_p, tex_p, style="auto")
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))
            tex2docx_convert(tex_p, docx_p, lang="auto", style="auto")
            doc, styles, _, _, _, _ = _read_docx_xmls(docx_p)
            self.assertNotIn("SectionNumber", doc)
            self.assertNotIn("UNNUMMARKER", doc)
            self.assertIn('w:numId w:val="0"', doc)
            self.assertIn("תוכן עניינים", doc)
            sect_m = re.search(r"<w:sectPr\b[\s\S]*?</w:sectPr>", doc)
            self.assertIsNotNone(sect_m)
            self.assertIn("<w:bidi/>", sect_m.group(0))
            self.assertIn('w:styleId="TOC1"', styles)

    def test_lyx_english_local_layout_trap_secnumdepth_and_degree(self):
        """Regression test for PC2026_P3.lyx & Ex2_nonlinear.lyx."""
        local_layout = 'Style Solution\n  LabelString "פיתרון: "\nEnd'
        body = r"""
\begin_layout Section
Ladder Network Angle 180°
\end_layout

\begin_layout Standard
Consider 
\begin_inset Formula $\boxed{x=1}$
\end_inset

 and 
\begin_inset Formula $f(x)=\begin{cases}
1 & x>0\\
0 & x\le0
\end{cases}$
\end_inset

 at phase 90°.
\end_layout
"""
        lyx_content = _lyx_doc(
            "", body, lang="english", use_non_tex_fonts=False,
            preamble="\\usepackage{amsmath}\n\\setcounter{secnumdepth}{-2}", local_layout=local_layout,
        )
        with tempfile.TemporaryDirectory() as tmp:
            lyx_p = os.path.join(tmp, "circuit.lyx")
            tex_p = os.path.join(tmp, "circuit.tex")
            docx_p = os.path.join(tmp, "circuit.docx")
            with open(lyx_p, "w", encoding="utf-8") as f:
                f.write(lyx_content)
            lyx2tex_convert(lyx_p, tex_p, style="auto")
            with open(tex_p, encoding="utf-8") as f:
                tex_out = f.read()
            self.assertNotIn("°", tex_out)
            self.assertIn(r"\ensuremath{^\circ}", tex_out)
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))
            tex2docx_convert(tex_p, docx_p, lang="auto", style="auto")
            doc, _, _, _, _, _ = _read_docx_xmls(docx_p)
            self.assertEqual(len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)
            self.assertEqual(len(re.findall(r'<w:rtl(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)
            self.assertNotIn("SectionNumber", doc)
            self.assertIn("<m:borderBox>", doc)

    def test_lyx_hebrew_stale_image_esint_and_abstract(self):
        """Regression test for PaulTrapReport.lyx & ChladniReport.lyx."""
        body = r"""
\begin_layout Abstract
תקציר הניסוי במלכודת יונים.
\end_layout

\begin_layout Section
מבוא והגדרות
\end_layout

\begin_layout Standard
מתקיים 
\begin_inset Formula $\oiint_{S}\mathbf{E}\cdot d\mathbf{A}=Q/\varepsilon_{0}$
\end_inset

.
\end_layout

\begin_layout Standard
\begin_inset Graphics
	filename C:/nonexistent_onedrive_path/media/sample_plot.png
	width 50col%

\end_inset
\end_layout
"""
        lyx_content = _lyx_doc(r"\use_package esint 2", body, lang="hebrew", use_non_tex_fonts=True)
        with tempfile.TemporaryDirectory() as tmp:
            os.makedirs(os.path.join(tmp, "media"), exist_ok=True)
            shutil.copy2(os.path.join(FIX_DIR, "sample_plot.png"), os.path.join(tmp, "media", "sample_plot.png"))
            lyx_p = os.path.join(tmp, "paul_trap.lyx")
            tex_p = os.path.join(tmp, "paul_trap.tex")
            docx_p = os.path.join(tmp, "paul_trap.docx")
            with open(lyx_p, "w", encoding="utf-8") as f:
                f.write(lyx_content)
            lyx2tex_convert(lyx_p, tex_p, style="auto")
            with open(tex_p, encoding="utf-8") as f:
                tex_out = f.read()
            self.assertNotIn("nonexistent_onedrive_path", tex_out)
            self.assertIn("media/sample_plot.png", tex_out)
            self.assertIn(r"% \usepackage{esint}", tex_out)
            self.assertIn(r"\providecommand{\oiint}", tex_out)
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))
            tex2docx_convert(tex_p, docx_p, lang="auto", style="auto")
            doc, _, _, _, media, _ = _read_docx_xmls(docx_p)
            self.assertIn("תקציר", doc)
            self.assertGreaterEqual(len(media), 1)

    def test_lyx_ipho_native_layouts_zero_points_and_centered_figure(self):
        """Regression test for Spheroids.lyx: native LyX IPhO layouts -> tex -> docx."""
        preamble = (
            "\\usepackage{graphicx}\n"
            "\\usepackage{physics_macros}\n"
            "\\usepackage{ipho_olympiad_style}\n"
            "\\usepackage{hebrew_settings}\n"
            "\\qprefix{Q}\n\\qnumber{2}\n\\examtype{תאוריה}\n"
            "\\olympiadname{אולימפיאדה}\n\\languagever{עברית}"
        )
        body = r"""
\begin_layout IPhO Title
ספרואידים אלקטרוסטטיים
\end_layout

\begin_layout IPhO Part
שדה של ספרואיד
\end_layout

\begin_layout Question Box
\begin_inset Argument 2
status open

\begin_layout Plain Layout
0
\end_layout

\end_inset

שאלה שטרם נקבע לה ניקוד.
\end_layout

\begin_layout Standard
\begin_inset Float figure
placement htbp
wide false
sideways false
status open

\begin_layout Plain Layout
\align center
\begin_inset Graphics
	filename sample_plot.png
	lyxscale 50
	width 45col%

\end_inset
\end_layout

\begin_layout Plain Layout
\begin_inset Caption Standard

\begin_layout Plain Layout
תרשים ספרואיד
\end_layout

\end_inset
\end_layout

\end_inset
\end_layout
"""
        lyx_content = _lyx_doc("", body, lang="hebrew", use_non_tex_fonts=True, preamble=preamble, modules="ipho_styling")
        with tempfile.TemporaryDirectory() as tmp:
            shutil.copy2(os.path.join(FIX_DIR, "sample_plot.png"), os.path.join(tmp, "sample_plot.png"))
            lyx_p = os.path.join(tmp, "spheroids.lyx")
            tex_p = os.path.join(tmp, "spheroids.tex")
            docx_p = os.path.join(tmp, "spheroids.docx")
            with open(lyx_p, "w", encoding="utf-8") as f:
                f.write(lyx_content)
            lyx2tex_convert(lyx_p, tex_p, style="auto")
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))
            tex2docx_convert(tex_p, docx_p, lang="auto", style="auto")
            doc, styles, _, _, _, hdr = _read_docx_xmls(docx_p)
            plain_doc = re.sub(r"<[^>]+>", "", doc)
            self.assertIn("= PART_PTS_A", plain_doc)
            self.assertIn("ספרואידים אלקטרוסטטיים ( = PART_PTS_A 0 נקודות)", plain_doc)
            self.assertIn('w:rStyle w:val="IPhO_UnassignedPts"', doc)
            self.assertIn('w:val="D20000"', styles)
            st_root = etree.fromstring(styles.encode("utf-8"))
            self.assertEqual(st_root.xpath('//w:style[@w:styleId="ImageCaption"]/w:pPr/w:jc/@w:val', namespaces={"w": _W_NS}), ["center"])
            self.assertIn("Q2-", hdr)

    def test_docx_english_equations_cambria_quote_caption_unicode_to_lyx(self):
        """Regression test for Keplers_Laws_Derivation_equations.docx & _unicode.docx."""
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/></w:rPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1">'
            '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Quote">'
            '<w:name w:val="Quote"/><w:basedOn w:val="Normal"/></w:style>'
            '</w:styles>'
        )
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Orbital Motion</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>In prose we discuss cos(x), while 𝑢 = 1/𝑟₀ satisfies 𝜃′ = ℎ² − 1.</w:t></w:r></w:p>'
            f'<w:p>{_inline_image_drawing_xml("rId99")}</w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr><w:r><w:t>Figure 1: Orbital trajectory</w:t></w:r></w:p>'
            '<w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
            '</w:body></w:document>'
        )
        rels_extra = (
            '<Relationship Id="rId99" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/image1.png"/>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(FIX_DIR, "sample_plot.png"), "rb") as f:
                png_bytes = f.read()
            dp = os.path.join(tmp, "kepler.docx")
            tex_p = os.path.join(tmp, "kepler.tex")
            lyx_p = os.path.join(tmp, "kepler.lyx")
            _build_synthetic_docx(
                dp, os.path.join(TEMPLATES_DIR, "template_english.docx"),
                doc_xml, styles_xml=styles_xml, media_map={"word/media/image1.png": png_bytes}, extra_rels_xml=rels_extra,
            )
            docx2tex_convert(dp, tex_p, lang="auto", style="auto")
            with open(tex_p, encoding="utf-8") as f:
                tex = f.read()
            self.assertIn("Cambria", tex)
            self.assertIn("Ligatures=TeX", tex)
            self.assertIn("[hidelinks]{hyperref}", tex)
            self.assertIn("discuss cos(x)", tex)
            self.assertIn(r"\begin{figure}", tex)
            self.assertIn(r"\textwidth", tex)
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

            tex2lyx_convert(tex_p, lyx_p, lang="auto", style="auto")
            with open(lyx_p, encoding="utf-8") as f:
                lyx = f.read()
            self.assertNotIn(r"\providecommand{}{", lyx)
            self.assertIn(r"\align center", lyx)
            _export_lyx_and_compile_xelatex(self, lyx_p)

    def test_docx_hebrew_nobidi_narkisim_inline_heading_image_to_lyx(self):
        """Regression test for מעבדת וודקה מעודכן.docx: has_bidi=False, Narkisim, inline heading image, dotted label."""
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Narkisim" w:hAnsi="Narkisim" w:cs="Narkisim"/></w:rPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1">'
            '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
            '</w:styles>'
        )
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            f'{_inline_image_drawing_xml("rId99")}'
            '<w:r><w:t>חלק א (0.5)</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>מדידת צפיפות נוזל בעזרת משקל אלקטרוני ומעבדת פיזיקה מתקדמת.</w:t></w:r></w:p>'
            '<w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>'
            '</w:body></w:document>'
        )
        rels_extra = (
            '<Relationship Id="rId99" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/image1.png"/>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(FIX_DIR, "sample_plot.png"), "rb") as f:
                png_bytes = f.read()
            dp = os.path.join(tmp, "vodka.docx")
            tex_p = os.path.join(tmp, "vodka.tex")
            lyx_p = os.path.join(tmp, "vodka.lyx")
            _build_synthetic_docx(
                dp, os.path.join(TEMPLATES_DIR, "template_english.docx"),
                doc_xml, styles_xml=styles_xml, media_map={"word/media/image1.png": png_bytes}, extra_rels_xml=rels_extra,
            )
            docx2tex_convert(dp, tex_p, lang="auto", style="auto")
            with open(tex_p, encoding="utf-8") as f:
                tex = f.read()
            self.assertIn(r"\setmainfont[Script=Hebrew,Ligatures=TeX,AutoFakeBold=2.5]{Narkisim}", tex)
            self.assertIn(r"\label{sec:1}", tex)
            self.assertNotIn("ux5d7", tex)
            self.assertNotIn(r"\texorpdfstring", tex)
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

            tex2lyx_convert(tex_p, lyx_p, lang="auto", style="auto")
            with open(lyx_p, encoding="utf-8") as f:
                lyx = f.read()
            self.assertFalse(any(line.strip().startswith("[Script=Hebrew") for line in lyx.splitlines()))
            _export_lyx_and_compile_xelatex(self, lyx_p)

    def test_docx_hebrew_bidi_title_margins_caption_above_to_lyx(self):
        """Regression test for ניסוי 2 דוח סופי.docx: has_bidi=True, Arial, custom pgMar, Title, caption above image."""
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
            '<w:name w:val="Normal"/><w:pPr><w:bidi/></w:pPr>'
            '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/></w:rPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="Title">'
            '<w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="Heading1">'
            '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
            '</w:styles>'
        )
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Title"/><w:bidi/></w:pPr><w:r><w:t>ניסוי 2 - דוח סופי</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:bidi/></w:pPr><w:r><w:t>תוצאות</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:bidi/></w:pPr>'
            '<w:r><w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t>תרשים 1.1: גרף זווית המטוטלת</w:t></w:r></w:p>'
            f'<w:p><w:pPr><w:bidi/></w:pPr>{_inline_image_drawing_xml("rId99")}</w:p>'
            '<w:p><w:pPr><w:bidi/></w:pPr>'
            '<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>שגיאה מערכתית קטנה.</w:t></w:r></w:p>'
            '<w:sectPr><w:pgMar w:top="1134" w:right="1701" w:bottom="1134" w:left="1701"/><w:bidi/></w:sectPr>'
            '</w:body></w:document>'
        )
        rels_extra = (
            '<Relationship Id="rId99" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/image1.png"/>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            with open(os.path.join(FIX_DIR, "sample_plot.png"), "rb") as f:
                png_bytes = f.read()
            dp = os.path.join(tmp, "exp2.docx")
            tex_p = os.path.join(tmp, "exp2.tex")
            lyx_p = os.path.join(tmp, "exp2.lyx")
            _build_synthetic_docx(
                dp, os.path.join(TEMPLATES_DIR, "template_hebrew.docx"),
                doc_xml, styles_xml=styles_xml, media_map={"word/media/image1.png": png_bytes}, extra_rels_xml=rels_extra,
            )
            docx2tex_convert(dp, tex_p, lang="auto", style="auto")
            with open(tex_p, encoding="utf-8") as f:
                tex = f.read()
            self.assertIn("top=2.00cm", tex)
            self.assertIn("Arial", tex)
            self.assertIn(r"\title{", tex)
            self.assertIn(r"\maketitle", tex)
            self.assertIn(r"\begin{figure}", tex)
            self.assertIn(r"\caption{גרף זווית המטוטלת}", tex)
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

            tex2lyx_convert(tex_p, lyx_p, lang="auto", style="auto")
            with open(lyx_p, encoding="utf-8") as f:
                lyx = f.read()
            self.assertIn(r"\begin_layout Title", lyx)
            self.assertIn("ניסוי 2", lyx)
            self.assertIn(r"\align center", lyx)
            _export_lyx_and_compile_xelatex(self, lyx_p)

    # ------------------------------------------------------------------
    # Markdown (.md) Integration Tests (tex -> md, md -> tex/docx/lyx)
    # ------------------------------------------------------------------

    def test_canonical_english_tex_to_md_and_md_to_tex_docx_lyx(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_english.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            src = os.path.join(tmp, "canonical_english.tex")
            md_p = os.path.join(tmp, "canonical_english.md")
            tex2md_convert(src, md_p, lang="auto", style="auto")
            with open(md_p, encoding="utf-8") as f:
                md = f.read()
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, md)
            self.assertIn('lang: "en"', md)
            self.assertEqual(md.count("$$") % 2, 0)
            self.assertIn("[(1)](#eq:motion)", md)
            self.assertIn("<!-- toc -->", md)
            self.assertIn("media/_tikz_generated_0.png", md)
            self.assertTrue(os.path.isfile(os.path.join(tmp, "media", "_tikz_generated_0.png")))

            # md -> tex -> xelatex
            rt_tex = os.path.join(tmp, "from_md.tex")
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            rc, errs, has_pdf = _compile_xelatex(rt_tex)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

            # md -> tex -> docx (zero RTL leak)
            md_docx = os.path.join(tmp, "from_md.docx")
            tex2docx_convert(rt_tex, md_docx, lang="auto", style="auto")
            doc, _, _, _, _, _ = _read_docx_xmls(md_docx)
            self.assertEqual(len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)

            # md -> tex -> lyx -> xelatex
            md_lyx = os.path.join(tmp, "from_md.lyx")
            tex2lyx_convert(rt_tex, md_lyx, lang="auto", style="auto")
            _export_lyx_and_compile_xelatex(self, md_lyx)

    def test_canonical_hebrew_tex_to_md_and_back(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_hebrew.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            src = os.path.join(tmp, "canonical_hebrew.tex")
            md_p = os.path.join(tmp, "canonical_hebrew.md")
            tex2md_convert(src, md_p, lang="auto", style="auto")
            with open(md_p, encoding="utf-8") as f:
                md = f.read()
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, md)
            self.assertIn('lang: "he"', md)
            self.assertNotIn(r"\textenglish", md)
            self.assertNotIn(r"\RL", md)
            self.assertIn("> [!ABSTRACT] תקציר", md)
            self.assertIn("<!-- toc -->", md)
            self.assertTrue(os.path.isfile(os.path.join(tmp, "media", "_tikz_generated_0.png")))

            rt_tex = os.path.join(tmp, "he_from_md.tex")
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            rc, errs, has_pdf = _compile_xelatex(rt_tex)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

    def test_canonical_ipho_tex_to_md_and_md_to_tex_docx_lyx(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_ipho_he.tex", "sample_plot.png"))
            src = os.path.join(tmp, "canonical_ipho_he.tex")
            md_p = os.path.join(tmp, "canonical_ipho.md")
            tex2md_convert(src, md_p, lang="auto", style="auto")
            with open(md_p, encoding="utf-8") as f:
                md = f.read()
            for m in _LEFTOVER_MARKERS:
                self.assertNotIn(m, md)
            self.assertIn('style: "ipho"', md)
            self.assertIn("> [!QUESTION] A.1 (1.5 נק')", md)
            self.assertIn("#### פתרון סעיף A.1", md)
            self.assertIn("| מחוון סעיף A.1 | נקודות |", md)

            rt_tex = os.path.join(tmp, "ipho_from_md.tex")
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                tex = f.read()
            self.assertIn(r"\iphoTitle{", tex)
            self.assertIn(r"\iphoPart{", tex)
            self.assertIn(r"\iphoqbox[A.1]{1.5}", tex)
            self.assertIn(r"\begin{iphoqblock}[A.2]{2}", tex)
            self.assertIn(r"\begin{iphoSolution}", tex)
            self.assertIn(r"\begin{iphomarkingscheme}", tex)
            rc, errs, has_pdf = _compile_xelatex(rt_tex)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))

            md_docx = os.path.join(tmp, "ipho_from_md.docx")
            tex2docx_convert(rt_tex, md_docx, lang="auto", style="auto")
            doc, styles, _, _, _, hdr = _read_docx_xmls(md_docx)
            self.assertIn("Q1-", hdr)
            self.assertIn('w:tblStyle w:val="IPhO_RubricRed"', doc)
            self.assertIn('w:fill="B91C1C"', styles)

            md_lyx = os.path.join(tmp, "ipho_from_md.lyx")
            tex2lyx_convert(rt_tex, md_lyx, lang="auto", style="auto")
            _export_lyx_and_compile_xelatex(self, md_lyx)

    def test_canonical_review_en_and_he_tex_to_md_and_back(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_review_en.tex", "canonical_review_he.tex"))
            for fname, exp_lang in (("canonical_review_en.tex", "en"), ("canonical_review_he.tex", "he")):
                sub = os.path.join(tmp, exp_lang)
                os.makedirs(sub, exist_ok=True)
                src = os.path.join(sub, fname)
                shutil.copy2(os.path.join(tmp, fname), src)
                md_p = os.path.join(sub, fname.replace(".tex", ".md"))
                tex2md_convert(src, md_p, lang="auto", style="auto")
                with open(md_p, encoding="utf-8") as f:
                    md = f.read()
                for m in _LEFTOVER_MARKERS:
                    self.assertNotIn(m, md)
                self.assertIn(f'lang: "{exp_lang}"', md)
                self.assertIn('style: "review"', md)
                for tag in ("[!SUMMARY]", "[!EXAMPLE]", "[!TIP]", "[!NOTE]", "[!WARNING]"):
                    self.assertIn(tag, md)
                self.assertLess(md.find("Notation Overview" if exp_lang == "en" else "סימונים מוסכמים"), md.find("<!-- toc -->"))

                rt_tex = os.path.join(sub, fname.replace(".tex", "_from_md.tex"))
                md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
                with open(rt_tex, encoding="utf-8") as f:
                    tex = f.read()
                for env in ("summarybox", "examplebox", "ideabox", "remarkbox", "warningbox"):
                    self.assertIn(f"\\begin{{{env}}}", tex)
                rc, errs, has_pdf = _compile_xelatex(rt_tex)
                self.assertEqual((rc, errs, has_pdf), (0, [], True))

    def test_standalone_markdown_to_tex_docx_lyx(self):
        md_content = (
            "---\nlang: en\n---\n\n"
            "# Standalone Experiment\n\n"
            "> [!NOTE] Calibration\n> Always zero the scale first.\n\n"
            "> [!WARNING] High Voltage\n> Disconnect power before wiring.\n\n"
            "Code sample:\n\n```python\ndef energy(m, v):\n    return 0.5 * m * v**2\n```\n\n"
            "| Mass $m$ | Speed $v$ |\n|---|---|\n| 2.0 | 3.0 |\n\n"
            "Footnote reference[^fn1] and inline math $\\alpha + \\beta = \\gamma$.\n\n"
            "[^fn1]: Measured at room temperature.\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            md_p = os.path.join(tmp, "standalone.md")
            with open(md_p, "w", encoding="utf-8") as f:
                f.write(md_content)
            tex_p = os.path.join(tmp, "standalone.tex")
            md2tex_convert(md_p, tex_p, lang="auto", style="auto")
            rc, errs, has_pdf = _compile_xelatex(tex_p)
            self.assertEqual((rc, errs, has_pdf), (0, [], True))
            docx_p = os.path.join(tmp, "standalone.docx")
            tex2docx_convert(tex_p, docx_p, lang="auto", style="auto")
            doc, _, _, _, _, _ = _read_docx_xmls(docx_p)
            self.assertEqual(len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc)), 0)
            lyx_p = os.path.join(tmp, "standalone.lyx")
            tex2lyx_convert(tex_p, lyx_p, lang="auto", style="auto")
            _export_lyx_and_compile_xelatex(self, lyx_p)

    def test_cli_markdown_routes_smoke(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures_to_tmp(tmp, ("canonical_review_en.tex",))
            src = os.path.join(tmp, "canonical_review_en.tex")
            md_p = os.path.join(tmp, "cli_out.md")
            tex_p = os.path.join(tmp, "cli_rt.tex")
            pkg_parent = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
            env = os.environ.copy()
            env["PYTHONPATH"] = pkg_parent + (os.pathsep + env["PYTHONPATH"] if env.get("PYTHONPATH") else "")
            r1 = subprocess.run(
                ["python", "-m", "DocumentConversion", src, "--to", "md", "-o", md_p, "--no-tikz"],
                env=env, capture_output=True, encoding="utf-8", errors="replace", timeout=60,
            )
            self.assertEqual(r1.returncode, 0, r1.stderr + r1.stdout)
            self.assertTrue(os.path.isfile(md_p))

            r2 = subprocess.run(
                ["python", "-m", "DocumentConversion", md_p, "--to", "tex", "-o", tex_p],
                env=env, capture_output=True, encoding="utf-8", errors="replace", timeout=60,
            )
            self.assertEqual(r2.returncode, 0, r2.stderr + r2.stdout)
            self.assertTrue(os.path.isfile(tex_p))


if __name__ == "__main__":
    unittest.main()
