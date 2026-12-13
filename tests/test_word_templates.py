"""
Tests for template-driven Word styling, tokenized template headers,
DocumentConversion_BuildingBlocks.dotx, and declarative custom YAML styles.
"""

import os
import tempfile
import unittest
import zipfile

from lxml import etree

from DocumentConversion.config import TEMPLATES_DIR, W
from DocumentConversion.core.docx_utils import parse_xml, serialize_xml, parse_styles_catalog, get_para_text
from DocumentConversion.core.lang_detect import detect_style, detect_docx_style
from DocumentConversion.core.template_builder import (
    BUILDING_BLOCKS_FILENAME,
    install_word_building_blocks,
    _make_two_row_box_table_style,
    _make_paragraph_style,
    upsert_style,
    detect_default_table_style,
)
from DocumentConversion.converters.tex2docx.converter import convert as tex2docx_convert
from DocumentConversion.converters.docx2tex.converter import convert as docx2tex_convert
from DocumentConversion.converters.tex2docx.postprocessor import substitute_xml_placeholders


class TestWordTemplates(unittest.TestCase):

    def test_bundled_templates_have_named_styles_and_tokens(self):
        # General templates have EquationNumbered
        for tname in ("template_english.docx", "template_hebrew.docx"):
            with zipfile.ZipFile(os.path.join(TEMPLATES_DIR, tname)) as z:
                cat = parse_styles_catalog(z.read("word/styles.xml").decode("utf-8"))
                self.assertIn("EquationNumbered", cat)

        # Review templates have Review_* table + paragraph styles + header tokens
        for tname in ("template_review_english.docx", "template_review_hebrew.docx"):
            with zipfile.ZipFile(os.path.join(TEMPLATES_DIR, tname)) as z:
                cat = parse_styles_catalog(z.read("word/styles.xml").decode("utf-8"))
                for sid in (
                    "EquationNumbered", "Review_Title", "Review_Subtitle",
                    "Review_SummaryBox", "Review_ExampleBox", "Review_IdeaBox",
                    "Review_RemarkBox", "Review_WarningBox",
                ):
                    self.assertIn(sid, cat, f"{sid} missing in {tname}")
                hdr = z.read("word/header1.xml").decode("utf-8")
                self.assertIn("{{TITLE}}", hdr)
                self.assertIn("{{ORG}}", hdr)
                self.assertIn("word/footer1.xml", z.namelist())

        # IPhO template has IPhO_* paragraph, char, table styles + header tokens
        with zipfile.ZipFile(os.path.join(TEMPLATES_DIR, "template_ipho_hebrew.docx")) as z:
            cat = parse_styles_catalog(z.read("word/styles.xml").decode("utf-8"))
            for sid in (
                "EquationNumbered", "IPhO_Title", "IPhO_Part", "IPhO_Solution",
                "IPhO_UnassignedPts", "IPhO_QuestionBoxTable",
                "IPhO_RubricRed", "IPhO_RubricBlue", "IPhO_RubricGray",
                "IPhO_RubricSectionRed", "IPhO_RubricSectionBlue", "IPhO_RubricSectionGray",
            ):
                self.assertIn(sid, cat, f"{sid} missing in template_ipho_hebrew.docx")
            hdr = z.read("word/header1.xml").decode("utf-8")
            for tok in ("{{QPREFIX}}", "{{QNUMBER}}", "{{LANGUAGEVER}}", "{{EXAMTYPE}}", "{{OLYMPIADNAME}}"):
                self.assertIn(tok, hdr)

    def test_building_blocks_dotx_and_installer(self):
        dotx_path = os.path.join(TEMPLATES_DIR, BUILDING_BLOCKS_FILENAME)
        self.assertTrue(os.path.isfile(dotx_path))
        with zipfile.ZipFile(dotx_path) as z:
            names = z.namelist()
            self.assertIn("word/glossary/document.xml", names)
            self.assertIn("word/glossary/styles.xml", names)
            self.assertIn("word/glossary/_rels/document.xml.rels", names)

            ct = z.read("[Content_Types].xml").decode("utf-8")
            self.assertIn("wordprocessingml.template.main+xml", ct)
            self.assertIn("wordprocessingml.document.glossary+xml", ct)

            gdoc = z.read("word/glossary/document.xml").decode("utf-8")
            for expected_block in (
                "Numbered Equation",
                "IPhO Question Box (Hebrew)",
                "IPhO Marking Scheme (Hebrew)",
                "Review - Example Box",
                "Review - Summary Box (Hebrew)",
            ):
                self.assertIn(expected_block, gdoc)

        # Install / uninstall into a temp directory (never touch user's real AppData in tests)
        with tempfile.TemporaryDirectory() as tmp:
            installed = install_word_building_blocks(target_dir=tmp, uninstall=False)
            self.assertTrue(os.path.isfile(installed))
            removed = install_word_building_blocks(target_dir=tmp, uninstall=True)
            self.assertFalse(os.path.exists(removed))

    def test_substitute_xml_placeholders_handles_split_runs(self):
        xml = (
            b'<?xml version="1.0" encoding="utf-8"?>'
            b'<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            b'<w:p><w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>{{TI</w:t></w:r>'
            b'<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>TLE}}</w:t></w:r>'
            b'<w:r><w:t xml:space="preserve"> - p.</w:t></w:r>'
            b'<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            b'<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            b'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
            b'</w:p></w:hdr>'
        )
        out = substitute_xml_placeholders(xml, {"TITLE": "Magnetism"}).decode("utf-8")
        out_root = parse_xml(out)
        para_text = get_para_text(next(out_root.iter(W("p"))))
        self.assertIn("Magnetism - p.", para_text)
        self.assertNotIn("{{TITLE}}", out)
        self.assertIn("PAGE", out)
        self.assertIn('w:val="FF0000"', out)

    def test_template_red_outline_edit_drives_output_and_roundtrips(self):
        """User edits Review_ExampleBox border & header border to RED in template -> output turns RED."""
        with tempfile.TemporaryDirectory() as tmp:
            custom_tpl = os.path.join(tmp, "my_red_review.docx")
            orig_tpl = os.path.join(TEMPLATES_DIR, "template_review_english.docx")

            with zipfile.ZipFile(orig_tpl, "r") as zin, zipfile.ZipFile(custom_tpl, "w") as zout:
                for item in zin.namelist():
                    data = zin.read(item)
                    if item == "word/styles.xml":
                        s = data.decode("utf-8")
                        # Change Review_ExampleBox green 057855 -> bright RED FF0000
                        root = parse_xml(s)
                        for st in root.findall(W("style")):
                            if st.get(W("styleId")) == "Review_ExampleBox":
                                for el in st.iter():
                                    for attr in (W("color"), W("fill")):
                                        if el.get(attr) == "057855":
                                            el.set(attr, "FF0000")
                        data = serialize_xml(root)
                    elif item == "word/header1.xml":
                        s = data.decode("utf-8").replace('w:color="5A6678"', 'w:color="FF0000"')
                        data = s.encode("utf-8")
                    zout.writestr(item, data)

            tex_in = os.path.join(tmp, "review_in.tex")
            with open(tex_in, "w", encoding="utf-8") as f:
                f.write(
                    r"""\documentclass[11pt]{article}
\usepackage{olympiad_review}
\reviewtitle{Red Outline Test}
\reviewsubtitle{Template Inheritance}
\revieworg{Custom Org}
\begin{document}
\makereviewtitle
\section{Basics}
\begin{examplebox}{Red Box Example}
Check template border inheritance.
\end{examplebox}
\end{document}
"""
                )

            docx_out = os.path.join(tmp, "review_out.docx")
            tex2docx_convert(tex_in, docx_out, lang="english", style="review", template_path=custom_tpl, no_tikz=True)

            with zipfile.ZipFile(docx_out) as z:
                doc_xml = z.read("word/document.xml").decode("utf-8")
                styles_xml = z.read("word/styles.xml").decode("utf-8")
                hdr_xml = z.read("word/header1.xml").decode("utf-8")

            # 1. Output references named Table Style & Paragraph Styles (NO inline green overrides!)
            self.assertIn('w:tblStyle w:val="Review_ExampleBox"', doc_xml)
            self.assertIn('w:pStyle w:val="Review_Title"', doc_xml)
            self.assertIn('w:pStyle w:val="Review_Subtitle"', doc_xml)
            self.assertNotIn('w:fill="057855"', doc_xml)
            self.assertNotIn('w:fill="ECFAF4"', doc_xml)

            # 2. Custom red border from modified template is preserved in styles.xml & header1.xml
            self.assertIn('w:color="FF0000"', styles_xml)
            self.assertIn('w:color="FF0000"', hdr_xml)
            self.assertIn("Red Outline Test", hdr_xml)
            self.assertIn("Custom Org", hdr_xml)
            self.assertNotIn("{{TITLE}}", hdr_xml)

            # 3. Round-trip docx -> tex still detects review style & examplebox cleanly!
            self.assertEqual(detect_docx_style(docx_out), "review")
            tex_rt = os.path.join(tmp, "review_rt.tex")
            docx2tex_convert(docx_out, tex_rt, lang="auto", style="auto")
            with open(tex_rt, encoding="utf-8") as f:
                rt_src = f.read()
            self.assertIn(r"\begin{examplebox}{Red Box Example}", rt_src)

    def test_ipho_template_driven_styles_and_header_tokens(self):
        with tempfile.TemporaryDirectory() as tmp:
            tex_in = os.path.join(tmp, "ipho_in.tex")
            with open(tex_in, "w", encoding="utf-8") as f:
                f.write(
                    r"""\documentclass{article}
\usepackage{ipho_olympiad_style}
\usepackage{hebrew_settings}
\qprefix{T}
\qnumber{3}
\examtype{ניסוי}
\setrubriccolor{blue}
\begin{document}
\iphoTitle{בעיה לדוגמה}
\iphoPart{שדה מגנטי}
\iphoqbox{2}{מצא את השדה.}
\begin{iphoSolution}
פתרון מלא.
\end{iphoSolution}
\begin{iphomarkingscheme}
\iphomarksection{שיטה א}
\iphomarkitem{ביטוי נכון}{2.0}
\end{iphomarkingscheme}
\end{document}
"""
                )

            docx_out = os.path.join(tmp, "ipho_out.docx")
            tex2docx_convert(tex_in, docx_out, lang="hebrew", style="ipho", no_tikz=True)

            with zipfile.ZipFile(docx_out) as z:
                doc_xml = z.read("word/document.xml").decode("utf-8")
                hdr_xml = z.read("word/header1.xml").decode("utf-8")

            self.assertIn('w:pStyle w:val="IPhO_Title"', doc_xml)
            self.assertIn('w:pStyle w:val="IPhO_Part"', doc_xml)
            self.assertIn('w:pStyle w:val="IPhO_Solution"', doc_xml)
            self.assertIn('w:tblStyle w:val="IPhO_QuestionBoxTable"', doc_xml)
            self.assertIn('w:tblStyle w:val="IPhO_RubricBlue"', doc_xml)
            self.assertIn('w:pStyle w:val="IPhO_RubricSectionBlue"', doc_xml)
            self.assertIn("T3-", hdr_xml)
            self.assertIn("ניסוי", hdr_xml)
            self.assertNotIn("{{QNUMBER}}", hdr_xml)

            tex_rt = os.path.join(tmp, "ipho_rt.tex")
            docx2tex_convert(docx_out, tex_rt, lang="auto", style="auto")
            with open(tex_rt, encoding="utf-8") as f:
                rt_src = f.read()
            self.assertIn(r"\iphoTitle{בעיה לדוגמה}", rt_src)
            self.assertIn(r"\iphoPart{שדה מגנטי}", rt_src)
            self.assertIn(r"\iphoqbox[A.1]{2}", rt_src)
            self.assertIn(r"\begin{iphoSolution}", rt_src)
            self.assertIn(r"\begin{iphomarkingscheme}", rt_src)
            self.assertIn(r"\setrubriccolor{blue}", rt_src)

    def test_declarative_custom_yaml_style_roundtrip(self):
        with tempfile.TemporaryDirectory() as tmp:
            # 1. Build a custom .docx template with Lab_TheoremBox & Lab_KeyPoint
            tpl_path = os.path.join(tmp, "template_lab_notes_english.docx")
            with zipfile.ZipFile(os.path.join(TEMPLATES_DIR, "template_english.docx"), "r") as zin, \
                 zipfile.ZipFile(tpl_path, "w") as zout:
                for item in zin.namelist():
                    data = zin.read(item)
                    if item == "word/styles.xml":
                        sroot = parse_xml(data)
                        bt = detect_default_table_style(sroot)
                        upsert_style(sroot, _make_two_row_box_table_style(
                            "Lab_TheoremBox", "Lab Theorem Box",
                            border_color="9333EA", title_bg="9333EA", body_bg="FAF5FF",
                            based_on=bt,
                        ))
                        upsert_style(sroot, _make_paragraph_style(
                            "Lab_KeyPoint", "Lab Key Point",
                            bold=True, color="9333EA",
                        ))
                        data = serialize_xml(sroot)
                    zout.writestr(item, data)

            # 2. Declare lab_notes.yaml next to the document
            yaml_path = os.path.join(tmp, "lab_notes.yaml")
            with open(yaml_path, "w", encoding="utf-8") as f:
                f.write(
                    """name: lab_notes
latex_package: lab_notes
template: template_lab_notes_{lang}.docx
boxes:
  - latex_env: theorembox
    word_table_style: Lab_TheoremBox
    has_title: true
    numbered: true
    within_section: true
    title_prefix_en: "Theorem"
paragraphs:
  - latex_cmd: keypoint
    word_style: Lab_KeyPoint
"""
                )

            tex_in = os.path.join(tmp, "notes.tex")
            with open(tex_in, "w", encoding="utf-8") as f:
                f.write(
                    r"""\documentclass{article}
\usepackage{lab_notes}
\begin{document}
\section{Gauss Law}
\begin{theorembox}{Divergence Identity}
Flux equals enclosed charge divided by permittivity.
\end{theorembox}
\keypoint{Always choose a symmetric Gaussian surface.}
\end{document}
"""
                )

            self.assertEqual(detect_style(tex_in), "lab_notes")
            docx_out = os.path.join(tmp, "notes.docx")
            tex2docx_convert(tex_in, docx_out, lang="auto", style=detect_style(tex_in), no_tikz=True)

            with zipfile.ZipFile(docx_out) as z:
                doc_xml = z.read("word/document.xml").decode("utf-8")
            self.assertIn('w:tblStyle w:val="Lab_TheoremBox"', doc_xml)
            self.assertIn('w:pStyle w:val="Lab_KeyPoint"', doc_xml)

            self.assertEqual(detect_style(docx_out), "lab_notes")
            tex_rt = os.path.join(tmp, "notes_rt.tex")
            docx2tex_convert(docx_out, tex_rt, lang="auto", style="lab_notes")
            with open(tex_rt, encoding="utf-8") as f:
                rt_src = f.read()
            self.assertIn(r"\usepackage{lab_notes}", rt_src)
            self.assertIn(r"\begin{theorembox}{Divergence Identity}", rt_src)
            self.assertIn(r"\keypoint{Always choose a symmetric Gaussian surface.}", rt_src)


if __name__ == "__main__":
    unittest.main()
