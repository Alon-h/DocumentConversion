"""
Unit tests for tex2docx preprocessing, BiDi safety, lxml colorization,
physics_macros expansion, and smart template selection.
"""

import os
import tempfile
import unittest

from DocumentConversion.core.bidi import (
    add_bidi_to_paragraphs,
    add_rtl_to_runs,
    strip_stray_bidi_for_ltr,
)
from DocumentConversion.core.tex_utils import (
    expand_physics_macros,
    transform_math_only,
    replace_latex_command,
)
from DocumentConversion.core.templates import select_smart_template, needs_numbered_section_template
from DocumentConversion.core.numbering import resolve_numbering
from DocumentConversion.converters.tex2docx.preprocessor import preprocess_tex, clean_standalone_tex
from DocumentConversion.converters.tex2docx.postprocessor import (
    inject_text_colors,
    inject_inline_toc,
    inject_universal_fields,
    center_figure_styles,
    fix_toc_styles,
    fix_rtl_math_border_boxes,
    separate_adjacent_tables,
    build_ipho_header_xml,
    build_review_header_xml,
    build_review_footer_xml,
)


class TestTex2Docx(unittest.TestCase):

    def test_english_auto_detection_before_preprocessing(self):
        """Regression test for Bug B1: English file with figures/refs must NOT get Hebrew prefixes."""
        tex = r"""
\documentclass{article}
\begin{document}
\section{Introduction}
See \figref{fig:1} and \eqref{eq:1}.
\begin{equation}\label{eq:1}
E = mc^2
\end{equation}
\begin{figure}
\caption{Sample plot}\label{fig:1}
\end{figure}
\end{document}
"""
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "en_sample.tex")
            with open(p, "w", encoding="utf-8") as f:
                f.write(tex)
            content, _, _, resolved_lang, resolved_style = preprocess_tex(p, lang="auto", style="auto", no_tikz=True)
            self.assertEqual(resolved_lang, "english")
            self.assertEqual(resolved_style, "general")
            self.assertIn("Figure ", content)
            self.assertNotIn("איור", content)

    def test_clean_standalone_tex_has_no_pandoc_markers(self):
        """Regression test for Bug B8: --to tex must never inject EQMARKER/CAPMARKER/UNNUMMARKERX."""
        tex = r"""
\documentclass{article}
\begin{document}
\section*{Unnumbered}
\begin{equation}\label{eq:e}
F = ma
\end{equation}
See \eqref{eq:e}.
\end{document}
"""
        with tempfile.TemporaryDirectory() as tmp:
            p = os.path.join(tmp, "sample.tex")
            with open(p, "w", encoding="utf-8") as f:
                f.write(tex)
            clean, _ = clean_standalone_tex(p)
            for marker in ("EQMARKER", "CAPMARKER", "REFMARKER", "UNNUMMARKERX", "LBLMARKER"):
                self.assertNotIn(marker, clean)

    def test_bidi_unstyled_para_and_pure_english_protection(self):
        """Regression test for Bug B4: create <w:pPr> on unstyled Hebrew para, skip pure-English para."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>פסקה עברית ללא תג מאפיינים</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>'
            '<w:r><w:t>Pure English paragraph inside Hebrew document.</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        patched = add_bidi_to_paragraphs(xml)
        # Exactly 1 <w:bidi/> (on the Hebrew paragraph, NOT on the pure English paragraph)
        self.assertEqual(patched.count("<w:bidi/>"), 1)

    def test_strip_stray_bidi_for_ltr(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>English text</w:t></w:r></w:p>'
            '<w:tbl><w:tblPr><w:bidiVisual/></w:tblPr></w:tbl>'
            '</w:body></w:document>'
        )
        cleaned = strip_stray_bidi_for_ltr(xml)
        self.assertNotIn("<w:bidi/>", cleaned)
        self.assertNotIn("<w:rtl/>", cleaned)
        self.assertNotIn("<w:bidiVisual/>", cleaned)

    def test_lxml_multi_run_colorize(self):
        """Regression test for Bug B11: colorizer works across split <w:r> runs via lxml."""
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p>'
            '<w:r><w:t>Hello </w:t></w:r>'
            '<w:r><w:t>red </w:t></w:r>'
            '<w:r><w:t>world!</w:t></w:r>'
            '</w:p></w:body></w:document>'
        )
        patched = inject_text_colors(xml, [("notered", "red world")])
        self.assertIn('w:val="FF1A1A"', patched)
        self.assertIn("Hello ", patched)
        self.assertIn("!", patched)

    def test_expand_physics_macros(self):
        tex = (
            r"\usepackage{physics_macros}" "\n"
            r"\begin{document}" "\n"
            r"The force $\v{F} = \pdv{U}{\v{r}} + \unitv{r} \dd t$ has energy 5 \MeV. "
            r"\note{check sign} and \en{English}." "\n"
            r"\wincgr{0.6}{fig.png}" "\n"
            r"\end{document}"
        )
        res = expand_physics_macros(tex)
        self.assertIn(r"\mathbf{F}", res)
        self.assertIn(r"\frac{\partial U}{\partial \mathbf{r}}", res)
        self.assertIn(r"\hat{\mathbf{r}}", res)
        self.assertIn(r"\mathrm{d} t", res)
        self.assertIn(r"\textcolor{notered}{\textbf{(check sign)}}", res)
        self.assertIn(r"\textenglish{English}", res)
        self.assertIn(r"\includegraphics[width=0.6\textwidth]{fig.png}", res)

    def test_transform_math_only_preserves_prose(self):
        tex = r"The function cos(x) in prose vs $cos(x) + \sin(y)$ in math."
        res = transform_math_only(tex, lambda m: m.replace("cos(", r"\cos("))
        self.assertIn("The function cos(x) in prose", res)
        self.assertIn(r"$\cos(x) + \sin(y)$", res)

    def test_smart_template_selection(self):
        numbered_tex = r"\begin{document}\section{Intro}Hello\end{document}"
        simple_tex = r"\begin{document}\section*{Intro}Hello\end{document}"
        self.assertTrue(needs_numbered_section_template(numbered_tex))
        self.assertFalse(needs_numbered_section_template(simple_tex))

        t_en = select_smart_template(numbered_tex, lang="english", style="general", explicit_template="auto")
        self.assertIsNotNone(t_en)
        self.assertTrue(t_en.endswith("template_english.docx"))

        t_simple = select_smart_template(simple_tex, lang="english", style="general", explicit_template="auto")
        self.assertIsNotNone(t_simple)
        self.assertTrue(t_simple.endswith("template_english.docx"))

        t_none = select_smart_template(numbered_tex, lang="english", style="general", explicit_template="none")
        self.assertIsNone(t_none)

        t_ipho = select_smart_template(simple_tex, lang="hebrew", style="ipho", explicit_template="auto")
        self.assertIsNotNone(t_ipho)
        self.assertTrue(t_ipho.endswith("template_ipho_hebrew.docx"))

    def test_inject_inline_toc_places_toc_after_title_with_rtl(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>כותרת</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>TOCMARKERX</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>פסקה ראשונה</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        res = inject_inline_toc(xml, apply_rtl=True)
        self.assertNotIn("TOCMARKERX", res)
        self.assertIn("תוכן עניינים", res)
        self.assertIn("<w:bidi/>", res)
        self.assertIn("<w:rtl/>", res)
        self.assertLess(res.find("כותרת"), res.find("תוכן עניינים"))
        self.assertLess(res.find("תוכן עניינים"), res.find("פסקה ראשונה"))

    def test_pull_section_label_inside_heading(self):
        tex = "\\begin{document}\n\\section{מבוא}\\label{sec:intro}\nפסקה ראשונה.\n\\end{document}"
        res = resolve_numbering(tex, apply_rtl=True)
        self.assertRegex(res, r"\\section\{מבוא\s+LBLMARKERBKMK_sec_introX\s*\}")

    def test_separate_adjacent_tables_inserts_spacer(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>'
            '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>'
        )
        res = separate_adjacent_tables(xml)
        self.assertIn("</w:tbl><w:p><w:pPr><w:spacing", res)

    def test_olympiad_header_and_footer_builders(self):
        ipho_hdr = build_ipho_header_xml(
            {
                "qprefix": "Q",
                "qnumber": "4",
                "languagever": "עברית",
                "examtype": "תאוריה",
                "olympiadname": "האולימפיאדה הישראלית לפיזיקה",
            },
            apply_rtl=True,
        ).decode("utf-8")
        self.assertIn("Q4-", ipho_hdr)
        self.assertIn("PAGE", ipho_hdr)
        self.assertIn("תאוריה", ipho_hdr)
        self.assertIn("<w:bidiVisual/>", ipho_hdr)
        rev_hdr = build_review_header_xml({"org": "Israeli Physics Olympiad", "title": "Continuum Mechanics"}, apply_rtl=False).decode("utf-8")
        self.assertIn("Continuum Mechanics", rev_hdr)
        self.assertIn("Israeli Physics Olympiad", rev_hdr)
        rev_ftr = build_review_footer_xml().decode("utf-8")
        self.assertIn("PAGE", rev_ftr)
        self.assertIn("<w:tblGrid>", ipho_hdr)
        self.assertIn('w:type="dxa"', ipho_hdr)
        self.assertTrue(ipho_hdr.rstrip().endswith("</w:p></w:hdr>"))
        self.assertIn("<w:tblGrid>", rev_hdr)
        self.assertTrue(rev_hdr.rstrip().endswith("</w:p></w:hdr>"))

    def test_secnumdepth_suppresses_heading_numbering(self):
        tex1 = "\\setcounter{secnumdepth}{-2}\n\\begin{document}\n\\section{Question 1}\n\\end{document}"
        self.assertFalse(needs_numbered_section_template(tex1))
        res1 = resolve_numbering(tex1, apply_rtl=False)
        self.assertIn("UNNUMMARKERX", res1)

        tex2 = "\\setcounter{secnumdepth}{-1}\n\\begin{document}\n\\subsection{Sub}\n\\end{document}"
        self.assertFalse(needs_numbered_section_template(tex2))
        res2 = resolve_numbering(tex2, apply_rtl=True)
        self.assertIn("UNNUMMARKERX", res2)

    def test_toc_heading_unnumbered_and_rtl_toc_styles(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>TOCMARKERX</w:t></w:r></w:p></w:body></w:document>'
        )
        toc_doc = inject_inline_toc(xml, apply_rtl=True)
        self.assertIn('w:numId w:val="0"', toc_doc)
        self.assertIn('w:outlineLvl w:val="9"', toc_doc)

        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:basedOn w:val="Heading1"/></w:style>'
            '</w:styles>'
        )
        fixed_styles = fix_toc_styles(styles_xml, apply_rtl=True)
        self.assertIn('w:styleId="TOC1"', fixed_styles)
        self.assertIn('w:styleId="TOC3"', fixed_styles)
        self.assertIn("<w:bidi/>", fixed_styles)
        self.assertIn('w:numId w:val="0"', fixed_styles)

    def test_fix_rtl_math_border_boxes(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            '<w:body>'
            '<w:p><m:oMathPara><m:oMath><m:borderBox><m:e><m:r><m:t>יון Na+</m:t></m:r></m:e></m:borderBox></m:oMath></m:oMathPara></w:p>'
            '<w:p><m:oMathPara><m:oMath><m:borderBox><m:e><m:r><m:t>x=1</m:t></m:r></m:e></m:borderBox></m:oMath></m:oMathPara></w:p>'
            '</w:body></w:document>'
        )
        patched = fix_rtl_math_border_boxes(xml, apply_rtl=True)
        self.assertEqual(patched.count("borderBox"), 2)  # Only the pure-Latin <m:borderBox> remains
        self.assertIn("<w:tbl>", patched)
        self.assertIn("יון Na+", patched)

    def test_fix_toc_styles_strict_ooxml_child_order(self):
        from lxml import etree
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="TOC1"><w:pPr><w:spacing w:after="100"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="TOC2"><w:pPr><w:ind w:left="220"/></w:pPr></w:style>'
            '</w:styles>'
        )
        fixed = fix_toc_styles(styles_xml, apply_rtl=True)
        root = etree.fromstring(fixed.encode("utf-8"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for sid in ("TOC1", "TOC2", "TOC3"):
            ppr = root.xpath(f'//w:style[@w:styleId="{sid}"]/w:pPr', namespaces=ns)[0]
            tags = [ch.tag.split("}")[-1] for ch in ppr]
            self.assertIn("bidi", tags)
            self.assertIn("spacing", tags)
            self.assertLess(tags.index("bidi"), tags.index("spacing"), f"{sid} <w:bidi> must precede <w:spacing>: {tags}")

    def test_inject_universal_fields_strips_section_number_run_on_unnum(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p>'
            '<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'
            '<w:r><w:rPr><w:rStyle w:val="SectionNumber"/></w:rPr><w:t>1.1</w:t></w:r>'
            '<w:r><w:tab/></w:r>'
            '<w:r><w:t>UNNUMMARKERX נגזרת חלקית</w:t></w:r>'
            '</w:p></w:body></w:document>'
        )
        patched = inject_universal_fields(xml, apply_rtl=True, use_template=True, bookmark_id_start=1)
        self.assertNotIn("SectionNumber", patched)
        self.assertNotIn("UNNUMMARKERX", patched)
        self.assertNotIn("<w:tab/>", patched)
        self.assertIn('w:numId w:val="0"', patched)
        self.assertIn("נגזרת חלקית", patched)

    def test_center_figure_styles_sets_jc_center(self):
        from lxml import etree
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="Figure"/>'
            '<w:style w:type="paragraph" w:styleId="CaptionedFigure"><w:pPr><w:jc w:val="left"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="ImageCaption"/>'
            '<w:style w:type="paragraph" w:styleId="Caption"/>'
            '</w:styles>'
        )
        centered = center_figure_styles(styles_xml)
        root = etree.fromstring(centered.encode("utf-8"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        for sid in ("Figure", "CaptionedFigure", "ImageCaption", "Caption"):
            jc_vals = root.xpath(f'//w:style[@w:styleId="{sid}"]/w:pPr/w:jc/@w:val', namespaces=ns)
            self.assertEqual(jc_vals, ["center"], f"{sid} not centered: {jc_vals}")


if __name__ == "__main__":
    unittest.main()
