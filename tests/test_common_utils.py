"""
Unit tests for DocumentConversion common utilities.
"""

import unittest
from DocumentConversion.core.bidi import is_rtl_language, contains_rtl_chars
from DocumentConversion.core.templates import get_twips, extract_margins, calculate_text_width_pt
from DocumentConversion.core.tex_utils import (
    replace_lyx_symbols, sanitize_pandoc_unsupported_math, extract_textcolor_spans,
    clean_path_quotes, fix_latex
)
from DocumentConversion.core.images import resolve_image_paths
from DocumentConversion.core.numbering import resolve_numbering


class TestCommonUtils(unittest.TestCase):

    def test_bidi_detection(self):
        self.assertTrue(is_rtl_language("hebrew"))
        self.assertTrue(is_rtl_language("arabic"))
        self.assertFalse(is_rtl_language("english"))

        self.assertTrue(contains_rtl_chars("שלום world"))
        self.assertFalse(contains_rtl_chars("Hello world 123!"))

    def test_twips_conversion(self):
        self.assertEqual(get_twips("1in"), 1440)
        self.assertEqual(get_twips("2.54cm"), 1440)
        self.assertEqual(get_twips("20pt"), 400)
        self.assertIsNone(get_twips("invalid"))

    def test_margin_extraction(self):
        tex = r"\usepackage[margin=2cm]{geometry}"
        margins = extract_margins(tex)
        self.assertEqual(margins['top'], 1134)
        self.assertEqual(margins['left'], 1134)

        width_pt = calculate_text_width_pt(margins)
        self.assertAlmostEqual(width_pt, (11906 - 1134 * 2) / 20.0)

    def test_lyx_symbols_replacement(self):
        tex = r"\begin{document}Temperature is 25\textcelsius{} and 180\textdegree.\end{document}"
        res = replace_lyx_symbols(tex)
        self.assertIn("°C", res)
        self.assertIn("°", res)

    def test_unsupported_math_sanitization(self):
        tex = r"\intop_{0}^{1} \nicefrac{1}{2} x dx"
        res = sanitize_pandoc_unsupported_math(tex)
        self.assertIn(r"\int_{0}^{1}", res)
        self.assertIn(r"\frac{1}{2}", res)

    def test_textcolor_spans_extraction(self):
        tex = r"This is \textcolor{blue}{important} and \textcolor{red}{critical}."
        cleaned, spans = extract_textcolor_spans(tex)
        self.assertEqual(cleaned, "This is important and critical.")
        self.assertEqual(spans, [("blue", "important"), ("red", "critical")])

    def test_numbering_markers(self):
        tex = r"\begin{equation}\label{eq:test}E=mc^2\end{equation} See \eqref{eq:test}."
        res = resolve_numbering(tex, apply_rtl=True)
        self.assertIn("EQMARKER", res)
        self.assertIn("REFMARKER", res)

    def test_clean_path_quotes(self):
        tex = r'\begin{document}\includegraphics[width=0.5\textwidth]{\string"C:/path with spaces/image\string".png}\end{document}'
        res = replace_lyx_symbols(tex)
        # Verify \string" inside \includegraphics is cleanly removed and NOT replaced by \textquotedbl{}
        self.assertNotIn(r"\textquotedbl{}", res)
        self.assertIn(r"\includegraphics[width=0.5\textwidth]{C:/path with spaces/image.png}", res)

    def test_resolve_image_paths_cleans_quotes(self):
        tex = r'\includegraphics{\textquotedbl{}C:/Users/test/img\textquotedbl{}.png}'
        res = resolve_image_paths(tex, r'C:/Users/test')
        self.assertNotIn(r"\textquotedbl{}", res)
        self.assertIn("C:/Users/test/img.png", res)

    def test_fix_latex_disables_esint(self):
        tex = r"\documentclass{article}\usepackage{amsmath}\usepackage{esint}\begin{document}test\end{document}"
        res = fix_latex(tex)
        self.assertIn(r"% \usepackage{esint}", res)

    def test_inject_text_colors_exact_spans(self):
        from DocumentConversion.converters.tex2docx.postprocessor import inject_text_colors
        xml = '<w:r><w:t xml:space="preserve">important message</w:t></w:r>'
        res = inject_text_colors(xml, [("blue", "important message")])
        self.assertIn('<w:color w:val="0000FF"/>', res)
        self.assertIn('>important message<', res)


if __name__ == "__main__":
    unittest.main()
