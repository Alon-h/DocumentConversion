"""
Unit tests for docx2tex converter functions:
_fix_math, _fix_hebrew, and _fix_structure.
"""

import os
import tempfile
import unittest
import zipfile
from DocumentConversion.converters.docx2tex.converter import (
    _fix_math,
    _fix_unicode_math,
    _fix_hebrew,
    _fix_structure,
    _fix_preamble,
    _clean_unicode_section_labels,
    _convert_image_width_to_textwidth,
    _extract_inline_images_and_captions,
    extract_docx_primary_font,
    extract_docx_margins_latex,
)


class TestDocx2Tex(unittest.TestCase):

    def test_fix_math_redundant_text(self):
        # Single variables and numbers stripped of \text{}
        self.assertEqual(_fix_math(r"$E = \text{m} \text{c}^{2}$"), r"$E = m c^{2}$")
        self.assertEqual(_fix_math(r"$\text{x} + \text{1} = \text{2}$"), r"$x + 1 = 2$")
        self.assertEqual(_fix_math(r"$\text{\alpha} = \text{3.14}$"), r"$\alpha = 3.14$")
        self.assertEqual(_fix_math(r"$x \text{} + y$"), r"$x  + y$")

        # Multi-letter English words and Hebrew text in \text{} preserved
        self.assertIn(r"\text{for}", _fix_math(r"$\text{for} x > 0$"))
        self.assertIn(r"\text{if}", _fix_math(r"$\text{if} x = 0$"))
        self.assertIn(r"\text{שלום}", _fix_math(r"$\text{שלום}$"))

    def test_fix_math_delimiters(self):
        # Simplify \left( and \right) around single variables / simple tokens
        self.assertEqual(_fix_math(r"\left( x \right)"), r"(x)")
        self.assertEqual(_fix_math(r"\left( 1 \right)"), r"(1)")
        self.assertEqual(_fix_math(r"\left( \theta \right)"), r"(\theta)")
        self.assertEqual(_fix_math(r"\left( s_i \right)"), r"(s_i)")
        self.assertEqual(_fix_math(r"\left[ k \right]"), r"[k]")

        # Preserve tall delimiters like fractions
        self.assertEqual(_fix_math(r"\left( \frac{a}{b} \right)"), r"\left( \frac{a}{b} \right)")

    def test_fix_math_cleanup(self):
        # Operators normalized
        self.assertEqual(_fix_math(r"\operatorname{sin}(x)"), r"\sin(x)")
        self.assertEqual(_fix_math(r"\operatorname{cos}(x)"), r"\cos(x)")

        # Double curly braces
        self.assertEqual(_fix_math(r"x_{{i}} + y^{{2}}"), r"x_{i} + y^{2}")

        # Phantoms and zero hspaces
        self.assertEqual(_fix_math(r"a \phantom{} b"), r"a  b")
        self.assertEqual(_fix_math(r"a \hspace{0pt} b"), r"a  b")
        self.assertEqual(_fix_math(r"a \hspace{} b"), r"a  b")

    def test_fix_hebrew_inline_english(self):
        tex = r"\begin{document}" + "\n" + r"המודל נקרא Ising model והוא הוצע בשנת 1920 על ידי Ernst Ising." + "\n" + r"\end{document}"
        res = _fix_hebrew(tex, "hebrew")
        self.assertIn(r"\textenglish{Ising model}", res)
        self.assertIn(r"\textenglish{Ernst Ising}", res)
        self.assertIn("1920", res)
        self.assertNotIn(r"\textenglish{1920}", res)

    def test_fix_hebrew_protected_tags(self):
        tex = (
            r"\begin{document}" + "\n"
            r"\textbf{המודל של Ising} מוגדר לפי המשוואה $H = -\sum J_{ij} s_i s_j$ וראו \cite{ising1925} ו-\ref{sec:1}."
            "\n" + r"\end{document}"
        )
        res = _fix_hebrew(tex, "hebrew")
        # Ensure LaTeX tags and commands are not broken
        self.assertIn(r"\textbf{המודל של \textenglish{Ising}}", res)
        self.assertIn(r"$H = -\sum J_{ij} s_i s_j$", res)
        self.assertIn(r"\cite{ising1925}", res)
        self.assertIn(r"\ref{sec:1}", res)

    def test_fix_hebrew_punctuation(self):
        # Leading punctuation on Hebrew line
        tex1 = r"\begin{document}" + "\n" + r"?מהי התשובה הנכונה" + "\n" + r"\end{document}"
        res1 = _fix_hebrew(tex1, "hebrew")
        self.assertIn("מהי התשובה הנכונה?", res1)

        tex2 = r"\begin{document}" + "\n" + r".זהו מודל פשוט" + "\n" + r"\end{document}"
        res2 = _fix_hebrew(tex2, "hebrew")
        self.assertIn("זהו מודל פשוט.", res2)

        # List item leading punctuation
        tex3 = r"\begin{document}" + "\n" + r"\item ?מדוע המערכת אינה יציבה" + "\n" + r"\end{document}"
        res3 = _fix_hebrew(tex3, "hebrew")
        self.assertIn(r"\item מדוע המערכת אינה יציבה?", res3)

        # Punctuation before inline English at sentence end
        tex4 = r"\begin{document}" + "\n" + r"המודל נקרא .Ising model" + "\n" + r"\end{document}"
        res4 = _fix_hebrew(tex4, "hebrew")
        self.assertIn(r"המודל נקרא \textenglish{Ising model}.", res4)

    def test_fix_hebrew_unwrap_rl(self):
        # Redundant \RL and \texthebrew unwrapped cleanly
        tex1 = r"\begin{document}" + "\n" + r"\RL{\ul{וודקה}}" + "\n" + r"\end{document}"
        res1 = _fix_hebrew(tex1, "hebrew")
        self.assertNotIn(r"\RL", res1)
        self.assertIn(r"\ul{וודקה}", res1)

        # Split math across \RL blocks reconnected cleanly
        tex2 = r"\begin{document}" + "\n" + r"\RL{אתנול (}\(C_{2}H_{5}OH\)\RL{) הוא נוזל שקוף}" + "\n" + r"\end{document}"
        res2 = _fix_hebrew(tex2, "hebrew")
        self.assertNotIn(r"\RL", res2)
        self.assertIn(r"אתנול (\(C_{2}H_{5}OH\)) הוא נוזל שקוף", res2)

        # Counter macro preserved intact without corrupting into \textenglish
        tex3 = r"\begin{document}" + "\n" + r"\def\labelenumi{\arabic{enumi}.}" + "\n" + r"\item מים" + "\n" + r"\end{document}"
        res3 = _fix_hebrew(tex3, "hebrew")
        self.assertIn(r"\def\labelenumi{\arabic{enumi}.}", res3)
        self.assertNotIn(r"\textenglish{enumi}", res3)

        # \LR converted to \textenglish or unwrapped if math
        tex4 = r"\begin{document}" + "\n" + r"תוכנת \LR{Capstone} ומשתנה \LR{\(x\)}" + "\n" + r"\end{document}"
        res4 = _fix_hebrew(tex4, "hebrew")
        self.assertIn(r"\textenglish{Capstone}", res4)
        self.assertIn(r"\(x\)", res4)
        self.assertNotIn(r"\LR", res4)

    def test_fix_structure_hypertargets(self):
        tex1 = r"\hypertarget{sec:intro}{%" + "\n" + r"\section{מבוא}\label{sec:intro}}"
        res1 = _fix_structure(tex1)
        self.assertEqual(res1, "\\section{מבוא}\n\\label{sec:intro}")

        tex2 = r"\hypertarget{sec:method}{\subsection{שיטה}}"
        res2 = _fix_structure(tex2)
        self.assertEqual(res2, "\\subsection{שיטה}\n\\label{sec:method}")

        tex3 = r"\hypertarget{lbl:test}{}"
        res3 = _fix_structure(tex3)
        self.assertEqual(res3, r"\label{lbl:test}")

    def test_fix_structure_media_paths(self):
        tex1 = r"\includegraphics{media\image1.png}"
        res1 = _fix_structure(tex1)
        self.assertEqual(res1, "\\begin{center}\n\\includegraphics{media/image1.png}\n\\end{center}")

        tex2 = r"\includegraphics[width=0.8\textwidth]{C:/Users/Alon/docs/media/diagram.png}"
        res2 = _fix_structure(tex2)
        self.assertEqual(res2, "\\begin{center}\n\\includegraphics[width=0.8\\textwidth]{media/diagram.png}\n\\end{center}")

    def test_clean_unicode_section_labels(self):
        tex = (
            "\\section{חלק א}\\label{ux5d7ux5dcux5e7-ux5d0}\n"
            "\\subsection{סעיף ב}\\label{ux5e1ux5e2ux5d9ux5e3-ux5d1}\n"
            "ראו \\ref{ux5d7ux5dcux5e7-ux5d0} ו-\\hyperref[ux5e1ux5e2ux5d9ux5e3-ux5d1]{כאן}."
        )
        res = _clean_unicode_section_labels(tex)
        self.assertNotIn("ux5d7", res)
        self.assertIn(r"\label{sec:1}", res)
        self.assertIn(r"\label{subsec:1}", res)
        self.assertIn(r"\ref{sec:1}", res)
        self.assertIn(r"\hyperref[subsec:1]", res)

    def test_convert_image_width_to_textwidth(self):
        opts = "[width=3.25in,height=2.1in]"
        res = _convert_image_width_to_textwidth(opts, body_width_in=6.5)
        self.assertEqual(res, "[width=0.50\\textwidth]")
        self.assertNotIn("height=", res)

    def test_extract_inline_images_and_captions(self):
        # 1) Inline image in section heading extracted + caption below wrapped in figure
        tex = (
            "\\section[ניסוי הוודקה]{\\texorpdfstring{\\protect\\includegraphics[width=0.40\\textwidth]{media/img1.png}}{}ניסוי הוודקה}\n\n"
            "\\includegraphics[width=0.60\\textwidth]{media/img2.png}\n\n"
            "\\begin{quote}\nאיור 1: גרף צפיפות\n\\end{quote}"
        )
        res = _extract_inline_images_and_captions(tex)
        self.assertIn("\\section{ניסוי הוודקה}", res)
        self.assertNotIn("\\texorpdfstring", res)
        self.assertIn("\\begin{center}\n\\includegraphics[width=0.40\\textwidth]{media/img1.png}\n\\end{center}", res)
        self.assertIn("\\begin{figure}[htbp]\n\\centering\n\\includegraphics[width=0.60\\textwidth]{media/img2.png}\n\\caption{גרף צפיפות}\n\\end{figure}", res)

    def test_extract_docx_primary_font(self):
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:style w:type="paragraph" w:styleId="Normal">'
            '<w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria" w:cs="Narkisim"/></w:rPr>'
            '</w:style></w:styles>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            dp = os.path.join(tmp, "sample.docx")
            with zipfile.ZipFile(dp, "w") as zout:
                zout.writestr("word/styles.xml", styles_xml)
            self.assertEqual(extract_docx_primary_font(dp, is_rtl=False), "Cambria")
            self.assertEqual(extract_docx_primary_font(dp, is_rtl=True), "Narkisim")

            # Verify AutoFakeBold, Ligatures=TeX, options-before-font, and hidelinks in _fix_preamble
            pre = _fix_preamble(r"\documentclass{article}\begin{document}שלום\end{document}", "hebrew", docx_path=dp)
            self.assertIn(r"\usepackage[hidelinks]{hyperref}", pre)
            self.assertIn(r"\setmainfont[Script=Hebrew,Ligatures=TeX,AutoFakeBold=2.5]{Narkisim}", pre)

    def test_clean_unicode_section_labels_with_dots(self):
        tex = r"\section{חלק א (0.5)}\label{ux5d7ux5dc-0.5}"
        res = _clean_unicode_section_labels(tex)
        self.assertEqual(res, r"\section{חלק א (0.5)}\label{sec:1}")

    def test_extract_nested_caption_above_image(self):
        tex = (
            "\\textbf{\\ul{תרשים 1.1: זווית המטוטלת עבור אורך של }}\\(\\mathbf{62.4\\,[cm]}\\)\n\n"
            "\\includegraphics[width=0.95\\textwidth]{media/image1.png}"
        )
        res = _extract_inline_images_and_captions(tex)
        self.assertIn("\\begin{figure}[htbp]", res)
        self.assertIn("\\caption{זווית המטוטלת עבור אורך של \\(\\mathbf{62.4\\,[cm]}\\)}", res)

    def test_extract_docx_margins_and_preamble_geometry(self):
        doc_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p>'
            '<w:sectPr><w:pgMar w:top="1134" w:right="1701" w:bottom="1134" w:left="1701"/></w:sectPr>'
            '</w:body></w:document>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            dp = os.path.join(tmp, "margins.docx")
            with zipfile.ZipFile(dp, "w") as zout:
                zout.writestr("word/document.xml", doc_xml)
            geom = extract_docx_margins_latex(dp)
            self.assertIn("top=2.00cm", geom)
            self.assertIn("left=3.00cm", geom)
            pre = _fix_preamble(r"\documentclass{article}\begin{document}Hello\end{document}", "english", docx_path=dp)
            self.assertIn(geom, pre)

    def test_unicode_math_normalization_and_prose_preservation(self):
        tex = (
            "\\documentclass{article}\n\\begin{document}\n"
            "In prose we mention cos(theta) while the equation gives 𝑢 = 1/𝑟₀, 𝜃′ = ℎ² − 1.\n"
            "And inside math $cos(x)$ is converted.\n"
            "\\end{document}\n"
        )
        res = _fix_unicode_math(_fix_math(tex))
        self.assertIn("we mention cos(theta)", res)
        self.assertIn(r"$\cos(x)$", res)
        for bad_ch in ("𝑢", "𝜃", "ℎ", "²", "″", "′", "−", "₀"):
            self.assertNotIn(bad_ch, res, f"Unicode math char {bad_ch!r} should be normalized")
        self.assertIn(r"\theta", res)
        self.assertIn("^{2}", res)
        self.assertIn("_{0}", res)


if __name__ == "__main__":
    unittest.main()
