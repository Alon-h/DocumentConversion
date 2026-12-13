"""
Unit tests for Olympiad Review (olympiad_review.sty v1.1) conversion handlers.
"""

import unittest

from DocumentConversion.custom_styles.review.tex2docx import preprocess_review_tex, patch_review_docx_xml
from DocumentConversion.custom_styles.review.docx2tex import postprocess_review_tex_from_docx


class TestReviewStyles(unittest.TestCase):

    def test_preprocess_review_english_boxes_and_counters(self):
        tex = r"""
\reviewtitle{Continuum Elasticity}
\reviewsubtitle{Olympiad Review}
\begin{document}
\makereviewtitle
\section{Strain Tensor}
\begin{summarybox}{Key Formulas}
$\varepsilon_{ij} = \frac{1}{2}(\partial_i u_j + \partial_j u_i)$.
\end{summarybox}
\begin{examplebox}[label=ex:rod]{Stretched Rod}
Compute the elongation.
\end{examplebox}
\begin{ideabox}{Symmetry}
Use isotropy.
\end{ideabox}
\begin{warningbox}{Sign Convention}
Watch the sign of pressure.
\end{warningbox}
\end{document}
"""
        res = preprocess_review_tex(tex, lang="english")
        self.assertIn("REVTITLEMARKER Continuum Elasticity", res)
        self.assertNotIn(r"\section*{REVTITLEMARKER", res)
        self.assertIn("REVSUBTITLEMARKER Olympiad Review", res)
        self.assertIn("REVBOXSTART_summaryboxX", res)
        self.assertIn("Key Formulas", res)
        self.assertIn("REVBOXSTART_exampleboxX", res)
        self.assertIn(r"Example 1.1: Stretched Rod \label{ex:rod}", res)
        self.assertIn("Idea 1: Symmetry", res)
        self.assertIn("Warning 1: Sign Convention", res)

    def test_patch_review_title_excluded_from_toc_outline(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body><w:p><w:r><w:t>REVTITLEMARKER Continuum</w:t></w:r></w:p></w:body></w:document>'
        )
        patched = patch_review_docx_xml(xml, apply_rtl=False)
        self.assertIn('w:outlineLvl w:val="9"', patched)
        self.assertIn("w:pBdr", patched)

    def test_preprocess_review_hebrew_labels(self):
        tex = r"""
\begin{document}
\section{מאמצים}
\begin{examplebox}{מוט מתוח}
תוכן הדוגמה.
\end{examplebox}
\begin{remarkbox}{הערה חשובה}
תוכן ההערה.
\end{remarkbox}
\end{document}
"""
        res = preprocess_review_tex(tex, lang="hebrew")
        self.assertIn("דוגמה 1.1: מוט מתוח", res)
        self.assertIn("הערה 1: הערה חשובה", res)

    def test_patch_review_docx_xml_builds_colored_callout_table(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>REVBOXSTART_exampleboxX</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Example 1.1: Beam Bending</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>REVBOXBODY</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>Consider a cantilever beam.</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>REVBOXEND</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        patched = patch_review_docx_xml(xml, apply_rtl=False)
        self.assertIn("<w:tbl>", patched)
        self.assertIn('w:fill="057855"', patched)   # examplebox green title bar
        self.assertIn('w:fill="ECFAF4"', patched)   # examplebox light green body
        self.assertNotIn("REVBOXSTART", patched)
        self.assertNotIn("REVBOXEND", patched)

    def test_review_docx2tex_reconstructs_boxes_and_load_order(self):
        tex = r"""
\documentclass{article}
\usepackage{hebrew_settings}
\begin{document}
\begin{tabular}{l}
\textbf{דוגמה 1.1: מוט מתוח} \\
תוכן הדוגמה. \\
\end{tabular}
\begin{tabular}{l}
\textbf{אזהרה 1: סימן מינוס} \\
שימו לב לסימן. \\
\end{tabular}
\end{document}
"""
        res = postprocess_review_tex_from_docx(tex, lang="hebrew")
        self.assertIn(r"\begin{examplebox}{מוט מתוח}", res)
        self.assertIn(r"\begin{warningbox}{סימן מינוס}", res)
        # olympiad_review MUST load BEFORE hebrew_settings!
        self.assertLess(res.find("olympiad_review"), res.find("hebrew_settings"))


if __name__ == "__main__":
    unittest.main()
