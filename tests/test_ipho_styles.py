"""
Unit tests for IPhO v1.1 style logic and all 4 conversion directions
(including nested braces, cell margins, BiDi column order, closed iphoSolution,
and Marking Scheme / Rubric tables).
"""

import unittest

from DocumentConversion.custom_styles.ipho.styles import (
    parse_points, format_points_label, format_part_points, part_number_to_letter
)
from DocumentConversion.custom_styles.ipho.tex2docx import preprocess_ipho_tex, patch_ipho_docx_xml
from DocumentConversion.custom_styles.ipho.docx2tex import postprocess_ipho_tex_from_docx
from DocumentConversion.custom_styles.ipho.lyx2tex import clean_ipho_lyx_exported_tex
from DocumentConversion.custom_styles.ipho.tex2lyx import postprocess_ipho_lyx


class TestIPhOStyles(unittest.TestCase):

    def test_point_parsing(self):
        self.assertEqual(parse_points("0.5"), (0.5, "0.5"))
        self.assertEqual(parse_points("10.0"), (10.0, "10"))
        self.assertEqual(parse_points("")[0], 0.0)
        self.assertEqual(parse_points(r"\L{1.5}"), (1.5, "1.5"))

    def test_point_labels(self):
        self.assertEqual(format_points_label(0.5, "hebrew"), ("0.5 נק'", False))
        self.assertEqual(format_points_label(0.0, "hebrew"), ("0 נק'", True))
        self.assertEqual(format_points_label(2.0, "english"), ("2 pts", False))

    def test_part_points_and_letters(self):
        self.assertEqual(format_part_points(10.0, "hebrew"), "10 נקודות")
        self.assertEqual(format_part_points(5.5, "english"), "5.5 points")
        self.assertEqual(part_number_to_letter(1), "A")
        self.assertEqual(part_number_to_letter(26), "Z")

    def test_preprocess_ipho_tex_with_nested_braces_and_marking_scheme(self):
        tex = r"""
        \setrubriccolor{blue}
        \begin{document}
        \iphoTitle{Sample Title}
        \iphoPart{Mechanics}
        \iphoqbox{1.5}{Find $\frac{1}{2} mv^2$ for \textbf{mass $m$}.}
        \iphoqbox{0}{Unassigned question.}
        \begin{iphoSolution}
        Using energy conservation.
        \end{iphoSolution}
        \begin{iphomarkingscheme}
        \iphomarksection{Method 1}
        \iphomarkitem{Correct energy equation}{1.0}
        \iphomarkrow{0.5}{Final answer}
        \end{iphomarkingscheme}
        \end{document}
        """
        res = preprocess_ipho_tex(tex, lang="hebrew")
        self.assertIn("IPHOTITLESTART Sample Title (1.5 נקודות) IPHOTITLEEND", res)
        self.assertIn("IPHOPARTMARKER_AX חלק A - Mechanics (1.5 נקודות)", res)
        self.assertIn("IPHOQBOXSTART_LBL_A.1_PTS_1.5 נק'_RED_0X", res)
        self.assertIn(r"\frac{1}{2} mv^2", res)
        self.assertIn("IPHOQBOXSTART_LBL_A.2_PTS_0 נק'_RED_1X", res)
        self.assertIn("IPHORUBRICSTART_COLOR_blue_PTSHDR_נקודותX", res)
        self.assertIn("IPHORUBRICSEC Method 1", res)
        self.assertIn("IPHORUBRICITEM_PTS_1.0X", res)
        self.assertIn("IPHORUBRICITEM_PTS_0.5X", res)

    def test_patch_ipho_docx_xml_qbox_and_rubric(self):
        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>IPHOQBOXSTART_LBL_A.1_PTS_1.5 נק\'_RED_0X</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>מצא את המהירות.</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOQBOXEND</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHORUBRICSTART_COLOR_red_PTSHDR_נקודותX</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>מחוון סעיף A.1</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHORUBRICSEC שיטה א</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHORUBRICITEM_PTS_1.5X</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>משוואת שימור אנרגיה</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHORUBRICEND</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        patched = patch_ipho_docx_xml(xml, apply_rtl=True)
        # QBox padding, shading, bidiVisual, and bidi on body para
        self.assertIn("<w:tcMar>", patched)
        self.assertIn('w:fill="F7F7F7"', patched)
        self.assertIn("<w:bidiVisual/>", patched)
        self.assertIn("<w:bidi/>", patched)
        # Rubric crimson header & soft rose section row
        self.assertIn('w:fill="B91C1C"', patched)
        self.assertIn('w:fill="FEE2E2"', patched)
        self.assertNotIn("IPHOQBOXSTART", patched)
        self.assertNotIn("IPHORUBRICSTART", patched)

    def test_ipho_docx2tex_closes_solution_and_reconstructs_rubric(self):
        tex = r"""
\documentclass{article}
\usepackage{hebrew_settings}
\begin{document}
\section*{שאלה 1 (2 נקודות)}
\subsection*{חלק A - מכניקה (2 נקודות)}
\begin{tabular}{lll}
A.1 & מצא את התאוצה. & 2 נק' \\
\end{tabular}
\subsubsection*{פתרון סעיף A.1:}
התאוצה היא $a = F/m$.
\begin{tabular}{ll}
\textbf{מחוון סעיף A.1} & \textbf{נקודות} \\
\textbf{שיטה 1} \\
חוק שני של ניוטון & \textbf{2} \\
\end{tabular}
\end{document}
"""
        res = postprocess_ipho_tex_from_docx(tex, lang="hebrew")
        self.assertIn(r"\iphoTitle{שאלה 1}", res)
        self.assertIn(r"\iphoPart{מכניקה}", res)
        self.assertIn(r"\iphoqbox[A.1]{2}{מצא את התאוצה.}", res)
        self.assertIn(r"\begin{iphoSolution}", res)
        self.assertIn(r"\end{iphoSolution}", res)
        self.assertIn(r"\begin{iphomarkingscheme}", res)
        self.assertIn(r"\iphomarksection{שיטה 1}", res)
        self.assertIn(r"\iphomarkitem{חוק שני של ניוטון}{2}", res)
        # Package order check: ipho_olympiad_style BEFORE hebrew_settings
        self.assertLess(res.find("ipho_olympiad_style"), res.find("hebrew_settings"))

    def test_ipho_lyx2tex_normalizes_markrow(self):
        tex = r"\begin{document}\iphomarkrow{\L{0.5}}{Correct formula}\end{document}"
        res = clean_ipho_lyx_exported_tex(tex)
        self.assertIn(r"\iphomarkitem{Correct formula}{0.5}", res)

    def test_ipho_tex2lyx_marking_scheme(self):
        lyx = r"""\begin_header
\end_header
\begin_body
\begin_layout Standard
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash begin{iphomarkingscheme}
\end_layout
\end_inset
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash iphomarksection{Method A}
\end_layout
\end_inset
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash iphomarkitem{Energy conservation}{1.0}
\end_layout
\end_inset
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash end{iphomarkingscheme}
\end_layout
\end_inset
\end_layout
\end_body
"""
        res = postprocess_ipho_lyx(lyx)
        self.assertIn("Flex IPhO Marking Scheme", res)
        self.assertIn(r"\begin_layout Mark Section", res)
        self.assertIn(r"\begin_layout Mark Item", res)
        self.assertIn("Energy conservation", res)

    def test_patch_ipho_docx_xml_dynamic_point_summing_bookmarks_and_fields(self):
        # Verify preprocess_ipho_tex emits QBOXBM + PTSFORMULA tokens, and patch_ipho_docx_xml converts them
        src = r"""
\begin{document}
\iphoTitle{Test Exam}
\iphoPart{מכניקה}
\iphoqbox{2.5}{שאלה ראשונה}
\iphoqbox{1.5}{שאלה שנייה}
\end{document}
"""
        pre = preprocess_ipho_tex(src, lang="hebrew")
        self.assertIn("QBOXBM_PTS_A_1_RAW_2.5X", pre)
        self.assertIn("QBOXBM_PTS_A_2_RAW_1.5X", pre)
        self.assertIn("PTSFORMULA_PART_PTS_A_SUM_PTS_A_1+PTS_A_2_VAL_4X", pre)
        self.assertIn("PTSFORMULA_EXAM_PART_PTS_A_VAL_4X", pre)

        xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:body>'
            '<w:p><w:r><w:t>IPHOTITLESTART Test Exam (4 נקודות) PTSFORMULA_EXAM_PART_PTS_A_VAL_4X IPHOTITLEEND</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOPARTMARKER_AX חלק A - מכניקה (4 נקודות) PTSFORMULA_PART_PTS_A_SUM_PTS_A_1+PTS_A_2_VAL_4X</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOQBOXSTART_LBL_A.1_PTS_2.5 נק\'_RED_0X QBOXBM_PTS_A_1_RAW_2.5X</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>שאלה ראשונה</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOQBOXEND</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOQBOXSTART_LBL_A.2_PTS_1.5 נק\'_RED_0X QBOXBM_PTS_A_2_RAW_1.5X</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>שאלה שנייה</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>IPHOQBOXEND</w:t></w:r></w:p>'
            '</w:body></w:document>'
        )
        patched = patch_ipho_docx_xml(xml, apply_rtl=True)
        self.assertIn('w:name="PTS_A_1"', patched)
        self.assertIn('w:name="PTS_A_2"', patched)
        self.assertIn('w:name="PART_PTS_A"', patched)
        self.assertIn("= PTS_A_1 + PTS_A_2", patched)
        self.assertIn("= PART_PTS_A", patched)

    def test_ipho_tex2lyx_marking_scheme_with_nested_formula(self):
        lyx = r"""\begin_header
\end_header
\begin_body
\begin_layout Standard
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash begin{iphomarkingscheme}
\end_layout
\end_inset
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
[
\end_layout
\end_inset
שוויון
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
]
\end_layout
\end_inset
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash iphomarkitem
\end_layout
\end_inset
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
{
\end_layout
\end_inset
שימור תנע 
\begin_inset Formula $p=mv$
\end_inset
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
}
\end_layout
\end_inset
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
{
\end_layout
\end_inset
1.5
\begin_inset ERT
status collapsed
\begin_layout Plain Layout
}
\end_layout
\end_inset
\begin_inset ERT
status open
\begin_layout Plain Layout
\backslash end{iphomarkingscheme}
\end_layout
\end_inset
\end_layout
\end_body
"""
        res = postprocess_ipho_lyx(lyx)
        self.assertIn("Flex IPhO Marking Scheme", res)
        self.assertIn(r"\begin_inset Formula $p=mv$", res)
        self.assertIn(r"\begin_layout Mark Item", res)
        self.assertNotIn("[", res)
        self.assertNotIn("שוויון", res)
        self.assertEqual(res.count(r"\begin_layout"), res.count(r"\end_layout"))
        self.assertEqual(res.count(r"\begin_inset"), res.count(r"\end_inset"))

    def test_ipho_tex2lyx_split_qblock_with_nested_enumerate(self):
        lyx = """\\begin_header
\\end_header
\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
begin{iphoqblock}
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
[
\\end_layout
\\end_inset
A.3
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
]
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
1.00
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
 First paragraph.
\\end_layout
\\begin{layout Enumerate}
\\begin{inset Argument item:1
status collapsed
\\begin{layout Standard
א.
\\end{layout}
\\end{inset}
Sub-item one.
\\end_layout
\\begin{layout Enumerate}
Sub-item two.
\\begin{inset ERT
status collapsed
\\begin{layout Plain Layout
\\backslash
end{iphoqblock}
\\end{layout}
\\end_inset
\\end_layout
\\end_body
"""
        for a, b in (
            ("\\begin{layout Enumerate}", "\\begin_layout Enumerate"),
            ("\\begin{layout Standard", "\\begin_layout Standard"),
            ("\\begin{layout Plain Layout", "\\begin_layout Plain Layout"),
            ("\\begin{inset Argument item:1", "\\begin_inset Argument item:1"),
            ("\\begin{inset ERT", "\\begin_inset ERT"),
            ("\\end{layout}", "\\end_layout"),
            ("\\end{layout", "\\end_layout"),
            ("\\end{inset}", "\\end_inset"),
            ("\\end{inset", "\\end_inset"),
            ("\\end_body", "\\end_body"),
        ):
            lyx = lyx.replace(a, b)
        res = postprocess_ipho_lyx(lyx)
        self.assertIn("\\begin_layout Question Block", res)
        self.assertIn("\\begin_deeper", res)
        self.assertIn("\\end_layout\n\\end_deeper", res)
        # Ensure \end_deeper was NOT emitted inside Argument item:1
        arg_m = res.split("\\begin_inset Argument item:1", 1)[1].split("\\end_inset", 1)[0]
        self.assertNotIn("\\end_deeper", arg_m)
        self.assertNotIn("iphoqblock", res)
        self.assertEqual(res.count("\\begin_layout"), res.count("\\end_layout"))
        self.assertEqual(res.count("\\begin_inset"), res.count("\\end_inset"))

    def test_preprocess_ipho_title_keeps_zero_points_when_parts_exist(self):
        tex = r"""
\begin{document}
\iphoTitle{ספרואידים}
\iphoPart{פחיסות}
\iphoqbox{0}{שאלה}
\end{document}
"""
        res = preprocess_ipho_tex(tex, lang="hebrew")
        self.assertIn("ספרואידים (0 נקודות)", res)

    def test_ipho_docx2tex_strips_multiline_pandoc_longtable_colspec(self):
        tex = r"""
\documentclass{article}
\usepackage{hebrew_settings}
\begin{document}
{\def\LTcaptype{none}
\begin{longtable}[]{@{}
  >{\centering\arraybackslash}p{(\linewidth - 2\tabcolsep) * \real{0.5000}}
  >{\centering\arraybackslash}p{(\linewidth - 2\tabcolsep) * \real{0.5000}}@{}}
\toprule\noalign{}
\textbf{מחוון סעיף A.1} & \textbf{נקודות} \\
\midrule\noalign{}
\endhead
\bottomrule\noalign{}
\endlastfoot
\multicolumn{2}{@{}>{\centering\arraybackslash}p{(\linewidth - 2\tabcolsep) * \real{1.0000} + 2\tabcolsep}@{}}{%
\textbf{שיטה סטנדרטית}} \\
חוק שני & \textbf{1.0} \\
\end{longtable}
}
\end{document}
"""
        res = postprocess_ipho_tex_from_docx(tex, lang="hebrew")
        self.assertIn(r"\begin{iphomarkingscheme}[מחוון סעיף A.1]", res)
        self.assertIn(r"\iphomarksection{שיטה סטנדרטית}", res)
        self.assertNotIn(r"\multicolumn", res)
        self.assertNotIn(r">{\centering", res)


if __name__ == "__main__":
    unittest.main()
