"""
Unit tests for tex2lyx converter and postprocessing logic.
"""

import unittest
from DocumentConversion.converters.tex2lyx.converter import (
    _fix_lyx_header,
    _fix_lyx_body,
    _preprocess_tex_for_tex2lyx,
    _convert_preamble_title,
)
from DocumentConversion.custom_styles.ipho.tex2lyx import postprocess_ipho_lyx


class TestTex2LyxConverter(unittest.TestCase):

    def test_fix_lyx_header_hebrew(self):
        lyx = """#LyX file created by tex2lyx 2.4
\\lyxformat 620
\\begin_document
\\begin_header
\\save_transient_properties true
\\textclass article
\\language english
\\language_package none
\\font_roman "default" "default"
\\font_sans "default" "default"
\\font_typewriter "default" "default"
\\font_default_family default
\\use_non_tex_fonts false
\\end_header
\\begin_body
\\end_body
\\end_document
"""
        fixed = _fix_lyx_header(lyx, lang="hebrew", style="general")
        self.assertIn("\\language hebrew", fixed)
        self.assertIn("\\use_non_tex_fonts true", fixed)
        self.assertIn('\\font_roman "default" "David CLM"', fixed)
        self.assertIn('\\font_sans "default" "Simple CLM"', fixed)
        self.assertIn('\\font_typewriter "default" "Miriam Mono CLM"', fixed)
        self.assertIn("\\font_default_family default", fixed)
        self.assertNotIn("ipho_styling", fixed)

    def test_fix_lyx_header_ipho_module(self):
        lyx = """#LyX file created by tex2lyx 2.4
\\lyxformat 620
\\begin_document
\\begin_header
\\textclass article
\\language hebrew
\\use_non_tex_fonts true
\\end_header
\\begin_body
\\end_body
\\end_document
"""
        fixed = _fix_lyx_header(lyx, lang="hebrew", style="ipho")
        self.assertIn("\\begin_modules\nipho_styling\n\\end_modules", fixed)
        self.assertNotIn("\\use_module ipho_styling", fixed)

        # Ensure no duplication if already present
        fixed_again = _fix_lyx_header(fixed, lang="hebrew", style="ipho")
        self.assertEqual(fixed_again.count("ipho_styling"), 1)

    def test_fix_lyx_body_empty_ert_removal(self):
        lyx = """\\begin_body
\\begin_layout Standard
Some text
\\begin_inset ERT
status open
\\begin_layout Plain Layout
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
% comment only
\\end_layout
\\end_inset
more text.
\\end_layout
\\end_body
"""
        fixed = _fix_lyx_body(lyx, lang="hebrew")
        self.assertNotIn("\\begin_inset ERT", fixed)
        self.assertIn("Some text", fixed)
        self.assertIn("more text.", fixed)

    def test_fix_lyx_body_sections_conversion(self):
        # 1. Multi-ERT split as outputted by tex2lyx
        lyx_multi = """\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
section
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
Introduction
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
\\end_layout
\\end_body
"""
        fixed_multi = _fix_lyx_body(lyx_multi, lang="hebrew")
        self.assertIn("\\begin_layout Section\nIntroduction\n\\end_layout", fixed_multi)
        self.assertNotIn("\\begin_inset ERT", fixed_multi)

        # 2. Single ERT
        lyx_single = """\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status open
\\begin_layout Plain Layout
\\backslash section*{Unnumbered}
\\end_layout
\\end_inset
\\end_layout
\\end_body
"""
        fixed_single = _fix_lyx_body(lyx_single, lang="hebrew")
        self.assertIn("\\begin_layout Section*\nUnnumbered\n\\end_layout", fixed_single)
        self.assertNotIn("\\begin_inset ERT", fixed_single)

    def test_fix_lyx_body_cross_references(self):
        # Single ERT and multi-ERT for ref, eqref, label
        lyx = """\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
label{eq:einstein}
\\end_layout
\\end_inset
Equation
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
eqref
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
eq:einstein
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
and Section
\\begin_inset ERT
status open
\\begin_layout Plain Layout
\\backslash ref{sec:intro}
\\end_layout
\\end_inset
.
\\end_layout
\\end_body
"""
        fixed = _fix_lyx_body(lyx, lang="hebrew")
        self.assertNotIn("\\begin_inset ERT", fixed)
        self.assertIn('LatexCommand label\nname "eq:einstein"', fixed)
        self.assertIn('LatexCommand eqref\nreference "eq:einstein"', fixed)
        self.assertIn('LatexCommand ref\nreference "sec:intro"', fixed)

    def test_ipho_tex2lyx_postprocess(self):
        lyx = """\\begin_header
\\end_header
\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
iphoTitle
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
Exam Title
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
\\end_layout
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
iphoPart
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
Mechanics
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
\\end_layout
\\begin_layout Standard
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
iphoqbox
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
1.5
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
{
\\end_layout
\\end_inset
What is the speed?
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
}
\\end_layout
\\end_inset
\\end_layout>
\\end_body
"""
        processed = postprocess_ipho_lyx(lyx)
        self.assertIn("\\begin_modules\nipho_styling\n\\end_modules", processed)
        self.assertIn("\\begin_layout IPhO Title\nExam Title\n\\end_layout", processed)
        self.assertIn("\\begin_layout IPhO Part\nMechanics\n\\end_layout", processed)
        self.assertIn("\\begin_layout Question Box", processed)
        self.assertIn("What is the speed?", processed)
        self.assertNotIn("iphoqbox", processed)
        self.assertNotIn("iphoTitle", processed)
        self.assertNotIn("iphoPart", processed)

    def test_preprocess_tightlist_and_fontspec_options_cleanup(self):
        tex = (
            "\\documentclass{article}\n"
            "\\providecommand{\\tightlist}{\\setlength{\\itemsep}{0pt}\\setlength{\\parskip}{0pt}}\n"
            "\\usepackage{hebrew_settings}\n"
            "\\setmainfont{Narkisim}[Script=Hebrew,Ligatures=TeX]\n"
            "\\begin{document}\n"
            "\\begin{itemize}\\tightlist\n\\item שלום\n\\end{itemize}\n"
            "\\end{document}\n"
        )
        sanitized = _preprocess_tex_for_tex2lyx(tex)
        self.assertNotIn("\\providecommand{}{", sanitized)
        self.assertNotIn("\\tightlist", sanitized)
        self.assertIn("\\setmainfont[Script=Hebrew,Ligatures=TeX]{Narkisim}", sanitized)

        lyx = (
            "\\begin_header\n"
            "\\begin_preamble\n"
            "\\providecommand{}{\\setlength{\\itemsep}{0pt}}\n"
            "[Script=Hebrew,Ligatures=TeX,AutoFakeBold=2.5]\n"
            "\\end_preamble\n"
            "\\language hebrew\n"
            "\\end_header\n\\begin_body\n\\end_body\n"
        )
        cleaned = _fix_lyx_header(lyx, lang="hebrew", style="general")
        self.assertNotIn("\\providecommand{}{", cleaned)
        self.assertNotIn("[Script=Hebrew", cleaned)

    def test_normalize_figures_centering_and_title_preservation(self):
        tex = (
            "\\begin{document}\n"
            "\\begin{figure}[H]\n"
            "\\centering\n"
            "{\\selectlanguage{english}\n"
            "\\begin{tikzpicture}\n\\draw (0,0)--(1,1);\n\\end{tikzpicture}}\n"
            "\\caption{כותרת}\n"
            "\\end{figure}\n"
            "\\end{document}\n"
        )
        sanitized = _preprocess_tex_for_tex2lyx(tex)
        self.assertNotIn(r"\selectlanguage{english}", sanitized)
        self.assertIn("\\begin{english}\n\\centering\n\\begin{tikzpicture}", sanitized)
        self.assertIn("\\end{english}\n\n\\caption{כותרת}", sanitized)

        lyx_fig = """\\begin_body
\\begin_layout Standard
\\begin_inset Float figure
placement htbp
status open
\\begin_layout Plain Layout
\\begin_inset ERT
status collapsed
\\begin_layout Plain Layout
\\backslash
centering
\\end_layout
\\end_inset
\\begin_inset Graphics
\tfilename media/img1.png
\\end_inset
\\end_layout
\\end_inset
\\end_layout
\\end_body
"""
        fixed_fig = _fix_lyx_body(lyx_fig, lang="english")
        self.assertIn("\\begin_layout Plain Layout\n\\align center\n\\begin_inset Graphics", fixed_fig)
        self.assertNotIn("centering", fixed_fig)

        lyx_title = """\\begin_header
\\begin_preamble
\\title{ניסוי 2 -- דוח סופי}
\\author{}
\\end_preamble
\\end_header
\\begin_body
\\begin_layout Standard
\\begin_inset ERT
status open
\\begin_layout Plain Layout
\\backslash
maketitle
\\end_layout
\\end_inset
\\end_layout
\\end_body
"""
        fixed_title = _convert_preamble_title(lyx_title)
        self.assertIn("\\begin_layout Title\nניסוי 2 -- דוח סופי\n\\end_layout", fixed_title)
        self.assertNotIn("\\title{", fixed_title)
        self.assertNotIn("\\maketitle", fixed_title)


if __name__ == "__main__":
    unittest.main()
