"""
Unit tests for unified language and style auto-detection (common/lang_detect.py).
"""

import os
import tempfile
import unittest
import zipfile

from DocumentConversion.common.lang_detect import (
    detect_tex_language,
    detect_lyx_language,
    detect_docx_language,
    detect_style_from_text,
)


class TestLangDetect(unittest.TestCase):

    def test_tex_preamble_english(self):
        tex = r"""
        \documentclass{article}
        \usepackage{polyglossia}
        \setdefaultlanguage{english}
        % הערה בעברית בפתיחה
        \begin{document}
        Hello world! This is an English physics derivation.
        \end{document}
        """
        self.assertEqual(detect_tex_language(tex), "english")

    def test_tex_preamble_hebrew_settings(self):
        tex = r"""
        \documentclass{article}
        \usepackage{hebrew_settings}
        \begin{document}
        שלום עולם!
        \end{document}
        """
        self.assertEqual(detect_tex_language(tex), "hebrew")

    def test_tex_olympiad_review_en_vs_he(self):
        en_tex = r"\documentclass{article}\usepackage{olympiad_review}\begin{document}Stress tensor $\sigma_{ij}$.\end{document}"
        he_tex = r"\documentclass{article}\usepackage[hebrew]{olympiad_review}\begin{document}טנזור המאמץ.\end{document}"
        self.assertEqual(detect_tex_language(en_tex), "english")
        self.assertEqual(detect_tex_language(he_tex), "hebrew")

    def test_tex_body_fallback_ignores_comments(self):
        tex = r"""
        \documentclass{article}
        \begin{document}
        % הערה ארוכה מאוד בעברית שלא אמורה להשפיע על הזיהוי כלל וכלל
        The motion of a particle in a central potential satisfies Kepler's laws.
        \end{document}
        """
        self.assertEqual(detect_tex_language(tex), "english")

    def test_lyx_english_with_hebrew_local_layout_labels(self):
        """Regression test for PC2026_P3.lyx: English LyX with Hebrew LabelStrings in local layout."""
        lyx = r"""#LyX 2.4 created this file
\begin_document
\begin_header
\textclass article
\language english
\begin_local_layout
Style Solution
  LabelString "פיתרון: "
End
Style Theorem
  LabelString "משפט \thetheorem: "
End
\end_local_layout
\end_header
\begin_body
\begin_layout Standard
Consider an infinite ladder circuit.
\end_layout
\end_body
\end_document
"""
        self.assertEqual(detect_lyx_language(lyx), "english")

    def test_lyx_hebrew_header(self):
        lyx = "\\begin_header\n\\language hebrew\n\\end_header\n\\begin_body\nשלום\n\\end_body\n"
        self.assertEqual(detect_lyx_language(lyx), "hebrew")

    def test_docx_language_detection(self):
        with tempfile.TemporaryDirectory() as tmp:
            # English docx even with stray <w:bidi/>
            en_path = os.path.join(tmp, "en.docx")
            with zipfile.ZipFile(en_path, "w") as z:
                z.writestr(
                    "word/document.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:body><w:p><w:pPr><w:bidi/></w:pPr>'
                    '<w:r><w:t>Kepler laws follow from Newtonian gravity and angular momentum conservation.</w:t></w:r>'
                    '</w:p></w:body></w:document>',
                )
            self.assertEqual(detect_docx_language(en_path), "english")

            # Hebrew docx even without <w:bidi/> (like vodka_lab.docx)
            he_path = os.path.join(tmp, "he.docx")
            with zipfile.ZipFile(he_path, "w") as z:
                z.writestr(
                    "word/document.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                    '<w:body><w:p>'
                    '<w:r><w:t>מדידת צפיפות נוזל בעזרת משקל אלקטרוני ומעבדת פיזיקה.</w:t></w:r>'
                    '</w:p></w:body></w:document>',
                )
            self.assertEqual(detect_docx_language(he_path), "hebrew")

    def test_style_auto_detection(self):
        self.assertEqual(detect_style_from_text(r"\usepackage{ipho_olympiad_style}", "auto"), "ipho")
        self.assertEqual(detect_style_from_text(r"\usepackage{russian_problems}", "auto"), "ipho")
        self.assertEqual(detect_style_from_text(r"\begin_layout IPhO Title", "auto"), "ipho")
        self.assertEqual(detect_style_from_text(r"\begin_layout Question Block", "auto"), "ipho")
        self.assertEqual(detect_style_from_text(r"\usepackage[hebrew]{olympiad_review}", "auto"), "review")
        self.assertEqual(detect_style_from_text(r"\documentclass{article}\begin{document}Hi\end{document}", "auto"), "general")
        self.assertEqual(detect_style_from_text(r"\usepackage{ipho_olympiad_style}", "general"), "general")

    def test_tex_preamble_russian_problems_detected_hebrew(self):
        tex = r"\documentclass{article}\usepackage{russian_problems}\begin{document}Q\end{document}"
        self.assertEqual(detect_tex_language(tex), "hebrew")
        self.assertEqual(detect_style_from_text(tex, "auto"), "ipho")


if __name__ == "__main__":
    unittest.main()
