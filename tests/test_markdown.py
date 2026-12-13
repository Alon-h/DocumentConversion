"""
Tier 1 Unit Tests for Markdown (.md) hub adapters:
- common/lang_detect (detect_md_language, detect_style_from_text on Markdown)
- ipho/tex2md & ipho/md2tex (callouts, point totals, solutions, GFM rubric pipe tables)
- review/tex2md & review/md2tex (title/subtitle banner, all 5 callout boxes + labels)
- tex2md & md2tex helpers (frontmatter, display math + \tag, refs, anchors, colors, TOC, preamble)
"""

import unittest

from DocumentConversion.core.lang_detect import detect_md_language, detect_style_from_text
from DocumentConversion.custom_styles.ipho.tex2md import (
    extract_ipho_metadata,
    preprocess_ipho_tex_for_md,
    postprocess_ipho_md,
)
from DocumentConversion.custom_styles.ipho.md2tex import (
    preprocess_ipho_md,
    postprocess_ipho_tex_from_md,
)
from DocumentConversion.custom_styles.review.tex2md import (
    preprocess_review_tex_for_md,
    postprocess_review_md,
)
from DocumentConversion.custom_styles.review.md2tex import (
    preprocess_review_md,
    postprocess_review_tex_from_md,
)
from DocumentConversion.converters.tex2md.converter import (
    _build_markdown_toc,
    _extract_display_math_and_remaining_labels,
    _compute_labels_and_refs,
    _unescape_pandoc_prose,
)
from DocumentConversion.converters.md2tex.converter import (
    _parse_yaml_frontmatter,
    _preprocess_common_md,
    _build_preamble,
)


class TestMarkdownAdapters(unittest.TestCase):

    def test_detect_md_language_frontmatter_and_prose(self):
        fm_he = "---\nlang: he\ndir: rtl\n---\n\nHello code only: `alpha`."
        self.assertEqual(detect_md_language(fm_he), "hebrew")

        fm_en = "---\nlang: english\ndir: ltr\n---\n\nשלום קצר"
        self.assertEqual(detect_md_language(fm_en), "english")

        body_he = (
            "# ניסוי פיזיקלי\n\n"
            "נמדוד את האנרגיה של המערכת בעזרת קוד.\n\n"
            "```python\nfor i in range(100):\n    print('Lots of English variable identifiers in code')\n```\n"
        )
        self.assertEqual(detect_md_language(body_he), "hebrew")

        body_en = "# Mechanics\n\nConsider $E = mc^2$ and gravitational potential.\n"
        self.assertEqual(detect_md_language(body_en), "english")

    def test_detect_style_from_markdown(self):
        self.assertEqual(detect_style_from_text("---\nstyle: ipho\n---\n# Exam", "auto"), "ipho")
        self.assertEqual(detect_style_from_text("---\nstyle: review\n---\n# Review", "auto"), "review")
        self.assertEqual(
            detect_style_from_text("> [!QUESTION] A.1 (1.5 נק')\n> Find $v$.", "auto"),
            "ipho",
        )
        self.assertEqual(
            detect_style_from_text("> [!SUMMARY] Key\n> Hooke.\n\n> *Guide — Israeli Physics*", "auto"),
            "review",
        )
        self.assertEqual(detect_style_from_text("# Normal Notes\n> [!NOTE] Reminder\n> Check units.", "auto"), "general")

    def test_ipho_tex2md_and_md2tex(self):
        tex = r"""
\qprefix{Q}
\qnumber{4}
\setrubriccolor{blue}
\begin{document}
\iphoTitle{תעלות יונים}
\iphoPart{דיפוזיה}
\iphoqbox{1.5}{חשבו את הזרם $I$.}
\begin{iphoSolution}
הזרם הוא $I = n q v$.
\end{iphoSolution}
\begin{iphomarkingscheme}[מחוון סעיף A.1]
\iphomarksection{שיטה ראשונה}
\iphomarkitem{נוסחת צפיפות זרם \[ J = nqv \]}{1.5}
\end{iphomarkingscheme}
\begin{iphoqblock}[A.2]{2.0}
סעיף רב פסקאות.

חשבו גם את השדה.
\end{iphoqblock}
\end{document}
"""
        meta = extract_ipho_metadata(tex)
        self.assertEqual(meta["qnumber"], "4")
        self.assertEqual(meta["rubriccolor"], "blue")

        pre_tex, store = preprocess_ipho_tex_for_md(tex, lang="hebrew")
        # Simulate Pandoc leaving tokens untouched around raw body
        md = postprocess_ipho_md(pre_tex, store)
        self.assertIn("# תעלות יונים (3.5 נקודות)", md)
        self.assertIn("## חלק A — דיפוזיה (3.5 נקודות)", md)
        self.assertIn("> [!QUESTION] A.1 (1.5 נק')", md)
        self.assertIn("#### פתרון סעיף A.1", md)
        self.assertIn("| מחוון סעיף A.1 | נקודות |", md)
        self.assertIn("| **שיטה ראשונה** | |", md)
        self.assertIn("| נוסחת צפיפות זרם $J = nqv$ | **1.5** |", md)
        self.assertIn("> [!QUESTION] A.2 (2 נק')", md)
        self.assertIn("> חשבו גם את השדה.", md)

        # Reverse: Markdown -> TeX helpers
        pre_md, md_store = preprocess_ipho_md(md, lang="hebrew")
        # Strip LaTeX wrapper around markdown if present, simulate Pandoc pass on pre_md body
        rt_tex = postprocess_ipho_tex_from_md(pre_md, md_store, is_hebrew=True)
        self.assertIn(r"\iphoTitle{תעלות יונים}", rt_tex)
        self.assertIn(r"\iphoPart{דיפוזיה}", rt_tex)
        self.assertIn(r"\iphoqbox[A.1]{1.5}", rt_tex)
        self.assertIn(r"\begin{iphoqblock}[A.2]{2}", rt_tex)
        self.assertIn(r"\end{iphoqblock}", rt_tex)
        self.assertIn(r"\begin{iphoSolution}", rt_tex)
        self.assertIn(r"\end{iphoSolution}", rt_tex)
        self.assertIn(r"\begin{iphomarkingscheme}[מחוון סעיף A.1]", rt_tex)
        self.assertIn(r"\iphomarksection{שיטה ראשונה}", rt_tex)
        self.assertIn(r"\iphomarkitem{נוסחת צפיפות זרם $J = nqv$}{1.5}", rt_tex)

    def test_review_tex2md_and_md2tex(self):
        tex = r"""
\reviewtitle{Elasticity Guide}
\reviewsubtitle{Notes}
\revieworg{IPhO}
\begin{document}
\makereviewtitle
\section{Strain}
\begin{summarybox}{Key}
Hooke's law.
\end{summarybox}
\begin{examplebox}[label=ex:rod]{Wire}
Stretch $\Delta L$.
\end{examplebox}
\begin{warningbox}{Sign}
Watch signs.
\end{warningbox}
\end{document}
"""
        pre_tex, store, _ = preprocess_review_tex_for_md(tex, lang="english")
        md = postprocess_review_md(pre_tex, store)
        self.assertIn("# Elasticity Guide", md)
        self.assertIn("> *Notes — IPhO*", md)
        self.assertIn("> [!SUMMARY] Key", md)
        self.assertIn('<a id="ex:rod"></a>\n> [!EXAMPLE] Example 1.1: Wire', md)
        self.assertIn("> [!WARNING] Warning 1: Sign", md)

        meta = {}
        pre_md, r_store = preprocess_review_md(md, meta)
        self.assertEqual(meta["reviewtitle"], "Elasticity Guide")
        self.assertEqual(meta["reviewsubtitle"], "Notes")
        self.assertEqual(meta["revieworg"], "IPhO")
        rt_tex = postprocess_review_tex_from_md(pre_md, r_store)
        self.assertIn(r"\makereviewtitle", rt_tex)
        self.assertIn(r"\begin{summarybox}{Key}", rt_tex)
        self.assertIn(r"\begin{examplebox}[label=ex:rod]{Wire}", rt_tex)
        self.assertIn(r"\begin{warningbox}{Sign}", rt_tex)

    def test_md2tex_yaml_preamble_load_order_and_common_roundtrip(self):
        md = (
            "---\n"
            "lang: he\n"
            "dir: rtl\n"
            "style: review\n"
            "reviewtitle: \"סקירה\"\n"
            "margins_cm:\n"
            "  top: 2.0\n"
            "  bottom: 2.0\n"
            "  left: 1.8\n"
            "  right: 1.8\n"
            "secnumdepth: 0\n"
            "---\n\n"
            "<!-- toc -->\n## תוכן עניינים\n<!-- /toc -->\n\n"
            "> [!ABSTRACT] תקציר\n> תמצית קצרה.\n\n"
            '<span style="color:#FF0000">חשוב</span> ראו [(1)](#eq:e).\n\n'
            "<!-- label:eq:e -->\n$$\nE = mc^2 \\tag{1}\n$$\n"
        )
        meta, body = _parse_yaml_frontmatter(md)
        self.assertEqual(meta["lang"], "he")
        self.assertEqual(meta["secnumdepth"], 0)
        self.assertEqual(meta["margins_cm"]["top"], 2.0)

        pre_body, c_store = _preprocess_common_md(body, "review")
        for k, v in c_store.items():
            pre_body = pre_body.replace(k, v)
        self.assertIn(r"\tableofcontents", pre_body)
        self.assertIn(r"\begin{abstract}", pre_body)
        self.assertIn(r"\textcolor{red}{חשוב}", pre_body)
        self.assertIn(r"\eqref{eq:e}", pre_body)
        self.assertIn(r"\begin{equation}", pre_body)
        self.assertIn(r"\label{eq:e}", pre_body)
        self.assertNotIn(r"\tag{1}", pre_body)

        preamble = _build_preamble("hebrew", "review", meta, tex_body=r"\textcolor{red}{חשוב}")
        self.assertIn(r"\usepackage[hebrew]{olympiad_review}", preamble)
        # Never emit geometry alongside olympiad_review (olympiad_review loads geometry internally!)
        self.assertNotIn(r"\usepackage[top=", preamble)
        # Strict late load order for hebrew_settings
        self.assertLess(preamble.find("olympiad_review"), preamble.find("hebrew_settings"))
        self.assertLess(preamble.find("hyperref"), preamble.find("hebrew_settings"))
        self.assertIn(r"\setcounter{secnumdepth}{0}", preamble)

    def test_tex2md_toc_and_prose_unescape(self):
        md = "## Intro\n### Sub Topic\n\nText with escaped \\'quotes\\' and math $a\\_b$ and `code\\_1`."
        toc = _build_markdown_toc(md, apply_rtl=False)
        self.assertIn("- [Intro](#intro)", toc)
        self.assertIn("  - [Sub Topic](#sub-topic)", toc)
        unesc = _unescape_pandoc_prose(md)
        self.assertIn("Text with escaped 'quotes'", unesc)
        self.assertIn("$a\\_b$", unesc)
        self.assertIn("`code\\_1`", unesc)


if __name__ == "__main__":
    unittest.main()
