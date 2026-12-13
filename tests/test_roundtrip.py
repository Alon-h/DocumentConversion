"""
Tier 3 Round-Trip Fidelity Tests:
  - tex -> docx -> tex (English, Hebrew, IPhO v1.1, Olympiad Review En & He)
  - tex -> lyx  -> tex (English multi-file, Hebrew, IPhO v1.1, Olympiad Review En & He)
Each round-tripped .tex file is compiled with XeLaTeX to prove valid output!
All files run inside isolated temp directories (never mutating tests/fixtures/).
"""

import os
import shutil
import subprocess
import tempfile
import unittest

from DocumentConversion.config import STYLES_DIR
from DocumentConversion.converters.tex2docx.converter import convert as tex2docx_convert
from DocumentConversion.converters.docx2tex.converter import convert as docx2tex_convert
from DocumentConversion.converters.tex2lyx.converter import convert as tex2lyx_convert
from DocumentConversion.converters.lyx2tex.converter import convert as lyx2tex_convert
from DocumentConversion.converters.tex2md.converter import convert as tex2md_convert
from DocumentConversion.converters.md2tex.converter import convert as md2tex_convert

FIX_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures")


def _copy_fixtures(tmp: str, names):
    for n in names:
        shutil.copy2(os.path.join(FIX_DIR, n), os.path.join(tmp, n))


def _assert_xelatex_compiles(tc: unittest.TestCase, tex_path: str):
    xelatex = shutil.which("xelatex")
    if not xelatex:
        tc.skipTest("xelatex not on PATH")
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
    tc.assertEqual(res.returncode, 0, f"XeLaTeX failed on {os.path.basename(tex_path)}: {errs[:3]}")
    tc.assertEqual(len(errs), 0, f"XeLaTeX errors on {os.path.basename(tex_path)}: {errs[:3]}")
    tc.assertTrue(os.path.isfile(os.path.splitext(tex_path)[0] + ".pdf"))


class TestRoundTripFidelity(unittest.TestCase):

    def test_roundtrip_english_tex_docx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_english.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            docx_p = os.path.join(tmp, "en.docx")
            rt_tex = os.path.join(tmp, "en_rt.tex")
            tex2docx_convert(
                os.path.join(tmp, "canonical_english.tex"), docx_p,
                lang="auto", style="auto", no_tikz=True,
            )
            docx2tex_convert(docx_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertNotIn("hebrew_settings", c)
            self.assertIn(r"\section", c)
            self.assertIn(r"\includegraphics", c)
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_hebrew_tex_docx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_hebrew.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            docx_p = os.path.join(tmp, "he.docx")
            rt_tex = os.path.join(tmp, "he_rt.tex")
            tex2docx_convert(
                os.path.join(tmp, "canonical_hebrew.tex"), docx_p,
                lang="auto", style="auto", no_tikz=True,
            )
            docx2tex_convert(docx_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("hebrew_settings", c)
            self.assertIn(r"\section", c)
            self.assertLess(c.find("hyperref"), c.find("hebrew_settings"))
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_ipho_tex_docx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_ipho_he.tex", "sample_plot.png"))
            docx_p = os.path.join(tmp, "ipho.docx")
            rt_tex = os.path.join(tmp, "ipho_rt.tex")
            tex2docx_convert(
                os.path.join(tmp, "canonical_ipho_he.tex"), docx_p,
                lang="auto", style="auto",
            )
            docx2tex_convert(docx_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn(r"\iphoTitle", c)
            self.assertIn(r"\iphoPart", c)
            self.assertIn(r"\iphoqbox", c)
            self.assertIn(r"\begin{iphoSolution}", c)
            self.assertIn(r"\end{iphoSolution}", c)
            self.assertIn(r"\begin{iphomarkingscheme}", c)
            self.assertLess(c.find("ipho_olympiad_style"), c.find("hebrew_settings"))
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_review_en_and_he_tex_docx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_review_en.tex", "canonical_review_he.tex"))
            for name, expect_he in (("canonical_review_en.tex", False), ("canonical_review_he.tex", True)):
                docx_p = os.path.join(tmp, name.replace(".tex", ".docx"))
                rt_tex = os.path.join(tmp, name.replace(".tex", "_rt.tex"))
                tex2docx_convert(os.path.join(tmp, name), docx_p, lang="auto", style="auto", no_tikz=True)
                docx2tex_convert(docx_p, rt_tex, lang="auto", style="auto")
                with open(rt_tex, encoding="utf-8") as f:
                    c = f.read()
                self.assertIn("olympiad_review", c)
                self.assertIn(r"\begin{examplebox}", c)
                self.assertIn(r"\begin{warningbox}", c)
                if expect_he:
                    self.assertIn("hebrew_settings", c)
                    self.assertLess(c.find("olympiad_review"), c.find("hebrew_settings"))
                _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_english_tex_lyx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_multifile_main.tex", "sub_chapter.tex", "sample_plot.png"))
            lyx_p = os.path.join(tmp, "en.lyx")
            rt_tex = os.path.join(tmp, "en_from_lyx.tex")
            tex2lyx_convert(os.path.join(tmp, "canonical_multifile_main.tex"), lyx_p, lang="auto", style="auto")
            lyx2tex_convert(lyx_p, rt_tex, style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("Main Document", c)
            self.assertNotIn("hebrew_settings", c)
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_hebrew_tex_lyx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_hebrew.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            lyx_p = os.path.join(tmp, "he.lyx")
            rt_tex = os.path.join(tmp, "he_from_lyx.tex")
            tex2lyx_convert(os.path.join(tmp, "canonical_hebrew.tex"), lyx_p, lang="auto", style="auto")
            lyx2tex_convert(lyx_p, rt_tex, style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("hebrew_settings", c)
            self.assertIn(r"\section", c)
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_ipho_tex_lyx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_ipho_he.tex", "sample_plot.png"))
            lyx_p = os.path.join(tmp, "ipho.lyx")
            rt_tex = os.path.join(tmp, "ipho_from_lyx.tex")
            tex2lyx_convert(os.path.join(tmp, "canonical_ipho_he.tex"), lyx_p, lang="auto", style="auto")
            lyx2tex_convert(lyx_p, rt_tex, style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("ipho_olympiad_style", c)
            self.assertIn(r"\begin{iphoqblock}", c)
            self.assertIn(r"\end{iphoqblock}", c)
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_review_en_and_he_tex_lyx_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_review_en.tex", "canonical_review_he.tex"))
            for name in ("canonical_review_en.tex", "canonical_review_he.tex"):
                lyx_p = os.path.join(tmp, name.replace(".tex", ".lyx"))
                rt_tex = os.path.join(tmp, name.replace(".tex", "_from_lyx.tex"))
                tex2lyx_convert(os.path.join(tmp, name), lyx_p, lang="auto", style="auto")
                lyx2tex_convert(lyx_p, rt_tex, style="auto")
                with open(rt_tex, encoding="utf-8") as f:
                    c = f.read()
                self.assertIn("olympiad_review", c)
                _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_english_tex_md_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_english.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            md_p = os.path.join(tmp, "en.md")
            rt_tex = os.path.join(tmp, "en_from_md.tex")
            tex2md_convert(os.path.join(tmp, "canonical_english.tex"), md_p, lang="auto", style="auto", no_tikz=True)
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertNotIn("hebrew_settings", c)
            self.assertIn(r"\section", c)
            self.assertIn(r"\includegraphics", c)
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_hebrew_tex_md_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_hebrew.tex", "sample_plot.png", "refs.bib", "ieee.csl"))
            md_p = os.path.join(tmp, "he.md")
            rt_tex = os.path.join(tmp, "he_from_md.tex")
            tex2md_convert(os.path.join(tmp, "canonical_hebrew.tex"), md_p, lang="auto", style="auto", no_tikz=True)
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn("hebrew_settings", c)
            self.assertIn(r"\section", c)
            self.assertLess(c.find("hyperref"), c.find("hebrew_settings"))
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_ipho_tex_md_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_ipho_he.tex", "sample_plot.png"))
            md_p = os.path.join(tmp, "ipho.md")
            rt_tex = os.path.join(tmp, "ipho_from_md.tex")
            tex2md_convert(os.path.join(tmp, "canonical_ipho_he.tex"), md_p, lang="auto", style="auto")
            md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
            with open(rt_tex, encoding="utf-8") as f:
                c = f.read()
            self.assertIn(r"\iphoTitle", c)
            self.assertIn(r"\iphoPart", c)
            self.assertIn(r"\begin{iphoSolution}", c)
            self.assertIn(r"\end{iphoSolution}", c)
            self.assertIn(r"\begin{iphomarkingscheme}", c)
            self.assertLess(c.find("ipho_olympiad_style"), c.find("hebrew_settings"))
            _assert_xelatex_compiles(self, rt_tex)

    def test_roundtrip_review_en_and_he_tex_md_tex(self):
        with tempfile.TemporaryDirectory() as tmp:
            _copy_fixtures(tmp, ("canonical_review_en.tex", "canonical_review_he.tex"))
            for name, expect_he in (("canonical_review_en.tex", False), ("canonical_review_he.tex", True)):
                md_p = os.path.join(tmp, name.replace(".tex", ".md"))
                rt_tex = os.path.join(tmp, name.replace(".tex", "_from_md.tex"))
                tex2md_convert(os.path.join(tmp, name), md_p, lang="auto", style="auto", no_tikz=True)
                md2tex_convert(md_p, rt_tex, lang="auto", style="auto")
                with open(rt_tex, encoding="utf-8") as f:
                    c = f.read()
                self.assertIn("olympiad_review", c)
                for env in ("summarybox", "examplebox", "ideabox", "remarkbox", "warningbox"):
                    self.assertIn(f"\\begin{{{env}}}", c)
                if expect_he:
                    self.assertIn("hebrew_settings", c)
                    self.assertLess(c.find("olympiad_review"), c.find("hebrew_settings"))
                _assert_xelatex_compiles(self, rt_tex)


if __name__ == "__main__":
    unittest.main()
