"""
Post-conversion integrity & structural audit for `.docx`, `.tex`, `.lyx`, `.md`, and `.pdf`.

Exposed via `docconv check <file>` and `--verify` on conversions.
"""

from dataclasses import dataclass, field
import os
import re
import zipfile
from typing import Dict, List, Optional

from lxml import etree

from ..config import RTL_LANGUAGES, W, M


INTERNAL_MARKERS = (
    "EQMARKER",
    "CAPMARKER",
    "LBLMARKER",
    "REFMARKER",
    "PAGEREFMARKER",
    "UNNUMMARKERX",
    "IPHOTITLESTART",
    "IPHOPARTMARKER",
    "IPHOQBOXSTART",
    "IPHORUBRICSTART",
    "REVTITLEMARKER",
    "REVBOXSTART",
    "TOCMARKERX",
    "CBOXSTART",
    "CPARASTART",
    "CPARACMD",
    "MDDMATH",
    "MDANCHOR",
    "MDREF",
    "MDCLRSTART",
    "MDTOC",
    "MDIPHO",
    "MDREV",
    "MD2TEX",
)


@dataclass
class VerificationReport:
    path: str
    format: str
    status: str  # "PASS", "WARN", "FAIL"
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    stats: Dict[str, object] = field(default_factory=dict)

    def format_report(self) -> str:
        stat_str = ", ".join(f"{k}={v}" for k, v in self.stats.items())
        lines = [f"[ Verify ] {self.status}: {self.path} ({self.format})" + (f" [{stat_str}]" if stat_str else "")]
        for e in self.errors:
            lines.append(f"  ERROR: {e}")
        for w in self.warnings:
            lines.append(f"  WARN : {w}")
        return "\n".join(lines)


def _finalize_status(errors: List[str], warnings: List[str]) -> str:
    if errors:
        return "FAIL"
    if warnings:
        return "WARN"
    return "PASS"


def verify_docx(docx_path: str, expected_lang: Optional[str] = None) -> VerificationReport:
    """Inspect a generated `.docx` for ZIP/XML validity, leftover markers, tokens, and BiDi leaks."""
    errors: List[str] = []
    warnings: List[str] = []
    stats: Dict[str, object] = {}

    if not os.path.isfile(docx_path):
        return VerificationReport(docx_path, "docx", "FAIL", errors=[f"File not found: {docx_path}"])

    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            names = zin.namelist()
            if "word/document.xml" not in names:
                return VerificationReport(docx_path, "docx", "FAIL", errors=["Missing word/document.xml"])

            doc_bytes = zin.read("word/document.xml")
            doc_xml = doc_bytes.decode("utf-8", errors="replace")
            try:
                root = etree.fromstring(doc_bytes)
            except etree.XMLSyntaxError as exc:
                errors.append(f"Invalid XML in word/document.xml: {exc}")
                root = None

            for req_part in ("word/styles.xml", "word/_rels/document.xml.rels"):
                if req_part in names:
                    try:
                        etree.fromstring(zin.read(req_part))
                    except etree.XMLSyntaxError as exc:
                        errors.append(f"Invalid XML in {req_part}: {exc}")

            leftovers = [m for m in INTERNAL_MARKERS if m in doc_xml]
            if leftovers:
                errors.append(f"Leftover internal marker token(s) in document.xml: {', '.join(leftovers)}")

            # Check unreplaced {{TOKEN}} placeholders in header/footer parts
            unreplaced_tokens: List[str] = []
            for hpart in names:
                if re.match(r"word/(?:header|footer)\d*\.xml$", hpart):
                    hxml = zin.read(hpart).decode("utf-8", errors="replace")
                    for tm in re.findall(r"\{\{[A-Z0-9_]+\}\}", hxml):
                        if tm not in unreplaced_tokens:
                            unreplaced_tokens.append(f"{hpart}:{tm}")
            if unreplaced_tokens:
                warnings.append(f"Unreplaced template placeholder(s): {', '.join(unreplaced_tokens)}")

            if root is not None:
                stats["paragraphs"] = sum(1 for _ in root.iter(W("p")))
                stats["tables"] = sum(1 for _ in root.iter(W("tbl")))
                stats["oMath"] = sum(1 for _ in root.iter(M("oMath")))
                stats["images"] = sum(1 for _ in root.iter(W("drawing")))
                stats["fields"] = sum(1 for _ in root.iter(W("fldSimple"))) + sum(1 for _ in root.iter(W("instrText")))

            bidi_on = len(re.findall(r'<w:bidi(?:\s*/>|\s+w:val="(?:1|true)")', doc_xml))
            rtl_on = len(re.findall(r'<w:rtl(?:\s*/>|\s+w:val="(?:1|true)")', doc_xml))
            stats["bidi"] = bidi_on
            stats["rtl"] = rtl_on

            if expected_lang:
                is_rtl = expected_lang.lower() in RTL_LANGUAGES
                if not is_rtl and (bidi_on > 0 or rtl_on > 0):
                    errors.append(f"RTL/BiDi leak in LTR ({expected_lang}) DOCX: bidi={bidi_on}, rtl={rtl_on}")
                elif is_rtl and stats.get("paragraphs", 0) and bidi_on == 0 and rtl_on == 0:
                    warnings.append("Hebrew/RTL document has 0 <w:bidi/> and 0 <w:rtl/> tags.")

    except zipfile.BadZipFile:
        errors.append("Corrupt DOCX archive (BadZipFile).")

    return VerificationReport(docx_path, "docx", _finalize_status(errors, warnings), errors, warnings, stats)


def verify_tex(tex_path: str, compile_check: bool = False) -> VerificationReport:
    """Check `.tex` for leftover markers, env balance, load order, missing images, and optional XeLaTeX."""
    errors: List[str] = []
    warnings: List[str] = []
    stats: Dict[str, object] = {}

    if not os.path.isfile(tex_path):
        return VerificationReport(tex_path, "tex", "FAIL", errors=[f"File not found: {tex_path}"])

    from .tex_utils import read_file_robustly
    content, enc = read_file_robustly(tex_path)
    stats["encoding"] = enc

    leftovers = [m for m in INTERNAL_MARKERS if m in content]
    if leftovers:
        errors.append(f"Leftover internal marker(s): {', '.join(leftovers)}")

    if r"\begin{document}" not in content or r"\end{document}" not in content:
        errors.append("Missing \\begin{document} or \\end{document}.")

    # Balanced Olympiad / Review environments
    for env in (
        "iphoSolution", "iphomarkingscheme", "iphoqblock",
        "summarybox", "examplebox", "ideabox", "remarkbox", "warningbox",
    ):
        beg_n = len(re.findall(rf"\\begin\{{{env}\}}", content))
        end_n = len(re.findall(rf"\\end\{{{env}\}}", content))
        if beg_n != end_n:
            errors.append(f"Unbalanced environment '{env}': {beg_n} \\begin vs {end_n} \\end.")

    # v1.2 hebrew_settings late load order check
    if "hebrew_settings" in content and r"\begin{document}" in content:
        pre = content.split(r"\begin{document}", 1)[0]
        hs_m = re.search(r"\\usepackage(?:\[[^\]]*\])?\{hebrew_settings\}", pre)
        if hs_m:
            for pkg in ("geometry", "xcolor", "ipho_olympiad_style", "olympiad_review"):
                pm = re.search(rf"\\usepackage(?:\[[^\]]*\])?\{{{pkg}\}}", pre)
                if pm and pm.start() > hs_m.start():
                    warnings.append(f"Package '{pkg}' loads AFTER hebrew_settings (may violate v1.2 load order).")

    # Check referenced local image files exist
    tex_dir = os.path.dirname(os.path.abspath(tex_path))
    img_refs = re.findall(r"\\includegraphics(?:\[[^\]]*\])?\{([^}]+)\}", content)
    stats["images"] = len(img_refs)
    missing_imgs = []
    for raw_ref in img_refs:
        ref = raw_ref.strip()
        if os.path.isabs(ref) and os.path.isfile(ref):
            continue
        if any(os.path.isfile(os.path.join(tex_dir, ref + ext)) for ext in ("", ".png", ".jpg", ".jpeg", ".pdf", ".eps")):
            continue
        missing_imgs.append(ref)
    if missing_imgs:
        warnings.append(f"Missing referenced image file(s): {', '.join(missing_imgs[:5])}")

    if compile_check:
        from .pdf_export import compile_tex_to_pdf
        import tempfile
        with tempfile.TemporaryDirectory() as tmp:
            pdf_p = os.path.join(tmp, "verify_compile.pdf")
            try:
                compile_tex_to_pdf(tex_path, pdf_p, passes=1, timeout=120)
                stats["xelatex"] = "OK"
            except Exception as exc:
                errors.append(str(exc))
                stats["xelatex"] = "FAIL"

    return VerificationReport(tex_path, "tex", _finalize_status(errors, warnings), errors, warnings, stats)


def verify_lyx(lyx_path: str, expected_lang: Optional[str] = None) -> VerificationReport:
    """Audit `.lyx` header, language consistency, leftovers, sections, formulas, and ERTs."""
    errors: List[str] = []
    warnings: List[str] = []
    stats: Dict[str, object] = {}

    if not os.path.isfile(lyx_path):
        return VerificationReport(lyx_path, "lyx", "FAIL", errors=[f"File not found: {lyx_path}"])

    with open(lyx_path, encoding="utf-8", errors="replace") as f:
        c = f.read()

    if r"\begin_header" not in c or r"\begin_body" not in c:
        errors.append("Missing \\begin_header or \\begin_body in .lyx file.")

    lang_m = re.search(r"^\\language\s+(\S+)", c, re.MULTILINE)
    lyx_lang = lang_m.group(1) if lang_m else "?"
    stats["language"] = lyx_lang
    stats["sections"] = len(re.findall(r"\\begin_layout\s+(?:Sub)*(?:Section|Part|Chapter)\*?", c))
    stats["formulas"] = len(re.findall(r"\\begin_inset\s+Formula", c))
    ert_count = len(re.findall(r"\\begin_inset\s+ERT", c))
    stats["ert"] = ert_count

    leftovers = [m for m in INTERNAL_MARKERS if m in c]
    if leftovers:
        errors.append(f"Leftover internal marker(s): {', '.join(leftovers)}")

    if expected_lang:
        exp_lyx = "hebrew" if expected_lang.lower() in RTL_LANGUAGES else "english"
        if lyx_lang != exp_lyx:
            errors.append(f"Expected LyX language '{exp_lyx}', got '{lyx_lang}'.")

    if ert_count > 50:
        warnings.append(f"High ERT count ({ert_count}) in .lyx output.")

    return VerificationReport(lyx_path, "lyx", _finalize_status(errors, warnings), errors, warnings, stats)


def verify_md(md_path: str) -> VerificationReport:
    """Audit `.md` output for leftover markers, balanced code/math fences, and missing local images."""
    errors: List[str] = []
    warnings: List[str] = []
    stats: Dict[str, object] = {}

    if not os.path.isfile(md_path):
        return VerificationReport(md_path, "md", "FAIL", errors=[f"File not found: {md_path}"])

    with open(md_path, encoding="utf-8", errors="replace") as f:
        c = f.read()

    leftovers = [m for m in INTERNAL_MARKERS if m in c]
    if leftovers:
        errors.append(f"Leftover internal marker(s): {', '.join(leftovers)}")

    fence_lines = sum(1 for line in c.splitlines() if re.match(r"^\s*```", line))
    if fence_lines % 2 != 0:
        warnings.append(f"Odd number of ``` code fence lines ({fence_lines}).")

    display_dollars = len(re.findall(r"(?m)^\s*(?:>\s*)?\$\$\s*$", c))
    if display_dollars % 2 != 0:
        warnings.append(f"Odd number of $$ display math delimiter lines ({display_dollars}).")

    md_dir = os.path.dirname(os.path.abspath(md_path))
    imgs = re.findall(r"!\[[^\]]*\]\(([^)]+)\)", c)
    stats["images"] = len(imgs)
    missing = []
    for raw in imgs:
        p = raw.strip().split()[0].strip("<>")
        if re.match(r"^https?://", p, re.IGNORECASE):
            continue
        if not os.path.isabs(p) and not os.path.isfile(os.path.join(md_dir, p)):
            missing.append(p)
        elif os.path.isabs(p) and not os.path.isfile(p):
            missing.append(p)
    if missing:
        warnings.append(f"Missing local Markdown image(s): {', '.join(missing[:5])}")

    return VerificationReport(md_path, "md", _finalize_status(errors, warnings), errors, warnings, stats)


def verify_pdf(pdf_path: str) -> VerificationReport:
    """Verify `.pdf` exists, is non-empty, has %PDF- magic header, and estimate page count."""
    errors: List[str] = []
    warnings: List[str] = []
    stats: Dict[str, object] = {}

    if not os.path.isfile(pdf_path):
        return VerificationReport(pdf_path, "pdf", "FAIL", errors=[f"File not found: {pdf_path}"])

    sz = os.path.getsize(pdf_path)
    stats["bytes"] = sz
    if sz < 200:
        errors.append(f"PDF file suspiciously small ({sz} bytes).")
    with open(pdf_path, "rb") as f:
        hdr = f.read(8)
        raw = hdr + f.read()
    if not hdr.startswith(b"%PDF-"):
        errors.append("Invalid PDF header (does not start with %PDF-).")
    pages = len(re.findall(rb"/Type\s*/Page\b(?!s)", raw))
    if pages:
        stats["pages"] = pages

    return VerificationReport(pdf_path, "pdf", _finalize_status(errors, warnings), errors, warnings, stats)


def verify_file(path: str,
                *,
                expected_lang: Optional[str] = None,
                compile_check: bool = False) -> VerificationReport:
    """Dispatch verification by file extension."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return verify_docx(path, expected_lang=expected_lang)
    if ext == ".tex":
        return verify_tex(path, compile_check=compile_check)
    if ext == ".lyx":
        return verify_lyx(path, expected_lang=expected_lang)
    if ext in (".md", ".markdown"):
        return verify_md(path)
    if ext == ".pdf":
        return verify_pdf(path)
    return VerificationReport(path, ext.lstrip("."), "WARN", warnings=[f"No verifier available for '{ext}'"])
