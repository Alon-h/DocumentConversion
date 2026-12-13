"""
Unified language and document-style auto-detection for .tex, .lyx, and .docx files.

Prevents English documents from accidentally being processed as RTL/Hebrew
(e.g., due to hardcoded Hebrew defaults, Hebrew comments in preambles, or
Hebrew LabelString definitions in LyX local layouts).
"""

import os
import re
import zipfile
from typing import Optional

from lxml import etree

from ..config import RTL_LANGUAGES, RTL_CHAR_PATTERN, W

_RTL_RE = re.compile(RTL_CHAR_PATTERN)
_LATIN_RE = re.compile(r"[A-Za-z]")


def _count_script_chars(text: str):
    """Count RTL characters vs Latin ASCII letters in plain text."""
    rtl = len(_RTL_RE.findall(text))
    latin = len(_LATIN_RE.findall(text))
    return rtl, latin


def _decide_from_counts(rtl: int, latin: int) -> str:
    """Decide 'hebrew' vs 'english' from character counts."""
    total = rtl + latin
    if total == 0:
        return "english"
    # Require either >= 15 RTL chars AND >= 8% share, or >= 15% share for short texts
    ratio = rtl / total
    if (rtl >= 15 and ratio >= 0.08) or (rtl >= 3 and ratio >= 0.15):
        return "hebrew"
    return "english"


def _strip_tex_noise(body: str) -> str:
    """Strip TeX comments, command names, and math labels before counting prose chars."""
    # Remove comments (not escaped \%)
    text = re.sub(r"(?<!\\)%[^\n]*", "", body)
    # Remove label/ref/cite/includegraphics/begin/end arguments so ASCII keys don't skew Latin counts
    text = re.sub(
        r"\\(?:label|ref|eqref|pageref|figref|tabref|secref|cite|includegraphics|begin|end|usepackage|documentclass)"
        r"(?:\[[^\]]*\])?\{[^}]*\}",
        " ",
        text,
    )
    # Remove LaTeX control sequences
    text = re.sub(r"\\[A-Za-z@]+\*?", " ", text)
    return text


def detect_tex_language(tex_content: str) -> str:
    """Detect language ('hebrew' or 'english') from raw LaTeX source.

    Checks explicit preamble declarations first, then falls back to counting
    RTL vs Latin characters in the document body (ignoring comments & commands).
    """
    if r"\begin{document}" in tex_content:
        preamble, body = tex_content.split(r"\begin{document}", 1)
    else:
        preamble, body = "", tex_content

    # Strip comments from preamble
    clean_preamble = re.sub(r"(?<!\\)%[^\n]*", "", preamble)

    # 1. Explicit primary language declarations in preamble
    m_poly = re.search(r"\\setdefaultlanguage(?:\[[^\]]*\])?\{([^}]+)\}", clean_preamble)
    if m_poly:
        lang_val = m_poly.group(1).strip().lower()
        return "hebrew" if lang_val in RTL_LANGUAGES else "english"

    m_babel_main = re.search(r"\\babelprovide\[[^\]]*\bmain\b[^\]]*\]\{([^}]+)\}", clean_preamble)
    if m_babel_main:
        lang_val = m_babel_main.group(1).strip().lower()
        return "hebrew" if lang_val in RTL_LANGUAGES else "english"

    # Explicit babel class/package option: last language in \usepackage[...,hebrew]{babel}
    m_babel = re.search(r"\\usepackage\[([^\]]+)\]\{babel\}", clean_preamble)
    if m_babel:
        opts = [o.strip().lower() for o in m_babel.group(1).split(",")]
        for opt in reversed(opts):
            if "=" in opt:
                k, v = [x.strip() for x in opt.split("=", 1)]
                if k == "main":
                    return "hebrew" if v in RTL_LANGUAGES else "english"
            elif opt in RTL_LANGUAGES:
                return "hebrew"
            elif opt in ("english", "american", "british", "usenglish", "ukenglish"):
                return "english"

    # Explicit hebrew_settings, russian_problems (which loads hebrew_settings), or olympiad_review[hebrew|rtl]
    if re.search(r"\\usepackage(?:\[[^\]]*\])?\{(?:hebrew_settings|russian_problems)\}", clean_preamble):
        return "hebrew"
    if re.search(r"\\usepackage\[[^\]]*\b(?:hebrew|rtl)\b[^\]]*\]\{olympiad_review\}", clean_preamble):
        return "hebrew"

    # 2. Body-only script ratio (never fooled by preamble macros or comments)
    clean_body = _strip_tex_noise(body)
    rtl, latin = _count_script_chars(clean_body)
    return _decide_from_counts(rtl, latin)


def detect_lyx_language(lyx_content: str) -> str:
    """Detect language ('hebrew' or 'english') from a .lyx file.

    Reads the canonical `\\language` directive inside `\\begin_header ... \\end_header`
    ONLY (ignoring local layout LabelStrings, which may contain Hebrew strings
    inside an English document like PC2026_P3.lyx).
    """
    header_m = re.search(r"\\begin_header\b(.*?)\\end_header\b", lyx_content, flags=re.DOTALL)
    if header_m:
        header = header_m.group(1)
        # Strip \begin_local_layout ... \end_local_layout and \begin_preamble ... \end_preamble
        header_clean = re.sub(
            r"\\begin_local_layout\b.*?\\end_local_layout\b", "", header, flags=re.DOTALL
        )
        header_clean = re.sub(
            r"\\begin_preamble\b.*?\\end_preamble\b", "", header_clean, flags=re.DOTALL
        )
        lang_m = re.search(r"^\\language\s+(\S+)", header_clean, flags=re.MULTILINE)
        if lang_m:
            lang_val = lang_m.group(1).strip().lower()
            if lang_val in RTL_LANGUAGES:
                return "hebrew"
            if lang_val in ("english", "american", "british", "canadian", "australian", "newzealand"):
                return "english"

    # Fallback: count characters in \begin_body ... \end_body
    body_m = re.search(r"\\begin_body\b(.*?)\\end_body\b", lyx_content, flags=re.DOTALL)
    body = body_m.group(1) if body_m else lyx_content
    body_clean = re.sub(r"\\[A-Za-z_]+.*", "", body)
    rtl, latin = _count_script_chars(body_clean)
    return _decide_from_counts(rtl, latin)


def detect_docx_language(docx_path: str) -> str:
    """Detect language ('hebrew' or 'english') from a .docx file's body text.

    Relies on actual character counts in `word/document.xml` text nodes
    (not just `<w:bidi/>`, since some Hebrew DOCX files lack paragraph `<w:bidi/>`
    while some English templates had stray `<w:bidi/>` tags).
    """
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if "word/document.xml" not in zin.namelist():
                return "english"
            data = zin.read("word/document.xml")
        root = etree.fromstring(data)
        # Gather prose text from <w:t> (excluding math <m:t> so Latin math variables don't overwhelm Hebrew prose)
        text = " ".join((t.text or "") for t in root.iter(W("t")))
        rtl, latin = _count_script_chars(text)
        return _decide_from_counts(rtl, latin)
    except Exception:
        return "english"


def detect_md_language(md_content: str) -> str:
    """Detect language ('hebrew' or 'english') from a Markdown document.

    Checks YAML frontmatter (`lang:` / `dir:`) first, then falls back to
    counting RTL vs Latin characters in prose (stripping code blocks, inline code,
    LaTeX math, HTML tags/comments, and link/image URLs).
    """
    text = md_content or ""
    # 1. YAML frontmatter check
    fm_m = re.match(r"^\ufeff?\s*---\s*\r?\n([\s\S]*?)\r?\n---(?:\s*\r?\n|$)", text)
    if fm_m:
        fm = fm_m.group(1)
        lang_m = re.search(r"^\s*lang\s*:\s*['\"]?([A-Za-z_-]+)['\"]?", fm, re.MULTILINE | re.IGNORECASE)
        if lang_m:
            lv = lang_m.group(1).strip().lower()
            if lv in RTL_LANGUAGES or lv in ("he", "heb", "he-il", "ar", "fa", "ur"):
                return "hebrew"
            if lv in ("en", "eng", "en-us", "en-gb", "english"):
                return "english"
        dir_m = re.search(r"^\s*dir\s*:\s*['\"]?(rtl|ltr)['\"]?", fm, re.MULTILINE | re.IGNORECASE)
        if dir_m:
            return "hebrew" if dir_m.group(1).lower() == "rtl" else "english"
        text = text[fm_m.end():]

    # 2. Strip fenced code blocks, inline code, math, HTML tags/comments, and link URLs
    clean = re.sub(r"```[\s\S]*?```|~~~[\s\S]*?~~~", " ", text)
    clean = re.sub(r"`[^`\n]*`", " ", clean)
    clean = re.sub(r"\$\$[\s\S]*?\$\$|\$[^$\n]+\$", " ", clean)
    clean = re.sub(r"<!--[\s\S]*?-->|<[^>]+>", " ", clean)
    clean = re.sub(r"\]\([^)]*\)", "]", clean)
    clean = re.sub(r">\s*\[![A-Za-z]+\]", " ", clean)
    rtl, latin = _count_script_chars(clean)
    return _decide_from_counts(rtl, latin)


def detect_language(input_path: str, explicit_lang: Optional[str] = "auto") -> str:
    """Resolve document language: returns explicit_lang if provided (not 'auto'),
    otherwise inspects the file at input_path.
    """
    if explicit_lang and explicit_lang.lower() != "auto":
        return explicit_lang.lower()

    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".docx":
        return detect_docx_language(input_path)

    from .tex_utils import read_file_robustly
    content, _ = read_file_robustly(input_path)
    if ext == ".lyx":
        return detect_lyx_language(content)
    if ext in (".md", ".markdown"):
        return detect_md_language(content)
    return detect_tex_language(content)


def detect_style_from_text(content: str, explicit_style: Optional[str] = "auto",
                           extra_dirs: Optional[list] = None) -> str:
    """Detect document style ('general', 'ipho', 'review', or custom YAML style) from text."""
    if explicit_style and explicit_style.lower() not in ("auto", ""):
        return explicit_style.lower()

    # Check Markdown YAML frontmatter explicit style declaration
    fm_m = re.match(r"^\ufeff?\s*---\s*\r?\n([\s\S]*?)\r?\n---(?:\s*\r?\n|$)", content or "")
    if fm_m:
        fm = fm_m.group(1)
        st_m = re.search(r"^\s*style\s*:\s*['\"]?([A-Za-z_-]+)['\"]?", fm, re.MULTILINE | re.IGNORECASE)
        if st_m:
            sv = st_m.group(1).strip().lower()
            if sv in ("ipho", "review", "general"):
                return sv
        if re.search(r"^\s*(?:reviewtitle|revieworg|reviewsubtitle)\s*:", fm, re.MULTILINE | re.IGNORECASE):
            return "review"

    # Check IPhO markers
    if (
        "ipho_olympiad_style" in content
        or "russian_problems" in content
        or "ipho_styling" in content
        or re.search(r"\\(?:iphoTitle|iphoPart|iphoqbox|iphoqblock|iphoSolution|iphomarkingscheme)\b", content)
        or re.search(r"\\begin_layout\s+(?:IPhO[ _]Title|IPhO[ _]Part|Question[ _]Box|Question[ _]Block|IPhO[ _]Solution)\b", content)
        or re.search(r"^>\s*\[!QUESTION\]\s+[^\n]*(?:\d+(?:\.\d+)?\s*(?:נק['׳\"]?|pts)|\(\s*\d+)", content, re.MULTILINE)
        or "::: ipho-" in content
    ):
        return "ipho"

    # Check Olympiad Review markers
    if (
        "olympiad_review" in content
        or re.search(r"\\(?:makereviewtitle|reviewtitle)\b", content)
        or re.search(r"\\begin\{(?:summarybox|examplebox|ideabox|remarkbox|warningbox)\}", content)
        or (
            re.search(r"^>\s*\[!(?:SUMMARY|EXAMPLE)\]", content, re.MULTILINE)
            and re.search(r"^>\s*\*[^*\n]+(?:—|-)[^*\n]+\*\s*$", content, re.MULTILINE)
        )
    ):
        return "review"

    # Check declarative custom YAML styles
    from ..custom_styles.yaml_loader import detect_custom_style_from_text
    custom_st = detect_custom_style_from_text(content, extra_dirs=extra_dirs)
    if custom_st:
        return custom_st

    return "general"


def detect_docx_style(docx_path: str, explicit_style: Optional[str] = "auto",
                      extra_dirs: Optional[list] = None) -> str:
    """Detect document style ('general', 'ipho', 'review', or custom YAML style) from a .docx file."""
    if explicit_style and explicit_style.lower() not in ("auto", ""):
        return explicit_style.lower()

    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            if "word/document.xml" not in zin.namelist():
                return "general"
            xml = zin.read("word/document.xml").decode("utf-8", errors="replace")

        # Named styleIds take priority (resilient even when user changes colors in template!)
        if (
            "IPhO_Title" in xml
            or "IPhO_QuestionBox" in xml
            or "IPhO_Rubric" in xml
            or ('w:fill="F7F7F7"' in xml and 'w:color="004B87"' in xml)
            or 'w:fill="B91C1C"' in xml
        ):
            return "ipho"

        review_style_markers = (
            "Review_Title",
            "Review_Subtitle",
            "Review_SummaryBox",
            "Review_ExampleBox",
            "Review_IdeaBox",
            "Review_RemarkBox",
            "Review_WarningBox",
        )
        if any(m in xml for m in review_style_markers):
            return "review"

        # Legacy inline-color fallback for older converted Review docs
        review_fills = ('w:fill="EBF3FF"', 'w:fill="ECFAF4"', 'w:fill="F7F0FF"', 'w:fill="FEEEEE"')
        review_borders = ('w:color="057855"', 'w:color="1D4ED8"', 'w:color="6B21A8"', 'w:color="D22323"')
        if any(f in xml for f in review_fills) and any(b in xml for b in review_borders):
            return "review"

        # Declarative custom YAML styles
        from ..custom_styles.yaml_loader import detect_custom_style_from_docx_xml
        dirs = [os.path.dirname(os.path.abspath(docx_path))] + list(extra_dirs or [])
        custom_st = detect_custom_style_from_docx_xml(xml, extra_dirs=dirs)
        if custom_st:
            return custom_st
    except Exception:
        pass
    return "general"


def detect_style(input_path: str, explicit_style: Optional[str] = "auto") -> str:
    """Resolve document style ('general', 'ipho', 'review', or custom YAML style) for any file."""
    if explicit_style and explicit_style.lower() not in ("auto", ""):
        return explicit_style.lower()

    ext = os.path.splitext(input_path)[1].lower()
    if ext == ".docx":
        return detect_docx_style(input_path, explicit_style)

    from .tex_utils import read_file_robustly
    content, _ = read_file_robustly(input_path)
    return detect_style_from_text(content, explicit_style, extra_dirs=[os.path.dirname(os.path.abspath(input_path))])
