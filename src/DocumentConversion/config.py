"""
Central configuration for DocumentTranslator.

All paths, constants, color maps, XML namespaces, and shared settings live here
so every converter module imports from one place.
"""

import os
import shutil

# ---------------------------------------------------------------------------
# Package root & bundled assets
# ---------------------------------------------------------------------------

PACKAGE_DIR = os.path.dirname(os.path.abspath(__file__))
REPO_ROOT = os.path.abspath(os.path.join(PACKAGE_DIR, "..", ".."))
STYLES_DIR = os.path.join(REPO_ROOT, "styles")
TEMPLATES_DIR = os.path.join(REPO_ROOT, "templates")

# ---------------------------------------------------------------------------
# Language & RTL
# ---------------------------------------------------------------------------

RTL_LANGUAGES = {"hebrew", "arabic", "farsi", "persian", "urdu"}

DEFAULT_LANGUAGE = "auto"

# Regex character classes for RTL detection
HEBREW_CHAR_PATTERN = r"[\u0590-\u05FF]"
RTL_CHAR_PATTERN = r"[\u0590-\u06FF\u0750-\u077F\uFB50-\uFDFF\uFE70-\uFEFF]"

# ---------------------------------------------------------------------------
# Named colors  (LaTeX color names -> hex, no '#' prefix)
# ---------------------------------------------------------------------------

COLORS = {
    "red": "FF0000", "green": "008000", "blue": "0000FF",
    "black": "000000", "white": "FFFFFF", "gray": "808080",
    "grey": "808080", "yellow": "FFFF00", "orange": "FFA500",
    "purple": "800080", "cyan": "00FFFF", "magenta": "FF00FF",
    "brown": "A52A2A", "pink": "FFC0CB", "violet": "EE82EE",
    "darkgray": "404040", "darkgrey": "404040",
    "lightgray": "D3D3D3", "lightgrey": "D3D3D3",
    # Custom colors from physics_macros.sty, ipho_olympiad_style.sty, olympiad_review.sty
    "notered": "FF1A1A",
    "thoughtblue": "1A1AFF",
    "iphoblue": "004B87",
    "qboxbg": "F7F7F7",
    "unassignedred": "D20000",
    "myblue": "1D4ED8",
    "mylightblue": "EBF3FF",
    "mygreen": "057855",
    "mylightgreen": "ECFAF4",
    "myred": "D22323",
    "mylightred": "FEEEEE",
    "mypurple": "6B21A8",
    "mylightpurple": "F7F0FF",
    "mygray": "5A6678",
    "mydark": "141E30",
    "rubricborder": "B91C1C",
    "rubricheaderbg": "B91C1C",
    "rubricheadertext": "FFFFFF",
    "rubricsecbg": "FEE2E2",
}

# IPhO-specific colors
IPHO_BLUE = "004B87"            # RGB(0, 75, 135)
IPHO_QBOX_BG = "F7F7F7"         # gray 0.97
IPHO_UNASSIGNED_RED = "D20000"  # RGB(210, 0, 0)

# IPhO v1.1 Rubric palettes (\setrubriccolor{red|blue|gray})
RUBRIC_PALETTES = {
    "red": {
        "border": "B91C1C",
        "header_bg": "B91C1C",
        "header_text": "FFFFFF",
        "sec_bg": "FEE2E2",
    },
    "blue": {
        "border": "004B87",
        "header_bg": "004B87",
        "header_text": "FFFFFF",
        "sec_bg": "E0EEF9",
    },
    "gray": {
        "border": "505050",
        "header_bg": "5A5A5A",
        "header_text": "FFFFFF",
        "sec_bg": "EBEBEB",
    },
}

# Olympiad Review v1.1 callout box palettes
REVIEW_BOX_PALETTES = {
    "summarybox": {
        "border": "004B87",
        "bg": "EBF3FF",
        "title_bg": "004B87",
        "title_text": "FFFFFF",
        "en_prefix": "",
        "he_prefix": "",
        "numbered": False,
        "within_section": False,
    },
    "examplebox": {
        "border": "057855",
        "bg": "ECFAF4",
        "title_bg": "057855",
        "title_text": "FFFFFF",
        "en_prefix": "Example",
        "he_prefix": "דוגמה",
        "numbered": True,
        "within_section": True,
    },
    "ideabox": {
        "border": "1D4ED8",
        "bg": "EBF3FF",
        "title_bg": "1D4ED8",
        "title_text": "FFFFFF",
        "en_prefix": "Idea",
        "he_prefix": "רעיון",
        "numbered": True,
        "within_section": False,
    },
    "remarkbox": {
        "border": "6B21A8",
        "bg": "F7F0FF",
        "title_bg": "6B21A8",
        "title_text": "FFFFFF",
        "en_prefix": "Remark",
        "he_prefix": "הערה",
        "numbered": True,
        "within_section": False,
    },
    "warningbox": {
        "border": "D22323",
        "bg": "FEEEEE",
        "title_bg": "D22323",
        "title_text": "FFFFFF",
        "en_prefix": "Warning",
        "he_prefix": "אזהרה",
        "numbered": True,
        "within_section": False,
    },
}

# ---------------------------------------------------------------------------
# Image handling
# ---------------------------------------------------------------------------

IMAGE_EXTENSIONS = [".png", ".jpg", ".jpeg", ".PNG", ".JPG", ".JPEG", ".pdf"]

# ---------------------------------------------------------------------------
# LyX export format priority
# ---------------------------------------------------------------------------

LYX_EXPORT_FORMATS = ["xetex", "pdflatex", "latex", "luatex"]

# ---------------------------------------------------------------------------
# Word / OOXML namespaces
# ---------------------------------------------------------------------------

OOXML_NS = {
    "w":  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m":  "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r":  "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a":  "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
}


def W(tag: str) -> str:
    """Build a fully-qualified OOXML wordprocessingml tag name."""
    return f'{{{OOXML_NS["w"]}}}{tag}'


def M(tag: str) -> str:
    """Build a fully-qualified OOXML math tag name."""
    return f'{{{OOXML_NS["m"]}}}{tag}'

# ---------------------------------------------------------------------------
# Marker tokens injected into TeX before Pandoc and resolved in post-processing
# ---------------------------------------------------------------------------

EQMARKER      = "EQMARKER"
CAPMARKER     = "CAPMARKER"
LBLMARKER     = "LBLMARKER"
REFMARKER     = "REFMARKER"
PAGEREFMARKER = "PAGEREFMARKER"
UNNUMMARKER   = "UNNUMMARKERX"
TOCMARKER     = "TOCMARKERX"

# ---------------------------------------------------------------------------
# Cross-reference prefixes
# ---------------------------------------------------------------------------

HEBREW_REF_PREFIXES = {
    "figure":  "איור",
    "table":   "טבלה",
    "section": "סעיף",
    "chapter": "פרק",
    "theorem": "משפט",
    "lemma":   "למה",
    "equation": "משוואה",
}

ENGLISH_REF_PREFIXES = {
    "figure":  "Figure",
    "table":   "Table",
    "section": "Section",
    "chapter": "Chapter",
    "theorem": "Theorem",
    "lemma":   "Lemma",
    "equation": "Equation",
}

# ---------------------------------------------------------------------------
# Default page geometry (A4 in twips: 1 twip = 1/20 pt = 1/1440 inch)
# ---------------------------------------------------------------------------

A4_WIDTH_TWIPS = 11906    # 210 mm
A4_HEIGHT_TWIPS = 16838   # 297 mm
DEFAULT_MARGIN_TWIPS = 1440  # 1 inch

# ---------------------------------------------------------------------------
# External tool paths (auto-detected; can be overridden)
# ---------------------------------------------------------------------------

LYX_PATH = os.environ.get("LYX_PATH", "lyx")
TEX2LYX_PATH = os.environ.get(
    "TEX2LYX_PATH",
    r"C:\Users\Alon\AppData\Local\Programs\LyX 2.4\bin\tex2lyx.exe",
)


def _find_pandoc():
    env_p = os.environ.get("PANDOC_PATH")
    if env_p and (os.path.exists(env_p) or shutil.which(env_p)):
        return env_p
    candidates = [
        "pandoc",
        os.path.join(PACKAGE_DIR, "..", "Pandoc", "pandoc.exe"),
        os.path.join(PACKAGE_DIR, "..", "pandoc.exe"),
        r"C:\Users\Alon\AppData\Local\Pandoc\pandoc.exe",
        r"C:\Users\Alon\AppData\Local\Programs\Pandoc\pandoc.exe",
        r"C:\Program Files\Pandoc\pandoc.exe",
    ]
    for c in candidates:
        try:
            if shutil.which(c) or os.path.exists(c):
                return c
        except Exception:
            pass
    return "pandoc"


PANDOC_PATH = _find_pandoc()
