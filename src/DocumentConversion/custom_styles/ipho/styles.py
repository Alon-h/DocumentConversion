"""
IPhO Style Definitions and Canonical Mappings (v1.1).

LaTeX Source of Truth: styles/ipho_olympiad_style.sty (v1.1, 2026/11/13)
LyX Module Source of Truth: styles/ipho_styling.module (2026/11/15)
"""

import re
from typing import Tuple
from ...config import IPHO_BLUE, IPHO_QBOX_BG, IPHO_UNASSIGNED_RED, RUBRIC_PALETTES

# ---------------------------------------------------------------------------
# Colors
# ---------------------------------------------------------------------------
COLOR_IPHO_BLUE = IPHO_BLUE
COLOR_QBOX_BG = IPHO_QBOX_BG
COLOR_UNASSIGNED_RED = IPHO_UNASSIGNED_RED

# ---------------------------------------------------------------------------
# Layout & Command Names
# ---------------------------------------------------------------------------
LYX_MODULE_NAME = "ipho_styling"
LATEX_PACKAGE_NAME = "ipho_olympiad_style"

# LyX Style / Inset Names (LyX 2.4 maps module underscores to spaces in .lyx files)
LYX_STYLE_TITLE = "IPhO Title"
LYX_STYLE_PART = "IPhO Part"
LYX_STYLE_QBOX = "Question Box"
LYX_STYLE_QBLOCK = "Question Block"
LYX_STYLE_SOLUTION = "IPhO Solution"
LYX_INSET_MARKING = "Flex IPhO Marking Scheme"
LYX_STYLE_MARK_ITEM = "Mark Item"
LYX_STYLE_MARK_SECTION = "Mark Section"

# LaTeX Command / Environment Names
TEX_CMD_TITLE = "iphoTitle"
TEX_CMD_PART = "iphoPart"
TEX_CMD_QBOX = "iphoqbox"
TEX_ENV_QBLOCK = "iphoqblock"
TEX_ENV_SOLUTION = "iphoSolution"
TEX_ENV_MARKING = "iphomarkingscheme"
TEX_CMD_MARK_ITEM = "iphomarkitem"
TEX_CMD_MARK_ROW = "iphomarkrow"
TEX_CMD_MARK_SECTION = "iphomarksection"

# Word Style Names (when using dedicated IPhO template)
WORD_STYLE_TITLE = "IPhO_Title"
WORD_STYLE_PART = "IPhO_Part"
WORD_STYLE_QBOX = "IPhO_QuestionBox"
WORD_STYLE_SOLUTION = "IPhO_Solution"
WORD_TBL_STYLE_QBOX = "IPhO_QuestionBoxTable"
WORD_TBL_STYLE_RUBRIC = {
    "red": "IPhO_RubricRed",
    "blue": "IPhO_RubricBlue",
    "gray": "IPhO_RubricGray",
}
WORD_STYLE_RUBRIC_SEC = {
    "red": "IPhO_RubricSectionRed",
    "blue": "IPhO_RubricSectionBlue",
    "gray": "IPhO_RubricSectionGray",
}
WORD_STYLE_UNASSIGNED_PTS = "IPhO_UnassignedPts"

# Legacy regex patterns kept for compatibility (balanced-brace helpers preferred)
RE_TEX_TITLE = re.compile(r'\\iphoTitle(?:\[(.*?)\])?\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}')
RE_TEX_PART = re.compile(r'\\iphoPart\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}')
RE_TEX_QBOX = re.compile(r'\\iphoqbox(?:\[(.*?)\])?\{([^{}]*)\}\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}')
RE_TEX_QBLOCK = re.compile(
    r'\\begin\{iphoqblock\}(?:\[(.*?)\])?\{([^{}]*)\}(.*?)\\end\{iphoqblock\}',
    re.DOTALL,
)
RE_TEX_SOLUTION = re.compile(r'\\begin\{iphoSolution\}(.*?)\\end\{iphoSolution\}', re.DOTALL)

RE_TEX_METADATA = {
    "qprefix": re.compile(r'\\qprefix\{([^}]*)\}'),
    "qnumber": re.compile(r'\\qnumber\{([^}]*)\}'),
    "examtype": re.compile(r'\\examtype\{([^}]*)\}'),
    "olympiadname": re.compile(r'\\olympiadname\{([^}]*)\}'),
    "languagever": re.compile(r'\\languagever\{([^}]*)\}'),
}


def get_rubric_palette(color_name: str = "red"):
    """Return rubric palette dict for 'red', 'blue', or 'gray'."""
    return RUBRIC_PALETTES.get((color_name or "red").strip().lower(), RUBRIC_PALETTES["red"])


def parse_points(pts_str: str) -> Tuple[float, str]:
    """Parse point string (e.g. '0.5', '1', '0', or empty) -> (numeric_value, display_string)."""
    clean = re.sub(r'\\(?:L|R|textenglish|texthebrew|en|he)\{([^{}]*)\}', r'\1', pts_str or "").strip()
    if not clean:
        return 0.0, "0"
    try:
        val = float(clean)
        disp = str(int(val)) if val.is_integer() else str(val)
        return val, disp
    except ValueError:
        return 0.0, clean


def format_points_label(val: float, lang: str = "hebrew") -> Tuple[str, bool]:
    """Format points label for question box -> (text, is_unassigned_or_zero)."""
    is_heb = (lang or "hebrew").lower() == "hebrew"
    if val <= 0.0:
        text = "0 נק'" if is_heb else "0 pts"
        return text, True
    disp = str(int(val)) if val.is_integer() else str(val)
    text = f"{disp} נק'" if is_heb else f"{disp} pts"
    return text, False


def format_part_points(val: float, lang: str = "hebrew") -> str:
    """Format total part points (e.g. '10 נקודות' or '10 points')."""
    disp = str(int(val)) if val.is_integer() else str(val)
    if (lang or "hebrew").lower() == "hebrew":
        return f"{disp} נקודות"
    return f"{disp} points"


def part_number_to_letter(idx: int) -> str:
    """Convert 1-based part index to capital letter (1 -> A, 2 -> B, etc.)."""
    if 1 <= idx <= 26:
        return chr(ord('A') + idx - 1)
    return str(idx)
