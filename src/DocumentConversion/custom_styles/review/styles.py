"""
Olympiad Review Style Definitions (olympiad_review.sty v1.1).

Supports both English (LTR) and Hebrew ([hebrew]/[rtl]) review guides,
including metadata/title macros and all 5 colored tcolorbox environments.
"""

from ...config import REVIEW_BOX_PALETTES, IPHO_BLUE

LATEX_PACKAGE_NAME = "olympiad_review"
REVIEW_BOX_ENVS = ("summarybox", "examplebox", "ideabox", "remarkbox", "warningbox")
COLOR_TITLE_BLUE = IPHO_BLUE
COLOR_SUBTITLE_GRAY = "5A6678"

# Word style IDs (defined in template_review_*.docx & BuildingBlocks.dotx)
WORD_STYLE_TITLE = "Review_Title"
WORD_STYLE_SUBTITLE = "Review_Subtitle"
REVIEW_BOX_WORD_STYLES = {
    "summarybox": "Review_SummaryBox",
    "examplebox": "Review_ExampleBox",
    "ideabox": "Review_IdeaBox",
    "remarkbox": "Review_RemarkBox",
    "warningbox": "Review_WarningBox",
}
WORD_STYLE_TO_REVIEW_ENV = {v: k for k, v in REVIEW_BOX_WORD_STYLES.items()}


def get_box_palette(env_name: str):
    return REVIEW_BOX_PALETTES.get(env_name, REVIEW_BOX_PALETTES["summarybox"])


def format_box_title(env_name: str, raw_title: str, number_str: str, is_hebrew: bool) -> str:
    pal = get_box_palette(env_name)
    if not pal["numbered"]:
        return raw_title.strip()
    prefix = pal["he_prefix"] if is_hebrew else pal["en_prefix"]
    if raw_title.strip():
        return f"{prefix} {number_str}: {raw_title.strip()}"
    return f"{prefix} {number_str}"
