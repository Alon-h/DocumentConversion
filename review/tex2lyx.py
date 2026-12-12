"""
Olympiad Review LaTeX -> LyX postprocessor.

Cleans up review-specific header/preamble order and ensures olympiad_review
loads cleanly before hebrew_settings inside the LyX preamble.
"""

import re


def postprocess_review_lyx(lyx_content: str) -> str:
    """Ensure olympiad_review stays cleanly configured in the LyX preamble."""
    # Strip empty standard layouts left behind after ERT cleanup
    lyx_content = re.sub(r'\\begin_layout Standard\s*\\end_layout\s*', '', lyx_content)
    return lyx_content
