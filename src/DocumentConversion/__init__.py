"""
DocumentTranslator — Four-way conversion between LaTeX, LyX, Word (DOCX), and Markdown.

Supports both English and Hebrew documents, with special handling for
IPhO-style physics exam questions and Olympiad Review guides.

Conversion routes (via canonical LaTeX hub):
    .tex  -> .docx / .lyx / .md / clean .tex
    .lyx  -> .tex  / .docx / .md
    .docx -> .tex  / .lyx  / .md
    .md   -> .tex  / .docx / .lyx
"""

__version__ = "0.6.0"
