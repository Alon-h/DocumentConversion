"""
DocumentTranslator — Three-way conversion between LaTeX, LyX, and Word (DOCX).

Supports both English and Hebrew documents, with special handling for
IPhO-style physics exam questions.

Conversion routes:
    .tex → .docx    tex2docx
    .docx → .tex    docx2tex
    .lyx → .tex     lyx2tex
    .tex → .lyx     tex2lyx
    .lyx → .docx    lyx2tex → tex2docx  (chained)
    .docx → .lyx    docx2tex → tex2lyx  (chained)
"""

__version__ = "0.1.0"
