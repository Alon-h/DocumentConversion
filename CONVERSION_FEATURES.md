# DocumentConversion — Comprehensive Feature & Conservation Matrix

This document provides an exhaustive reference of all checks, corrections, and layout features originally established in `tex2docx_native.py`, mapping how each feature must be conserved and handled across all four core conversion pipelines.

---

## 1. Feature Inventory from `tex2docx_native.py`

| # | Domain | Specific Mechanism in `tex2docx_native.py` | Purpose & Failure Mode Prevented |
|---|---|---|---|
| **1** | **Page Margins** | `extract_margins`: parses `\geometry{...}` / `\usepackage[...]{geometry}` (cm, mm, in, pt $\to$ twips).<br>`set_docx_margins`: patches `<w:sectPr><w:pgMar>` in Word XML. | Prevents Word from defaulting to 1-inch margins when custom LaTeX geometry was set (e.g. 1.5cm narrow margins). |
| **2** | **Section Numbering** | `UNNUMMARKERX` on `\section*`.<br>In XML: removes `w:numPr`, sets `ilvl=0, numId=0`.<br>Without template: `--number-sections`. | Prevents unnumbered headings (Abstract, Solutions, manual titles) from getting auto-numbered numbers (e.g. "1. Abstract"). |
| **3** | **Equation Numbering** | Detects `equation`, `align`, `gather`, `multline`.<br>Injects `EQMARKER<num>BKMK<bkmk>X`.<br>`make_numbered_eq_para`: center `ptab`, `oMath`, right `ptab`, `(`, SEQ field `SEQ Equation \* ARABIC`, `)`. | Enables Word's native, dynamic equation numbering and allows Ctrl+A $\to$ F9 field updates. |
| **4** | **Cross-References** | Maps `\label` $\to$ `BKMK_<safe>`.<br>Supports `\ref`, `\eqref`, `\autoref`, `\cref`, `\Cref`, `\figref`, `\tabref`, `\secref`, `\vref`, `\pageref`.<br>Smart Guesser resolves LyX prefix-less labels.<br>Injects localized prefixes ("איור ", "סעיף ", "Figure ", "Section "). | Produces native Word `<w:fldSimple w:instr=" REF BKMK \h ">` and `PAGEREF` fields instead of dead static text. |
| **5** | **Figure/Table Captions** | `CAPMARKERFigure` / `CAPMARKERTable`.<br>Injects SEQ fields `SEQ Figure \* ARABIC` / `SEQ Table \* ARABIC` + bookmarks.<br>Hebrew prefixes: "איור 1: ", "טבלה 1: ". | Dynamic figure and table caption numbering in Word with bookmark targets for cross-references. |
| **6** | **Centering & Floats** | `center_figure_styles`: patches styles in `word/styles.xml` to `jc=center`.<br>`center_tables`: sets `jc=center` and `bidiVisual` on `<w:tblPr>`.<br>`center_standalone_images`: centers drawing-only paragraphs.<br>Unpacks `\subfloat` and strips `subfigure`/`minipage`/`centering`. | Prevents image grid collapses, floating box corruption, and left-aligned Hebrew tables in Word. |
| **7** | **TikZ Diagrams** | `extract_and_render_tikz`: extracts `tikzpicture`, wraps in standalone LaTeX with preamble packages, compiles to PDF, converts to PNG (300 DPI via Poppler/Ghostscript) or SVG.<br>Replaces with `\includegraphics`. | Word cannot interpret TikZ code; must compile to crisp, resolution-independent raster/vector graphics. |
| **8** | **Image Scaling** | `resolve_relative_widths`: computes `text_width_pt = (11906 - left - right) / 20.0`, converts `0.48\textwidth`, `\linewidth`, `\columnwidth` to exact pt values. | Pandoc cannot calculate LaTeX relative macros; without explicit points, images in Word either collapse or overflow the page. |
| **9** | **Image Paths** | `resolve_image_paths`: resolves relative paths, removes quotes, checks extensions (`.png`, `.jpg`, `.jpeg`, `.pdf`). | Prevents Pandoc image load crashes ("image not found"). |
| **10** | **Text Colors** | `extract_textcolor_spans`: extracts `\textcolor{COLOR}{TEXT}` via balanced braces.<br>`inject_text_colors`: injects `<w:color w:val="HEX"/>` into Word runs. | Pandoc frequently strips or mishandles LaTeX `\textcolor` spans during DOCX generation. |
| **11** | **RTL Paragraphs** | `add_bidi_to_paragraphs`: injects `<w:bidi/>` into all `<w:pPr>` blocks except Bibliography. | Ensures right-to-left base paragraph direction in Word for Hebrew documents. |
| **12** | **RTL Run Aggression** | `add_rtl_to_runs`: in Hebrew paragraphs, aggressively tags neutral runs (numbers, colons, brackets, punctuation) and Latin runs with `<w:rtl/>`. Preserves LTR on code, URLs, explicit English. | Prevents colons, parentheses, and units from flipping backwards in Hebrew sentences (e.g. `(1)` becoming `)1(`). |
| **13** | **Complex Script Fonts** | `sync_complex_script_styles` in `styles.xml`: copies `ascii` font to `cs`, deletes `cstheme` attribute, copies `sz` $\to$ `szCs`, `b` $\to$ `bCs`, `i` $\to$ `iCs`. | Eliminates Word's stubborn bug where Hebrew text falls back to Times New Roman instead of David. |
| **14** | **Direct Formatting** | `clean_pandoc_direct_formatting`: strips hardcoded fonts and sizes from runs. | Allows the Word template's typography to govern instead of Pandoc's hardcoded overrides. |
| **15** | **Footnote BiDi** | Injects `<w:bidi/>` and `<w:rtl/>` into `word/footnotes.xml`. | Hebrew footnotes render right-aligned and right-to-left instead of defaulting to LTR. |
| **16** | **Abstract Title** | `fix_abstract_title`: translates `AbstractTitle` to "תקציר" and sets `<w:rtl/>`. | Replaces English "Abstract" heading with Hebrew equivalent. |
| **17** | **Multi-File Flattening** | `flatten_latex`: inlines `\input{...}` and `\include{...}` recursively, protects against circular inclusion. | Ensures multi-file projects are converted as a single coherent document. |
| **18** | **LyX Macro Cleanup** | `fix_lyx_macros`: strips `\providecommand` from preamble; converts `\global\long\def` $\to$ `\newcommand`. | Eliminates LyX export boilerplate that crashes Pandoc. |
| **19** | **LyX Symbol Normalization**| `replace_lyx_symbols`: converts `\textdegree`, `\textcelsius`, `\textmu`, `\textpm`, `\texttimes`, `\textOmega`, `\textquotedblplain` $\to$ Unicode. | Prevents Pandoc from silently dropping or misinterpreting text-mode symbols. |
| **20** | **Unsupported Math** | `sanitize_pandoc_unsupported_math`: `\intop` $\to$ `\int`, unwraps `\mathinner`, `\nicefrac` $\to$ `\frac`, converts `\cancelto{0}` $\to$ `\cancel`. | Prevents Pandoc MathML conversion crashes on non-standard LaTeX math macros. |
| **21** | **Bibliography & Citations** | Detects `\bibliography`, checks for English vs Hebrew context, runs `--citeproc --csl=ieee`. Skips `<w:bidi/>` on bibliography paragraphs. | Formats references according to IEEE style; keeps English bibliography entries strictly LTR in an RTL document. |
| **22** | **Table of Contents** | Detects `\tableofcontents`, translates to Word TOC field (`TOC \o "1-3" \h \z \u`). | Generates native dynamic Table of Contents in Word. |

---

## 2. Importance Matrix Across the 4 Conversion Pipelines

Every conversion direction has different structural requirements. The matrix below defines the priority level for each feature across the 4 core pipelines:
- **P0 (Critical)**: Required for error-free compilation, syntax validity, or basic document integrity.
- **P1 (High)**: Directly affects visual presentation, numbering accuracy, or bidi readability.
- **P2 (Medium)**: Cosmetic cleanup, redundancy reduction, or advanced layout polish.
- **N/A**: Not applicable in this conversion direction.

| Feature Domain | TeX $\to$ Word (`tex2docx`) | Word $\to$ TeX (`docx2tex`) | LyX $\to$ TeX (`lyx2tex`) | TeX $\to$ LyX (`tex2lyx`) |
|---|:---:|:---:|:---:|:---:|
| **Page Margins** | **P1** (set `<w:pgMar>` in XML) | **P0** (extract `<w:pgMar>`, inject `geometry`) | **P1** (export LyX margins to `geometry`) | **P1** (parse `geometry` to LyX header) |
| **Section Numbering** | **P1** (track unnum with `UNNUMMARKERX`) | **P0** (check `<w:numPr>`, emit `\section*` vs `\section`) | **P1** (preserve `Section` vs `Section*`) | **P1** (map `\section*` $\to$ `Section*`) |
| **Equation Numbering** | **P0** (inject SEQ fields & tabs) | **P1** (detect right-aligned `(N)`, make `\label`) | **P1** (LyX formula labels) | **P1** (parse formula labels to LyX insets) |
| **Cross-References** | **P0** (REF/PAGEREF field injection) | **P1** (Word REF $\to$ `\ref` / `\eqref`) | **P0** (smart guesser for LyX prefixes) | **P0** (map `\ref` $\to$ `CommandInset ref`) |
| **Figure/Table Captions** | **P0** (SEQ Figure/Table fields) | **P1** (reconstruct `\caption{...}\label{...}`) | **P1** (LyX float caption layouts) | **P1** (map `\caption` $\to$ LyX float caption) |
| **Table Layout & BiDi** | **P1** (center tables, `bidiVisual`) | **P0** (`longtable,booktabs,array,calc`) | **P1** (LyX tabular export) | **P1** (parse tabular to LyX insets) |
| **TikZ Diagrams** | **P0** (compile to standalone PNG/SVG) | **N/A** (embedded as raster/vector) | **P1** (preserve raw TikZ) | **P1** (preserve TikZ in ERT insets) |
| **Image Scaling & Paths** | **P0** (resolve `\textwidth` to exact pt) | **P0** (clean relative `media/...` paths) | **P1** (resolve relative image paths) | **P1** (Graphics inset path resolution) |
| **Text Colors** | **P1** (inject `<w:color>` into XML) | **P1** (Word color $\to$ `\textcolor`) | **P2** (preserve `\textcolor`) | **P1** (map to LyX font color markup) |
| **RTL / Hebrew Base** | **P0** (`<w:bidi/>` on paragraphs) | **P0** (strip `\RL`, use `hebrew_settings`) | **P0** (XeLaTeX polyglossia setup) | **P0** (`\language hebrew` in LyX header) |
| **RTL Run / Punctuation** | **P0** (run aggression fix for colons/brackets) | **P0** (fix leading punctuation, brackets/math) | **P1** (preserve natural Unicode order) | **P1** (avoid ERT splitting of sentences) |
| **Complex Script Fonts** | **P0** (sync `cs` fonts, delete `cstheme`) | **P0** (set David CLM in preamble) | **P0** (set David CLM fontspec) | **P0** (set non-TeX David CLM in header) |
| **Direct Formatting Strip** | **P1** (strip Pandoc rFonts/sz) | **P2** (clean inline font declarations) | **N/A** | **N/A** |
| **Footnotes** | **P1** (inject BiDi in footnotes.xml) | **P1** (convert to `\footnote{...}`) | **P1** (LyX footnote insets) | **P1** (map `\footnote` $\to$ Footnote inset) |
| **Multi-File Flattening** | **P0** (inline `\input` & `\include`) | **N/A** (Word is single-file) | **P0** (inline child `.lyx` / `.tex`) | **P1** (handle `\input` in LyX) |
| **LyX Macro Translation** | **P0** (`\global\long\def` $\to$ `\newcommand`) | **N/A** | **P0** (strip `\providecommand` preamble) | **P1** (map macros to LyX math macros) |
| **Symbol Normalization** | **P0** (`\textdegree` $\to$ `°`, quotes) | **P1** (Unicode pass-through) | **P0** (sanitize LyX symbol export) | **P1** (Unicode to LyX symbols) |
| **Unsupported Math** | **P0** (`\intop`, `\mathinner`, `\cancelto`) | **P1** (clean MathML conversion artifacts) | **P0** (sanitize LyX math export) | **P1** (map standard math to LyX formulas) |
| **Bibliography & Citations** | **P0** (`--citeproc`, LTR English bib) | **P1** (extract bib / `\cite` references) | **P0** (LyX bibtex export) | **P0** (map `\cite` $\to$ Citation insets) |
| **Table of Contents** | **P1** (Word dynamic TOC field) | **P1** (map Word TOC $\to$ `\tableofcontents`) | **P1** (LyX TOC layout) | **P1** (map `\tableofcontents` $\to$ TOC inset) |

---

## 3. Deep Dive: The Two Specific Word $\to$ TeX Issues

### A. Why Were Margins Huge in DOCX $\to$ TeX?
- **Root Cause**: In standard LaTeX, if the `geometry` package is not loaded, the `article` document class defaults to ancient 1980s margins of approximately **1.5 to 1.75 inches (3.8 to 4.5 cm)** on each side.
- **Word Original**: A standard Word document sets margins in `word/document.xml` under `<w:sectPr><w:pgMar>` (typically 1 inch = 1440 twips = 2.54 cm, or custom margins).
- **The Solution**: 
  1. In `docx2tex`, unpack `word/document.xml` and read `<w:pgMar w:top="..." w:right="..." w:bottom="..." w:left="..."/>`.
  2. Convert twips to centimeters (`cm = twips / 567.0`) or inches (`in = twips / 1440.0`).
  3. Emit:
     ```latex
     \usepackage[top=2.54cm, bottom=2.54cm, left=2.54cm, right=2.54cm]{geometry}
     ```
  4. If `<w:pgMar>` is missing or standard, default to `\usepackage[margin=2.5cm]{geometry}` instead of bare `\documentclass{article}`.

---

### B. Why Were Sections Numbered When the Original Had No Numbers?
- **Root Cause**: In `vodka_lab.docx`, the author manually typed headings with title strings:
  - `וודקה` (Heading 1)
  - `חלק א׳ -- מדידות בסיסיות (0.5)` (Heading 1)
  - `חלק ב׳ -- תכונות מדויקות של מים (2.5)` (Heading 1)
  These headings had **no automatic Word numbering list attached** (no `<w:numPr>` element in paragraph properties).
  When Pandoc converts Word headings to LaTeX, it blindly emits `\section{...}`.
  Because LaTeX's `\section` is numbered by default, XeLaTeX prepended automatic numbers:
  - `1 חלק א׳ -- מדידות בסיסיות (0.5)`
  - `2 חלק ב׳ -- תכונות מדויקות של מים (2.5)`
  producing confusing double numbering.
- **The Solution**:
  1. **Document-level check**: Check whether any heading in the document has `<w:numPr>`. If all headings lack numbering, set `\setcounter{secnumdepth}{0}` in the preamble.
  2. **Heading-level check**: During AST processing or postprocessing, check if a heading has list numbering. Unnumbered headings must be emitted as `\section*{...}` (with `\addcontentsline{toc}{section}{...}` if TOC inclusion is desired).
  3. In `tex2docx_native.py`, this was handled symmetrically using `UNNUMMARKERX` on `\section*` to strip Word numbering. In reverse (`docx2tex`), unnumbered Word headings must become `\section*`.
