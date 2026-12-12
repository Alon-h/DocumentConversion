# DocumentConversion — Master Project Plan (Consolidated)

> **Status:** Phases 0–5 Complete & Verified (74/74 Tier 1 unit tests, 28/28 Tier 4 corpus checks, 18/18 regenerated LyX/DOCX PDF builds after `tex2lyx` fixes, universal `docconv.bat` CLI active, legacy `tex2docx` deprecated & archived; Markdown adapter deferred per user request).
> **Core Rule:** Fix all bugs in existing components (**Phase 1**) *before* proceeding to feature parity (**Phase 2**), updated custom styles & templates (**Phase 3**), full automated verification (**Phase 4**), and final delegation / optional extensions (**Phase 5**).

---

## 1. Project Goal & Architecture

`DocumentConversion` is a modular Python package providing **three-way conversion across all 6 directions** between **LaTeX (`.tex`)**, **LyX (`.lyx`)**, and **Microsoft Word (`.docx`)**—plus standalone clean LaTeX export (`.tex → .tex`)—for **Hebrew (RTL)**, **English (LTR)**, and **bilingual** documents, with first-class support for custom physics/Olympiad LaTeX styles and LyX modules.

```mermaid
flowchart LR
    LYX["LyX (.lyx)"]
    TEX["LaTeX (.tex)\nCanonical Hub"]
    DOCX["Word (.docx)"]

    LYX -->|"lyx2tex\n(LyX CLI + cleanup)"| TEX
    TEX -->|"tex2lyx\n(tex2lyx + header/body/style fix)"| LYX
    TEX -->|"tex2docx\n(preprocess + Pandoc + OOXML patch)"| DOCX
    DOCX -->|"docx2tex\n(Pandoc + Lua filter + postprocess)"| TEX
    LYX -.->|"chained: lyx2tex -> tex2docx"| DOCX
    DOCX -.->|"chained: docx2tex -> tex2lyx"| LYX
```

> [!IMPORTANT]
> **LaTeX is always the canonical hub.** LyX $\leftrightarrow$ DOCX conversions chain through TeX (giving 4 core converters and 2 composite routes). Any future format (such as Markdown `.md`) only needs 2 hub adapters (`md2tex` / `tex2md`) to unlock conversion with every other format.

### Target Package Layout
```
scripts/DocumentConversion/
├── __init__.py / __main__.py
├── cli.py                          # Master CLI router (--lang auto, --style auto|general|ipho|review, --template auto|none|PATH)
├── config.py                       # Paths, colors, XML namespaces, constants, tool discovery
│
├── common/                         # Shared primitives (deduplicated, zero stale copies)
│   ├── lang_detect.py              # [NEW] Unified He/En/BiDi auto-detection for .tex, .lyx, .docx
│   ├── tex_utils.py                # Balanced-brace parser, math-only transformer, flatten, LyX macros/symbols, physics macro expansion
│   ├── docx_utils.py               # Safe lxml XML parsing/serialization, bookmarks, zip atomic rewrite
│   ├── bidi.py                     # Paragraph & run BiDi injection, pure-English protection, LTR stray-bidi strip
│   ├── numbering.py                # Label/ref/caption/equation/unnumbered-section markers + Smart Guesser
│   ├── images.py                   # Image path resolution (local-first + relative remapping), DOCX media extraction
│   ├── templates.py                # Margin twip conversion, geometry extraction, smart auto-template resolution
│   ├── tikz.py                     # Standalone TikZ/CircuiTikZ compilation -> PNG (300 DPI) / SVG
│   └── tools.py                    # Detection & invocation for pandoc, lyx, tex2lyx, xelatex/lualatex, poppler
│
├── tex2docx/                       # LaTeX -> Word (.docx)
│   ├── preprocessor.py             # Split into clean_standalone_tex() vs prepare_tex_for_pandoc()
│   ├── pandoc.py                   # Pandoc tex->docx (--mathml, --reference-doc, --citeproc, --toc)
│   ├── postprocessor.py            # OOXML patching: equations, SEQ/REF/PAGEREF fields, bidi, lxml colors, styles, margins
│   └── converter.py                # Pipeline orchestrator
│
├── docx2tex/                       # Word (.docx) -> LaTeX (.tex)
│   ├── docx2tex_filter.lua         # Pandoc Lua filter (strip dir=rtl/ltr, preserve run colors/metadata)
│   └── converter.py                # Pandoc docx->tex + preamble/margins/math-only/unicode/Hebrew/structure/captions/refs
│
├── lyx2tex/                        # LyX (.lyx) -> LaTeX (.tex)
│   └── converter.py                # LyX CLI export + flatten + macro/symbol cleanup + image remapping + load-order fix
│
├── tex2lyx/                        # LaTeX (.tex) -> LyX (.lyx)
│   └── converter.py                # Pre-tex2lyx sanitization + tex2lyx wrapper + header/geometry/ERT cleanup
│
├── ipho/                           # IPhO Olympiad Exam style (ipho_olympiad_style.sty v1.1 + ipho_styling.module)
│   ├── styles.py                   # Canonical definitions, balanced-brace parsers, rubric palettes, point engine
│   ├── tex2docx.py                 # Title/Part/QBox/QBlock/Solution + Marking Scheme rubric tables
│   ├── docx2tex.py                 # Reverse detection for QBox, Solution (properly closed), Marking Scheme
│   ├── lyx2tex.py                  # LyX module cleanups (\iphomarkrow <-> \iphomarkitem, arg leaks)
│   └── tex2lyx.py                  # ERT -> native IPhO_Title, IPhO_Part, Question_Box/Block, IPhO_Solution, Flex:IPhO_Marking_Scheme
│
├── review/                         # [NEW] Olympiad Review style (olympiad_review.sty v1.1, He + En)
│   ├── styles.py                   # Canonical definitions for 5 tcolorbox envs + metadata/header macros
│   ├── tex2docx.py                 # Styled shaded callout boxes (blue/green/royal/purple/red) + review title/headers
│   ├── docx2tex.py                 # Reverse detection of shaded callout boxes -> summary/example/idea/remark/warningbox
│   ├── lyx2tex.py                  # Review TeX cleanup & hebrew_settings load-order enforcement
│   └── tex2lyx.py                  # Native inset/module support (or clean non-broken ERT)
│
├── styles/                         # Local bundled copies synced from C:\Users\Alon\texmf\tex\latex\ipho\ & LyX layouts
│   ├── hebrew_settings.sty         # v1.2 (2026/11/19) — XeLaTeX/LuaLaTeX Hebrew, \en{}, \he{}, strict late load order
│   ├── physics_macros.sty          # v1.2 (2026/11/19) — ~65 physics macros, \note/\thought/\highlight, \incgr/\wincgr/\hincgr, subpart
│   ├── ipho_olympiad_style.sty     # v1.1 (2026/11/13) — QBox/QBlock, Point Engine, Solutions, Marking Scheme rubrics
│   ├── olympiad_review.sty         # v1.1 (2026/11/28) — English/Hebrew review guide + 5 colored tcolorboxes
│   ├── ipho_styling.module         # (2026/11/15) — LyX Format 66 module including Flex:IPhO_Marking_Scheme, Mark_Item, Mark_Section
│   ├── anyfontsize.sty / bbm.sty   # Minimal fallbacks
│   └── iphoTemplate.tex / .lyx     # Minimal examples
│
├── templates/                      # Word reference templates (template_hebrew2.docx removed)
│   ├── template_hebrew.docx        # Minimal Hebrew template enabling native numbered sections
│   ├── template_english.docx       # Minimal English template (cleaned of stray <w:bidi/>)
│   ├── template_ipho_hebrew.docx   # [NEW] Dedicated IPhO exam Word template (per Q2/Q5)
│   ├── template_review_hebrew.docx # [NEW] Dedicated Olympiad Review Hebrew template
│   └── template_review_english.docx# [NEW] Dedicated Olympiad Review English template
│
├── tests/                          # Multi-tier automated test suite
│   ├── fixtures/                   # [NEW] Tier A synthetic canonical "kitchen-sink" test documents (.tex, .lyx, .docx, .bib, imgs)
│   ├── test_lang_detect.py         # [NEW]
│   ├── test_common_utils.py        # Expanded
│   ├── test_tex2docx.py            # [NEW]
│   ├── test_docx2tex.py            # Expanded
│   ├── test_lyx2tex.py             # [NEW]
│   ├── test_tex2lyx.py             # Expanded
│   ├── test_ipho_styles.py         # Expanded (all 4 directions + marking schemes)
│   ├── test_review_styles.py       # [NEW]
│   ├── test_integration.py         # [NEW] Full 6-direction pipeline + XeLaTeX/LyX/OOXML invariant verification
│   └── test_roundtrip.py           # [NEW] tex<->docx, tex<->lyx, lyx<->docx round-trip fidelity
│
└── experiments/
    ├── inputs/{tex,lyx,docx}/      # Tier B real-world test corpus
    ├── outputs/                    # Generated outputs (cleared before clean runs)
    └── run_experiments.py          # Upgraded batch verifier with pass/fail report table
```

---

## 2. Resolved Design Decisions (Consolidated)

| # | Decision Topic | Resolution |
|---|---|---|
| **D1** | Physics macros in DOCX $\to$ TeX (old Q1) | **Do NOT reconstruct** physics macros — emit clean standard LaTeX (`\frac{\partial f}{\partial x}`, not `\pdv{f}{x}`). In TeX $\to$ DOCX, **DO expand** `physics_macros.sty` macros before Pandoc so MathML/OMML renders them natively. |
| **D2** | Word templates & smart auto-selection (old Q2/Q5 + user input) | `template_hebrew.docx` and `template_english.docx` enable native Word dynamic section numbering. **Auto-select** the matching language template by default when a document needs it (e.g., has numbered sections), while keeping `--template none` / `--template <path>` overrides. Delete redundant `template_hebrew2.docx`. Build dedicated templates for custom styles (`template_ipho_hebrew.docx`, `template_review_*.docx`) with Option A table/box rendering as fallback when no template is used. |
| **D3** | Point summing in Word (old Q3) | **Static text** — calculate part and exam point totals during conversion and insert exact text (option to upgrade to Word fields later). |
| **D4** | `tex2lyx` strategy for Hebrew (old Q4) | **`tex2lyx.exe` + pre-sanitization + post-processing patches**, falling back to targeted layout generation where `tex2lyx` drops structure. |
| **D5** | Default language (`--lang`) | **Default to `auto`** across all 6 directions, auto-detecting Hebrew/RTL vs English/LTR from source document metadata and body text, with `--lang hebrew` / `--lang english` as explicit overrides. |
| **D6** | Legacy scripts (`tex2docx_native.py`, `tex2docx.bat`) | **Leave untouched** during Phases 1–4. Only delegate `tex2docx.bat` / old CLI to `DocumentConversion` in **Phase 5** after the entire project is verified working. |
| **D7** | Active LaTeX/LyX styles | Synced from `C:\Users\Alon\texmf\tex\latex\ipho\` and `C:\Users\Alon\AppData\Roaming\LyX2.4\layouts\`: `hebrew_settings.sty` v1.2, `physics_macros.sty` v1.2, `ipho_olympiad_style.sty` v1.1 (+ `ipho_styling.module`), and `olympiad_review.sty` v1.1. Converters stay decoupled from `.sty` internals (reference command/environment contracts, not TeX implementation details). |
| **D8** | Priority order | **Bug fixes first (Phase 1)**, then full core feature parity (Phase 2), then updated custom styles & templates (Phase 3), then complete multi-tier verification (Phase 4), then finalization & optional Markdown (Phase 5). |

---

## 3. Honest Audit: Known Bugs in Current Codebase (To Fix First in Phase 1)

Although the previous `PLAN.md` marked Phases 1 & 2 "100% Complete & Verified", code inspection and verification of the previous experiment outputs revealed **14 real bugs** that must be fixed first:

| Bug # | Component | Severity | Root Cause & Failure Mode |
|---|---|---|---|
| **B1** | `tex2docx/converter.py` | **P0** | Language auto-detection runs *after* `preprocess_tex()`, which already injected Hebrew strings (`איור`, `טבלה`, IPhO Hebrew headings) under default `lang="hebrew"`. English files fail auto-detection and are translated with RTL. |
| **B2** | `cli.py`, `docx2tex`, `tex2lyx` | **P0** | No language auto-detection at all; all default to `lang="hebrew"`. Converting an English `.docx` or `.tex` without `--lang english` injects `\usepackage{hebrew_settings}` or `\language hebrew`. |
| **B3** | LyX language detection | **P0** | `PC2026_P3.lyx` is `\language english` but defines 4 Hebrew `LabelString` entries in its LyX local layout; naive full-file Hebrew character checks misclassify it as Hebrew. |
| **B4** | `common/bidi.py` & `template_english.docx` | **P1** | `add_bidi_to_paragraphs()` skips `<w:p>` elements without `<w:pPr>` (missing RTL on unstyled Hebrew paragraphs) AND forces `<w:bidi/>` onto purely English paragraphs inside Hebrew docs. `template_english.docx` also contains a stray `<w:bidi/>` tag. |
| **B5** | `docx2tex/converter.py` (`_fix_math`) | **P0** | Replaces `cos(` $\to$ `\cos(` globally across **plain text**, outside math mode. Caused 4 fatal `! Missing $ inserted.` XeLaTeX errors on `Keplers_unicode`. |
| **B6** | `docx2tex/converter.py` (Unicode math) | **P1** | DOCX files using Unicode math symbols (`𝑢`, `𝐶`, `𝜃`, `ℎ²`, `″`, `−`, `₀`) instead of OMML equations break or drop glyphs in XeLaTeX. |
| **B7** | `lyx2tex/converter.py` | **P0** | Never calls `common/images.py` to remap stale external paths (e.g., hardcoded OneDrive paths in `PaulTrapReport.lyx`) to local `media/` copies, causing 6 XeLaTeX image errors. |
| **B8** | `tex2docx/preprocessor.py` (`export_standalone_tex`) | **P0** | `--to tex` calls `preprocess_tex()`, which injects Pandoc-only marker tokens (`EQMARKER`, `CAPMARKER`, `REFMARKER`, `UNNUMMARKERX`, `IPHO*`) and rasterizes TikZ into what should be clean compilable LaTeX. |
| **B9** | `tex2lyx/converter.py` | **P0** | Pandoc-generated `.tex` produces 59–341 ERTs in `.lyx` (`\ul`, `\textenglish`, `\texorpdfstring`, `\protect`, `longtable` `\noalign`/`\raggedright`) and caused `Keplers_equations.lyx` to lose **all 19 section headings** (`sections=0`). |
| **B10** | `docx2tex/converter.py` (`hebrew_settings` load order) | **P0** | Loads `hebrew_settings` *before* `ipho_olympiad_style` / `olympiad_review`, violating `hebrew_settings.sty` v1.2's requirement that `bidi`/`polyglossia` load *after* `geometry`, `xcolor`, `fancyhdr`, `titlesec`, `array`, `colortbl`. |
| **B11** | `tex2docx/postprocessor.py` (`colorize_within_runs`) | **P1** | Uses raw regex on XML strings; fails if Pandoc splits colored text across multiple `<w:r>` runs or XML-escapes characters. |
| **B12** | `common/` duplication | **P2** | `get_twips`, `extract_margins`, and `resolve_image_paths` are duplicated in `common/tex_utils.py` vs `common/templates.py` & `common/images.py` with diverging logic. |
| **B13** | `ipho/*` bugs | **P1** | (a) `ipho/docx2tex.py` emits `\begin{iphoSolution}` with **no closing `\end{iphoSolution}`** and ignores `lang`; (b) `ipho/tex2docx.py` lacks cell margins (`tcMar`), omits `<w:bidi/>` on Hebrew body paras inside QBox, and uses shallow regexes that fail on nested braces (`\frac{}{}`); (c) `ipho/` has no support yet for v1.1 marking schemes (`iphomarkingscheme`). |
| **B14** | `experiments/run_experiments.py` | **P1** | Hardcodes `if "PC2026" in name: style="ipho"` (even though `PC2026_P3.lyx` is not IPhO) and has no `inputs/tex/` support or automated pass/fail verification. |

---

## 4. Complete Feature Conservation Matrix (All 6 Directions)

| # | Feature Domain | `tex2docx` | `docx2tex` | `lyx2tex` | `tex2lyx` |
|---|---|---|---|---|---|
| **1** | **Language Auto-Detection** | Detect *before* preprocessing (preamble + body RTL ratio) | Detect from XML RTL text ratio + `<w:bidi/>` | Read `\language` from LyX header | Detect from `.tex` preamble + body |
| **2** | **RTL / BiDi Paragraphs & Runs** | `<w:bidi/>` on RTL paras (incl. unstyled); LTR on pure-English & Bib; run-level `<w:rtl/>` fix; strip stray `<w:bidi/>` in LTR mode | Lua filter strips `dir=rtl/ltr`; unwrap `\RL`/`\LR`; wrap inline English in `\en{}`/`\textenglish{}`; fix punctuation flips | Clean `\L{}`/`\R{}` leaks; strip `[variant=...]` | Convert `\textenglish{}` / `\en{}` $\to$ native LyX `\lang english` |
| **3** | **Complex Script Fonts** | Sync `cs`/`szCs`/`bCs`/`iCs`, delete `cstheme`; strip Pandoc direct formatting with template | Load `hebrew_settings` (last!) for RTL; clean `fontspec` for English | XeLaTeX/LuaLaTeX compatible fonts | David CLM / Simple CLM / Miriam Mono CLM + `\use_non_tex_fonts true` for Hebrew |
| **4** | **Page Margins & Geometry** | Parse `geometry` $\to$ `<w:pgMar>` | Extract `<w:pgMar>` $\to$ `\usepackage[...]{geometry}` | Preserve LyX margins | Parse `geometry` $\to$ LyX `\use_geometry true` header margins |
| **5** | **Headings & Section Numbering** | `UNNUMMARKERX` strips `<w:numPr>` on `\section*`; smart auto-template for numbered sections | Per-heading `<w:numPr>` check (`\section` vs `\section*`); strip heading wrappers | Preserve `Section` vs `Section*` | Pre-strip `\texorpdfstring`; map all headings to native LyX `Section`/`Section*` |
| **6** | **Equations (Inline, Display, Multi-line, Numbered)** | OMML; center+right `ptab` + `SEQ Equation` + bookmark; sanitize `\intop`/`\mathinner`/`\nicefrac`/`\cancelto`/`\oiint`; expand `physics_macros` | Math-only cleanup (`transform_math_only`); handle Unicode math; detect `ptab`+`SEQ` & 2/3-col equation tables $\to$ `equation` + `\label` | Disable `esint`, provide `\oiint` | Native LyX `Formula` insets |
| **7** | **Cross-References & Bookmarks** | `\label` $\to$ `BKMK_*`; all `\ref` variants $\to$ Word `REF`/`PAGEREF` + localized prefixes; Smart Guesser | `\hypertarget` $\to$ `\label`; Word `REF`/`PAGEREF` fields $\to$ `\ref`/`\eqref`/`\pageref` | Preserve LyX labels/refs | Native LyX `CommandInset label` / `CommandInset ref` |
| **8** | **Figures, Subfloats & Captions** | Unpack `\subfloat`/`subfigure`/`minipage`; resolve `\textwidth` $\to$ pt; `SEQ Figure`; center standalone images; expand `\incgr`/`\wincgr`/`\hincgr` | Extract `word/media/*` $\to$ relative `media/`; strip noisy `alt={...}`; reconstruct `figure` + `\caption` + `\label` | Remap external paths to local `media/`; clean `\string"` quotes | Native `Float figure` + `Graphics` inset with clean relative paths |
| **9** | **Tables & Table BiDi** | Center tables (`jc=center`); `bidiVisual` only for RTL; `SEQ Table` | Clean Pandoc `longtable`/`booktabs`; handle RTL tables & captions | Preserve LyX `Tabular` | Clean Pandoc `longtable` ERT noise (`\noalign`, `\raggedright`) |
| **10** | **TikZ / CircuiTikZ Diagrams** | Standalone compile (`TEXINPUTS` + preamble pkgs + `pgfplots`) $\to$ 300 DPI PNG or SVG | N/A (embedded images extracted) | Preserve raw `tikzpicture` | Preserve `tikzpicture` in clean ERT inset |
| **11** | **Formatting & Text Colors** | Balanced-brace `\textcolor` + `\note`/`\thought`/`\highlight` $\to$ lxml `<w:color>` | Word run colors $\to$ `\textcolor` + `xcolor`; `\ul` $\to$ `\uline` | Preserve `\textcolor` | `\ul`/`\uline` $\to$ native LyX underline; preserve colors |
| **12** | **Lists (Itemize, Enumerate, Nested, `subpart`)** | Native Word lists (RTL in Hebrew); expand `subpart` | Preserve nested lists & custom start counters cleanly | Preserve LyX lists | Native LyX `Itemize`/`Enumerate` |
| **13** | **Footnotes, Abstract, TOC, Hyperlinks** | BiDi in `footnotes.xml`; `AbstractTitle` $\to$ "תקציר" (RTL only); `--toc` + `updateFields`; LTR hyperlinks | `\footnote{}`, `abstract`, `\tableofcontents`, `\href`/`\url` | Preserve all | Native LyX `Foot`, `Abstract`, `CommandInset toc`, `CommandInset href` |
| **14** | **Bibliography & Citations** | `--citeproc --csl=ieee`; keep English bib LTR in RTL docs | Preserve citations/bibliography | Clean `.bib` path quotes | Native LyX `CommandInset citation` / `bibtex` |
| **15** | **Multi-File Projects & LyX Macros/Symbols** | Recursive `\input`/`\include`; `\global\long\def` $\to$ `\newcommand`; `\textdegree` etc. $\to$ Unicode | N/A | Flatten when requested; strip preamble `\providecommand`; clean symbols | Clean macros & Unicode symbols |
| **16** | **IPhO Style (`ipho_olympiad_style` v1.1)** | Title/Part/QBox/QBlock/Solution + **Marking Scheme rubric tables** (red/blue/gray), header metadata, `template_ipho_hebrew.docx` | Reconstruct `\iphoTitle`, `\iphoPart`, `\iphoqbox`/`iphoqblock`, properly closed `iphoSolution`, & **`iphomarkingscheme`** | Clean `\L`/`\R` arg leaks; normalize `\iphomarkrow` $\leftrightarrow$ `\iphomarkitem`; proper load order | Convert ERTs $\to$ native `IPhO_Title`, `IPhO_Part`, `Question_Box/Block`, `IPhO_Solution`, **`Flex:IPhO_Marking_Scheme`**, `Mark_Item`, `Mark_Section` |
| **17** | **Olympiad Review Style (`olympiad_review` v1.1)** | `\makereviewtitle` + headers/footers + **5 colored breakable callout boxes** (`summarybox`, `examplebox`, `ideabox`, `remarkbox`, `warningbox`) with auto-counters & `\label`/`\ref` in both He & En; `template_review_*.docx` | Detect shaded 1-cell callout tables by palette/prefix $\to$ exact `\begin{...box}` env + `\reviewtitle`/`\makereviewtitle` | Preserve `olympiad_review` loaded *before* `hebrew_settings` | Clean native insets (optional `olympiad_review.module`) or clean non-corrupting ERT |

---

## 5. Phased Execution Plan

### Phase 0 — Workspace Cleanup & Test Corpus Assembly
1. *(Done)* Synced `hebrew_settings.sty`, `physics_macros.sty`, `ipho_olympiad_style.sty`, `olympiad_review.sty`, and `ipho_styling.module` into `DocumentConversion/styles/`.
2. *(Done)* Deleted old outputs in `DocumentConversion/experiments/outputs/`.
3. Remove redundant `DocumentConversion/templates/template_hebrew2.docx`, stale `experiments/inputs/lyx/PaulTrapReport.lyx~` and `_tikz_generated_*.png`, and clean `DocumentConversion/scratch/`.
4. Clean stray `<w:bidi/>` from `DocumentConversion/templates/template_english.docx`.
5. Populate `experiments/inputs/tex/` and expand `experiments/inputs/lyx/` with curated real-world files from OneDrive (see Section 6).

### Phase 1 — Critical Bug Fixes & Foundation Stabilization (Bugs B1–B14 First!)
1. **Create `common/lang_detect.py`** implementing `detect_tex_language`, `detect_lyx_language`, `detect_docx_language`, and `detect_language(path)`. Wire `--lang auto` as default in `cli.py` and every converter.
2. **Fix `tex2docx` RTL & standalone export bugs (B1, B4, B8, B11)**:
   - Detect language *before* preprocessing.
   - Split `preprocessor.py` into `clean_standalone_tex()` (clean compilable `.tex`) and `prepare_tex_for_pandoc()` (adds Pandoc markers).
   - Fix `common/bidi.py` (create missing `<w:pPr>`, skip pure-English paragraphs inside Hebrew docs, add `strip_stray_bidi_for_ltr()`).
   - Replace regex `colorize_within_runs` with lxml multi-run colorizer.
3. **Fix `common/` duplication & add parsing primitives (B12)**:
   - Deduplicate `get_twips`, `extract_margins`, `resolve_image_paths`.
   - Add `parse_latex_command_args()` (balanced braces) and `transform_math_only()` (math-mode tokenizer).
4. **Fix `docx2tex` critical bugs (B5, B6, B10)**:
   - Restrict `_fix_math` strictly to math spans via `transform_math_only()` (fixes `Keplers_unicode`).
   - Add Unicode math normalization / font fallback for `Keplers_unicode`.
   - Fix preamble package load order so `hebrew_settings` is always loaded *after* `geometry`, `xcolor`, `array`, `colortbl`, `ipho_olympiad_style`, `olympiad_review`.
5. **Fix `lyx2tex` stale image paths (B7)**:
   - Run local-first image path resolution in `lyx2tex/converter.py` (fixes `PaulTrapReport`).
6. **Fix `tex2lyx` dropped headings & ERT explosion (B9)**:
   - Add pre-`tex2lyx` sanitizer: unwrap `\texorpdfstring{A}{B}` $\to$ `A` (fixes `Keplers_equations` 0-sections bug), `\ul` $\to$ `\uline`, clean Pandoc `longtable` boilerplate, convert `\textenglish`/`\en` $\to$ native LyX `\lang english`.
7. **Fix existing `ipho/` & `run_experiments.py` bugs (B13, B14)**:
   - Close `\end{iphoSolution}` in `ipho/docx2tex.py`, respect `lang`, add `tcMar` padding & `<w:bidi/>` on QBox body in `ipho/tex2docx.py`, use balanced-brace parser.
   - Remove hardcoded `PC2026` style override in `run_experiments.py`.
8. **Gate 1 Verification**: All existing + new Phase 1 unit tests pass, AND all 7 current experiment inputs convert cleanly with **0 XeLaTeX errors** and **0 English RTL leaks**.

### Phase 2 — Core 6-Direction Feature Parity & Smart Templates
1. **Smart Auto-Template Selection (`common/templates.py` & `tex2docx`)**:
   - Auto-select `template_hebrew.docx` or `template_english.docx` when `--template auto` (default) and the document contains numbered sections (or custom style templates when `style != "general"`), while keeping `--template none` for bare simple docs.
2. **`tex2docx` Macro Expansion**:
   - Expand `physics_macros.sty` commands (`\v`, `\unitv`, `\vvec`, `\pdv`, `\dv`, `\dd`, `\ket`, `\bra`, `\braket`, `\twovec`, `\eV`–`\peV`, `\grad`, `\curl`, `\div`, `\reals`, `\zee`, `\rth`, etc.), editorial macros (`\note`, `\thought`, `\highlight`), image shortcuts (`\incgr`, `\wincgr`, `\hincgr`), `subpart` list, and `\en{}`/`\he{}` before Pandoc.
3. **`docx2tex` Parity Upgrades**:
   - Per-heading `<w:numPr>` check (`\section` vs `\section*` in mixed documents).
   - Detect `ptab`+`SEQ Equation` AND 2/3-column equation tables $\to$ `\begin{equation}\label{...}`.
   - Detect Word `REF`/`PAGEREF` fields + bookmarks $\to$ `\ref`/`\eqref`/`\pageref`.
   - Reconstruct `figure`/`table` environments + `\caption` + `\label`, strip noisy `alt={...}`, map Word TOC $\to$ `\tableofcontents`, map Word run colors $\to$ `\textcolor`.
   - Simplify Pandoc `longtable` wrappers for cleaner XeLaTeX and `tex2lyx` output.
4. **`tex2lyx` Parity Upgrades**:
   - Parse `geometry` margins into LyX header; cleanly configure English vs Hebrew headers; map `\maketitle`, `abstract`, `\tableofcontents`, footnotes, hyperlinks, citations, and colors to native LyX layouts/insets with minimal ERT.

### Phase 3 — Updated Custom Styles (`ipho` v1.1 + `olympiad_review` v1.1) & Style Templates
1. **IPhO v1.1 Complete Support (`DocumentConversion/ipho/`)**:
   - Add full 4-direction support for **Marking Schemes / Rubrics** (`iphomarkingscheme`, `\iphomarkitem`, `\iphomarkrow`, `\iphomarksection`, `\setrubriccolor{red|blue|gray}`, LyX `Flex:IPhO_Marking_Scheme` / `Mark_Item` / `Mark_Section`).
   - Support exam metadata headers (`\qprefix`, `\qnumber`, `\examtype`, `\olympiadname`, `\languagever`) in Word headers.
   - Create `templates/template_ipho_hebrew.docx` (and ensure clean fallback when no template is used).
2. **Olympiad Review v1.1 Support (`DocumentConversion/review/`)**:
   - Auto-detect `olympiad_review` (English and `[hebrew]`/`[rtl]` modes).
   - Implement `tex2docx`, `docx2tex`, `lyx2tex`, and `tex2lyx` handlers for `\reviewtitle`, `\reviewsubtitle`, `\revieworg`, `\makereviewtitle`, and all 5 numbered/referenceable callout boxes (`summarybox`, `examplebox`, `ideabox`, `remarkbox`, `warningbox`).
   - Create `templates/template_review_hebrew.docx` and `templates/template_review_english.docx` (plus optional `styles/olympiad_review.module` for native LyX insets).

### Phase 4 — Comprehensive Multi-Tier Testing & Verification Suite
- Build all Tier A synthetic canonical fixtures (`tests/fixtures/`), unit test modules, full 6-direction integration tests (`test_integration.py`), round-trip fidelity tests (`test_roundtrip.py`), and `run_experiments.py --verify` audit reporting.

### Phase 5 — Finalization & Optional Extensions (After 100% Pass on Phases 1–4)
1. **Legacy Delegation**: Point `tex2docx.bat` (and optionally a thin compatibility wrapper for `tex2docx_native.py`) to `DocumentConversion` after final user sign-off.
2. **Optional Markdown (`.md`) Extension** *(if desired)*: Add lightweight `md2tex/` + `tex2md/` hub adapters (~200–400 lines) with Pandoc fenced-div/callout mapping for custom styles and clean Unicode Hebrew handling.

---

## 6. Complete Test Document Blueprint (Sufficient Coverage Guarantee)

Running the converter + automated verifier on **Tier A (Synthetic Canonical Fixtures) + Tier B (Curated Real-World Corpus)** exercises **100% of the 17-row feature matrix in all 6 directions**:

### Tier A — Synthetic Canonical "Kitchen-Sink" Fixtures (`DocumentConversion/tests/fixtures/`)
Small, fast, deterministic, self-contained fixtures we create & version-control:
1. **`canonical_hebrew.tex`** (+ `refs.bib` + sample image): Custom margins, TOC, Abstract, numbered & starred sections, Hebrew + inline `\en{}`/`\textenglish{}` + numbers/punctuation/parentheses + pure-English paragraph + URL/code, all math envs (`$`, `\[`, `equation`, `align`, `gather`, `multline`, `equation*`) + unsupported math (`\nicefrac`, `\cancelto`, `\intop`, `\mathinner`, `\oiint`) + `physics_macros`, all `\ref` variants, figures + `\subfloat` + TikZ + `\wincgr`, RTL table, colors (`\textcolor`, `\note`, `\thought`, `\highlight`), footnotes, nested lists + `subpart`, English `.bib` bibliography.
2. **`canonical_english.tex`**: Full English mirror of `canonical_hebrew.tex` (proves 0 RTL leakage, English captions/Abstract, LTR tables).
3. **`canonical_multifile_main.tex` + `sub_chapter.tex`**: Tests `\input`, `\include`, and circular include guard.
4. **`canonical_ipho_he.tex` & `canonical_ipho_he.lyx`**: Full `ipho_olympiad_style` v1.1 exercise — metadata header, `\iphoTitle`, 2 `\iphoPart`s, `\iphoqbox` (decimal + 0/unassigned red points + custom label + nested `\frac` math), multi-paragraph `iphoqblock` (with equation + image), `iphoSolution`, and `iphomarkingscheme` (with `\iphomarksection`, `\iphomarkitem`/`\iphomarkrow`, and red/blue/gray palettes).
5. **`canonical_review_en.tex` & `canonical_review_he.tex`**: Full `olympiad_review` v1.1 exercise — `\reviewtitle`/`\reviewsubtitle`/`\revieworg`/`\makereviewtitle`, TOC, footnotes, TikZ, tables, and all 5 boxes (`summarybox`, `examplebox`, `ideabox`, `remarkbox`, `warningbox`) with `\label`/`\ref`.
6. **`canonical_hebrew.lyx` & `canonical_english.lyx`**: LyX `FormulaMacro`, LyX text symbols (`\textdegree`, `\textcelsius`, `\textmu`, `\textpm`, `\texttimes`, `\textOmega`, quotes), LyX `Tabular`, `Foot`, `CommandInset toc`, prefix-less refs, and English-doc-with-Hebrew-local-layout edge case.
7. **`canonical_hebrew.docx` & `canonical_english.docx`**: Custom margins, mixed numbered (`<w:numPr>`) & unnumbered headings, Word TOC, `ptab`+`SEQ` numbered equations + table-numbered equations, `REF`/`PAGEREF` fields + bookmarks, images + captions, RTL/LTR tables, colored runs, footnotes, hyperlinks, nested lists, plus IPhO QBox/rubric & Review callout boxes.

### Tier B — Curated Real-World Corpus (`DocumentConversion/experiments/inputs/`)
Combines the 7 existing inputs with selected real-world files from your OneDrive folders (covering every gap we identified):

| Subfolder | File | Lang | Style | Why Included (Real-World Stress Test) |
|---|---|---|---|---|
| `inputs/tex/` *(new)* | `continuum_elasticity_review.tex` *(from ContinuumElasticity)* | English | `olympiad_review` | 106 KB, TOC, 11 footnotes, 22 colored boxes, 8 TikZ diagrams, 3 tables |
| `inputs/tex/` *(new)* | `continuum_elasticity_review_hebrew.tex` *(from ContinuumElasticity)* | Hebrew | `olympiad_review` | Parallel 71 KB Hebrew mirror — all 5 box types, TOC, 11 footnotes, 6 TikZ, 3 tables |
| `inputs/tex/` *(new)* | `Q4_patch_clamp_solution.tex` *(+ images, from Russian_Problems)* | Hebrew | `ipho` | Real translated Olympiad problem with `ipho_olympiad_style` v1.1, 14 `iphomarkingscheme` rubrics, 14 `iphoSolution`s, 5 tables, 3 figures |
| `inputs/tex/` *(new)* | *(1 standard Hebrew `.tex` & 1 standard English `.tex` exported from LyX & verified with user, e.g., `PaulTrapReport` / `PC2026_P3`)* | He + En | `general` | Pure standard LaTeX inputs without custom styles |
| `inputs/lyx/` *(existing)* | `PC2026_P3.lyx` | English (w/ He local labels) | `general` | TikZ/CircuiTikZ, subfloat, 113 formulas, `theorems-ams`, English-with-Hebrew-header trap |
| `inputs/lyx/` *(existing)* | `PaulTrapReport.lyx` (+ `.bib` + `media/`) | Hebrew | `general` | 180 formulas, 29 labels, 14 refs, bib, abstract, stale external image path remapping |
| `inputs/lyx/` *(existing)* | `SpinningConductingBall.lyx` | Hebrew | `general` | 124 formulas, lists, `Section*`, ERT |
| `inputs/lyx/` *(new)* | `Spheroids.lyx` & `SpheroidsSolution.lyx` *(from Olympiad/Questions)* | Hebrew | `ipho` | Real LyX document using `ipho_styling.module`, `FormulaMacro`, TikZ |
| `inputs/lyx/` *(new)* | `Ex2_nonlinear.lyx` *(from IntroToNonlinearPhysics)* | English | `general` | Pure English LyX with table + 6 images |
| `inputs/lyx/` *(new)* | `MidReport.lyx` or `ChladniReport.lyx` *(from Lab2)* | Hebrew | `general` | Real Hebrew LyX with 4 tables / footnotes |
| `inputs/lyx/` *(new)* | `FluidsDerivations.lyx` *(from Olympiad/Derivations)* | Hebrew | `general` | Real Hebrew LyX with TOC + `FormulaMacro` |
| `inputs/docx/` *(existing)* | `Keplers_Laws_Derivation_equations.docx` | English | `general` | 261 OMML equations, 55 tables, 19 headings, footnotes |
| `inputs/docx/` *(existing)* | `Keplers_Laws_Derivation_unicode.docx` | English | `general` | Unicode math characters (0 OMML), 19 headings, footnotes |
| `inputs/docx/` *(existing)* | `מעבדת וודקה מעודכן.docx` | Hebrew (`has_bidi=False`) | `general` | 64 OMML, unnumbered headings, 65 list items |
| `inputs/docx/` *(existing)* | `ניסוי 2 דוח סופי.docx` | Hebrew (`has_bidi=True`) | `general` | 174 OMML, 4 tables, 27 images, bookmarks, 20 fields, footnotes, 468 colors, custom margins |

---

## 7. Multi-Tier Automated Verification Strategy

1. **Tier 1 — Fast Unit Tests (`unittest`, < 2s, no external tools)**
   - Covers `lang_detect`, `common/*`, `tex2docx` preprocessor/OOXML postprocessor, `docx2tex` math-only/Hebrew/structure/numbering/captions, `lyx2tex`, `tex2lyx`, `ipho/*`, and `review/*`.
2. **Tier 2 — Full 6-Direction Integration & External Compiler Verification (`test_integration.py`)**
   - **LaTeX Compilation Gate**: Every generated `.tex` compiles via `xelatex -interaction=nonstopmode` with **exit code 0 and 0 `! ` errors** (and non-empty PDF).
   - **LyX Parse & Export Gate**: Every generated `.lyx` re-exports cleanly via `lyx --export xetex` and compiles with `xelatex`, AND passes an **ERT budget check** (zero broken `\section`/`\label`/`\ref`/`\textenglish`/`\ul`/custom-style ERTs).
   - **DOCX Structural & Invariant Gate**: Valid OOXML zip + well-formed XML; **0 leftover marker tokens** (`EQMARKER`, `CAPMARKER`, `LBLMARKER`, `REFMARKER`, `PAGEREFMARKER`, `UNNUMMARKERX`, `IPHO*`, `REVIEW*`); **0 `<w:bidi/>`/`<w:rtl/>` on English docs**; proper `<w:bidi/>` + `cs` fonts on Hebrew docs; expected counts of `m:oMath`, `SEQ`, `REF`/`PAGEREF`, bookmarks, tables, `word/media/*`, `<w:pgMar>`, and `updateFields="true"`.
3. **Tier 3 — Round-Trip Fidelity Suite (`test_roundtrip.py`)**
   - `tex → docx → tex`, `tex → lyx → tex`, `lyx → docx → lyx`, and `docx → lyx → docx` asserting preservation of headings, math count, labels/refs, images, margins, language, and custom style elements (QBox, rubrics, review callout boxes).
4. **Tier 4 — Real-World Regression Audit (`experiments/run_experiments.py --verify`)**
   - Runs all Tier B real-world files across their applicable directions with automatic language/style detection, prints a unified pass/fail matrix (XeLaTeX error count, LyX export status, ERT count, DOCX XML invariant audit), and optionally renders PDF pages via `pdftoppm` for visual spot-checks.

### Verification Commands
```powershell
$env:PYTHONPATH = "C:\Users\Alon\scripts"

# Tier 1: Fast unit tests
& "C:\Users\Alon\ven\Scripts\python.exe" -m unittest discover -s C:\Users\Alon\scripts\DocumentConversion\tests -p "test_*.py" -v

# Tier 2 & 3: Integration + Round-trip tests
& "C:\Users\Alon\ven\Scripts\python.exe" -m unittest C:\Users\Alon\scripts\DocumentConversion\tests\test_integration.py C:\Users\Alon\scripts\DocumentConversion\tests\test_roundtrip.py -v

# Tier 4: Full real-world corpus verification
& "C:\Users\Alon\ven\Scripts\python.exe" C:\Users\Alon\scripts\DocumentConversion\experiments\run_experiments.py --verify
```

### Manual Visual Verification (Final Sign-Off)
1. Open generated Hebrew, English, IPhO (with marking scheme), and Olympiad Review `.docx` files in Microsoft Word (`Ctrl+A` $\to$ `F9` / auto-update prompt) to visually inspect equation numbering, RTL punctuation/parentheses, David font rendering, image sizing, QBox & rubric tables, and colored review callout boxes.
2. Open generated `.lyx` files in LyX 2.4 to confirm native layouts (`IPhO_Title`, `Question_Box`, `Flex:IPhO_Marking_Scheme`, native sections/refs/tables/formulas) and `Ctrl+R` PDF output.
