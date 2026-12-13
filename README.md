# DocumentConversion (`docconv` / `DocumentTranslator` v0.6.0)

Four-way document conversion between **LaTeX (`.tex`)**, **LyX (`.lyx`)**, **Microsoft Word (`.docx`)**, and **Markdown (`.md`)** — plus **PDF export (`.pdf`)** and standalone clean LaTeX export (`.tex` → `.tex`) — with native support for **English (LTR)**, **Hebrew (RTL)**, bilingual inline spans, and customizable templates.

LaTeX serves as the canonical hub: composite routes (such as `.lyx` ↔ `.docx`, `.md` ↔ `.docx`, and `.docx` ↔ `.md`) chain through clean intermediate `.tex`.

---

## Project Structure

```text
DocumentConversion/
├── pyproject.toml                   # Package metadata & `docconv` console entry point
├── src/DocumentConversion/
│   ├── core/                        # Shared primitives: BiDi, numbering, images, TikZ, templates,
│   │                                # OOXML builder, PDF export, Word COM, verifier, round-trip metadata
│   ├── converters/                  # Format-to-format hub converters:
│   │   ├── tex2docx/                #   LaTeX -> Word (.docx) (+ fancyhdr header mirroring)
│   │   ├── docx2tex/                #   Word  -> LaTeX (.tex)
│   │   ├── tex2lyx/                 #   LaTeX -> LyX (.lyx)
│   │   ├── lyx2tex/                 #   LyX   -> LaTeX (.tex)
│   │   ├── tex2md/                  #   LaTeX -> Markdown (.md)
│   │   └── md2tex/                  #   Markdown -> LaTeX (.tex)
│   └── custom_styles/               # Separated custom template & style adapters:
│       ├── ipho/                    #   IPhO exam style (ipho_olympiad_style.sty + ipho_styling.module)
│       ├── review/                  #   Olympiad Review style (olympiad_review.sty)
│       └── yaml_loader.py           #   Declarative YAML custom style loader
├── styles/                          # LaTeX .sty packages, LyX .module, custom_style.yaml.example
├── templates/                       # Bundled Word .docx templates & DocumentConversion_BuildingBlocks.dotx
└── tests/                           # Unit, integration, round-trip, Word template & QoL tests
```

---

## Installation & Quick Start

Install in editable mode (`pip install -e .` from the repo root) or use `docconv` (`C:\Users\Alon\scripts\docconv.bat`):

```powershell
# Editable install (registers `docconv` command in your Python environment)
pip install -e .

# Or run directly with PYTHONPATH=src
$env:PYTHONPATH = "C:\Users\Alon\scripts\DocumentConversion\src"
python -m DocumentConversion --help
```

```powershell
# Convert between LaTeX, LyX, Word, Markdown, and PDF (single or comma-separated targets)
docconv document.tex  --to docx
docconv document.tex  --to docx,pdf --verify
docconv document.tex  --to docx,md,lyx -o build/
docconv document.tex  --to tex        # Clean standalone flattened LaTeX

docconv document.docx --to tex
docconv document.docx --to pdf        # Word COM export with live field refresh
docconv document.docx --to lyx
docconv document.docx --to md

docconv document.lyx  --to docx
docconv document.lyx  --to pdf
docconv document.md   --to docx
```

### Conversion Options

| Flag | Default | Description |
|---|---|---|
| `-o`, `--output PATH` | Same stem, new ext | Output file path (or output directory when multiple `--to` targets are given). |
| `--lang` | `auto` | `auto`, `hebrew`, or `english` (controls RTL/LTR & localized labels). |
| `--style` | `auto` | `auto`, `general`, `ipho`, `review`, or any custom YAML style name. |
| `--template` | `auto` | Word template: `auto`, `none`, or path/name of a `.docx` template. |
| `--preamble PATH` | `None` | Custom `.tex` preamble file when generating `.tex` (used by `docx`/`md`). |
| `--prefer-template-margins` | `False` | Keep the template's page margins instead of overriding from LaTeX `\geometry`. |
| `--header-source` | `auto` | Word header/footer source: `auto`, `tex`, or `template`. |
| `--update-fields` | `False` | Refresh Word fields (`SEQ`, `REF`, `TOC`, IPhO formulas) via Word COM after conversion. |
| `--save-roundtrip-meta` | `False` | Opt-in: embed LaTeX round-trip metadata (original `\label` keys, extra packages, custom macros, Olympiad metadata) in DOCX `docProps/custom.xml` so `docx` → `tex` restores them faithfully. Off by default so outputs remain minimal. |
| `--verify` | `False` | Run post-conversion integrity checks (`PASS`/`WARN`/`FAIL`) on every output. |
| `--no-tikz` | `False` | Skip compiling `tikzpicture` diagrams to images. |
| `--tikz-format` | `png` | `png` or `svg` for compiled TikZ diagrams. |
| `--tikz-dpi` | `300` | Resolution (DPI) for PNG TikZ rendering. |

### Utility Subcommands

```powershell
docconv install-word-blocks                   # Install BuildingBlocks.dotx into Word's STARTUP folder
docconv uninstall-word-blocks                 # Remove BuildingBlocks.dotx from Word's STARTUP folder
docconv sync-word-blocks [--install]          # Harvest template edits + YAML boxes into .dotx without overwriting templates
docconv refresh-docx file.docx [--pdf]        # Refresh all Word fields/TOC/formulas via Word COM (and optionally export PDF)
docconv check file.docx [--compile]           # Audit .docx/.tex/.lyx/.md/.pdf for markers, tokens, BiDi leaks, or XeLaTeX errors
docconv list-styles                           # List built-in and custom YAML styles
docconv rebuild-templates                     # Re-apply stock styles & headers onto templates and rebuild BuildingBlocks.dotx
```

---

## Word Templates & Document-vs-Template Precedence

### Automatic `--template auto` Selection

| Detected `--style` | Template Selected Automatically (`--template auto`) |
|---|---|
| `ipho` | `templates/template_ipho_hebrew.docx` (or `template_ipho_english.docx` if present) |
| `review` | `templates/template_review_hebrew.docx` or `templates/template_review_english.docx` |
| `general` | `templates/template_hebrew.docx` or `templates/template_english.docx` |
| Custom YAML style | `template` path/pattern declared in `styles/<name>.yaml` |
| `--template none` | None (Pandoc's bare default styling with inline OOXML fallback for boxes) |

You only need `--template <path>` when overriding the default with a custom `.docx` template, or `--template none` to disable templates.

### What Comes from the Document vs. What Comes from the Template

| Aspect | Source of Truth | Notes & Precedence |
|---|---|---|
| **Document prose, equations, figures, tables, TOC position** | **Source document** | `\tableofcontents` renders inline via `TOCMARKERX`; figures center cleanly; equations emit native OMML + `SEQ Equation` numbering. |
| **Section numbering (`\section` vs. `\section*`)** | **Source document + Template** | Template defines numbering hierarchy (`Heading 1`–`Heading 3`); `UNNUMMARKERX` suppresses numbering per starred `\section*` or `secnumdepth`. |
| **Page margins** | **Document overrides Template** | Explicit `\usepackage[...]{geometry}` / `\geometry{...}` overwrites `<w:pgMar>` (unless `--prefer-template-margins` is passed); otherwise template margins are kept. |
| **Fonts, base text sizes, heading colors/spacing** | **Template** | Pandoc's direct run fonts/sizes are stripped when a template is active so template styles (`Normal`, `Heading 1–3`, etc.) win; inline `\textcolor` overrides on spans are preserved. |
| **Boxes, rubrics & styled headings (`Review_*`, `IPhO_*`, custom YAML)** | **Template** (variant chosen by document) | Document selects *which* box/rubric (`examplebox`, `\setrubriccolor{blue}`, etc.); the template's named Word Table/Paragraph/Character styles (`Review_ExampleBox`, `IPhO_QuestionBoxTable`, `IPhO_RubricBlue`, `Review_Title`, etc.) control all borders, fills, padding, and fonts with no inline overrides. |
| **Page headers & footers** | **Template layout + Document metadata (`fancyhdr` supported)** | In `general` documents with explicit `fancyhdr`/`titleps`/`\pagestyle{empty}` (`--header-source auto` or `tex`), Word headers/footers mirror LaTeX directly (`\thepage`→`PAGE`, `\pageref{LastPage}`→`NUMPAGES`, `\leftmark`/`\rightmark`→`STYLEREF`). In Olympiad templates (or `--header-source template`), the template's header/footer design is kept and `{{TOKEN}}` placeholders are filled dynamically. |

---

## Customizing Templates & Continuing Editing in Word

### Visually Editing a Template (Zero Code Edits)

Every visual component in the Olympiad templates uses named styles visible in Microsoft Word's galleries:
- **Table Styles** (**Table Design → Table Styles → right-click → Modify Table Style**):
  - Review boxes: `Review_SummaryBox`, `Review_ExampleBox`, `Review_IdeaBox`, `Review_RemarkBox`, `Review_WarningBox`
  - IPhO boxes & rubrics: `IPhO_QuestionBoxTable`, `IPhO_RubricRed`, `IPhO_RubricBlue`, `IPhO_RubricGray`
- **Paragraph & Character Styles** (**Home → Styles**):
  - Review: `Review_Title`, `Review_Subtitle`
  - IPhO: `IPhO_Title`, `IPhO_Part`, `IPhO_Solution`, `IPhO_RubricSectionRed`, `IPhO_RubricSectionBlue`, `IPhO_RubricSectionGray`, `IPhO_UnassignedPts`
  - Shared: `EquationNumbered`
- **Headers & Footers**: Edit the template's header/footer visually (fonts, border colors, logos) while keeping placeholders like `{{TITLE}}` and `{{ORG}}`. Any future conversion immediately inherits your changes, and `docx2tex` detects boxes by style ID so recolored boxes still round-trip cleanly back to LaTeX.

> **Note:** Running `docconv sync-word-blocks` harvests your live style edits from `templates/template_*.docx` and any custom YAML styles into `BuildingBlocks.dotx` **without** overwriting the templates themselves (unlike `rebuild-templates`, which resets stock bundled templates).

### 1-Click Insertion in Word (`BuildingBlocks.dotx`)

Microsoft Word loads reusable Quick Parts, Quick Tables, and Equation Building Blocks from `.dotx` templates in its `STARTUP` directory. Run once (and restart Word):

```powershell
docconv install-word-blocks
```

This installs `templates/DocumentConversion_BuildingBlocks.dotx` into `%APPDATA%\Microsoft\Word\STARTUP\`, adding **24+ ready-to-insert blocks** linked to your template styles:
- `Numbered Equation` (**Insert → Equation** / **Quick Parts**): centered editable OMML equation with right-aligned automatic `(SEQ Equation)` numbering
- `Figure + Caption` (`English` / `Hebrew`, **Quick Parts**) & `Table + Caption` (`English` / `Hebrew`, **Quick Tables**): centered figure/table starters with dynamic `SEQ Figure` / `SEQ Table` fields
- `IPhO Question Box` (`Hebrew` / `English`) & `IPhO Marking Scheme` in **Red, Blue, and Gray** (`Hebrew` / `English`, **Quick Tables**)
- All 5 Review Callout Boxes in both LTR English and RTL Hebrew (**Quick Tables**)
- Starter tables for any box declared in your custom YAML styles (`sync-word-blocks`)

---

## Creating Custom Declarative Styles (YAML, Zero Python)

To support a new simple `.sty` package + custom `.docx` template without editing any Python code:

1. Create a `.docx` template defining your Word Table Styles (for 2-row titled boxes) and/or Word Paragraph Styles.
2. Create `<name>.yaml` in `styles/` (or alongside your document, or in a folder listed in `DOCCONV_STYLES_DIR`) following [custom_style.yaml.example](file:///C:/Users/Alon/scripts/DocumentConversion/styles/custom_style.yaml.example):
   ```yaml
   name: lab_notes
   latex_package: lab_notes
   template: template_lab_notes_{lang}.docx

   boxes:
     - latex_env: theorembox
       word_table_style: Lab_TheoremBox
       has_title: true
       numbered: true
       within_section: true
       title_prefix_en: "Theorem"
       title_prefix_he: "משפט"

   paragraphs:
     - latex_cmd: keypoint
       word_style: Lab_KeyPoint
   ```
3. Run `docconv list-styles` to confirm discovery. Auto-detection (`--style auto`), `--template auto`, `.tex` → `.docx`, and `.docx` → `.tex` round-trips work automatically.

---

## Built-in Olympiad Styles

- **IPhO (`--style ipho` — `ipho_olympiad_style.sty` v1.1 + `ipho_styling.module`)**: `\iphoTitle`, `\iphoPart`, `\iphoqbox`, `iphoqblock`, `iphoSolution`, `iphomarkingscheme` (`\iphomarksection`, `\iphomarkitem`, `\iphomarkrow`, `\setrubriccolor{red|blue|gray}`), and live Word bookmark/formula point-summing (`PART_PTS_*`, `PTS_*`).
- **Olympiad Review (`--style review` — `olympiad_review.sty` v1.1)**: `\reviewtitle`, `\reviewsubtitle`, `\revieworg`, `\makereviewtitle`, and 5 breakable callout environments (`summarybox`, `examplebox`, `ideabox`, `remarkbox`, `warningbox`) in English (LTR) and Hebrew (RTL).

---

## Requirements & Testing

- **Runtime dependencies:** Python 3.10+ (`lxml`, `PyYAML`), `pandoc`, TeX Live / `xelatex` (required for TikZ rendering and PDF compilation), LyX 2.4 (`lyx`, `tex2lyx`), and Poppler (`pdftoppm` for PNG TikZ output).
- **Run tests** (from `C:\Users\Alon\scripts\DocumentConversion`):
  ```powershell
  $env:PYTHONPATH = "src"

  # Tier 1 fast unit tests
  python -m unittest tests.test_lang_detect tests.test_common_utils tests.test_tex2docx tests.test_docx2tex tests.test_tex2lyx tests.test_ipho_styles tests.test_review_styles tests.test_markdown

  # Tier 2 & 3 integration, round-trip, Word template/YAML, and QoL feature tests (requires pandoc/lyx/xelatex)
  python -m unittest tests.test_integration tests.test_roundtrip tests.test_word_templates tests.test_qol_features
  ```
