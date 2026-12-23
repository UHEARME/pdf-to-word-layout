<div align="center">

# PDF to Word Layout

**High-Fidelity PDF to Editable Word (DOCX) Converter Built for Two-Column Academic LaTeX Papers**

*Preserves Two-Column Reading Order, Math Equations (`CMMI`/`CMSY`), Vector Figures & Journal Layouts · 10 Built-In Journal Templates · Automated Visual QA · CLI + AI Agent Skill*

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](pyproject.toml)
[![CI](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml/badge.svg)](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml)
[![Journal Templates](https://img.shields.io/badge/Journal_LaTeX_Templates-10-16A34A)](#supported-academic-journal-latex-templates)
[![AI Agent Skill](https://img.shields.io/badge/AI_Agent_Skill-Claude%20%7C%20Codex%20%7C%20Antigravity-0F172A)](#use-as-an-ai-agent-skill)

**English** · [简体中文](README_CN.md)

</div>

---

> **Why do ordinary PDF-to-Word tools fail on academic papers?**
> When converting two-column `pdfLaTeX` manuscripts (**IEEE**, **Elsevier**, **Springer Nature**, **ACM**, **REVTeX**, **CVPR/ICML/ACL**, **CTeX**) into Word `.docx`, rule-based converters routinely scramble left/right columns, drop justification spaces, explode Matplotlib/TikZ vector charts, and turn Type-1 math glyphs (`CMMI`, `CMSY`, `MSAM`, `MSBM`) into mojibake.
>
> **PDF to Word Layout** solves this with a **dual-mode architecture** + **automated Visual QA**: it inspects column gutters and LaTeX fonts first, reconstructs prose as editable Word text boxes in strict academic reading order while locking equations and vector figures at **288–300 DPI**, and verifies the result by re-rendering the DOCX in Microsoft Word or LibreOffice.

<p align="center">
  <img src="assets/before-after-comparison.png" alt="Original Two-Column IEEE PDF vs Converted Editable DOCX Rendered by Microsoft Word (98.13% Pixel Fidelity)" width="100%"/>
  <em>Real end-to-end visual verification: <strong>Original IEEE-style two-column PDF (left)</strong> vs <strong>Converted editable DOCX re-rendered by Microsoft Word (right)</strong> — 1:1 page parity, 98.13% pixel fidelity, 57 editable prose lines, intact vector chart &amp; equation <code>(1)</code>.</em>
</p>

<p align="center">
  <img src="assets/qa-region-detection.png" alt="Automatic Two-Column Gutter, Editable Prose, and Protected Figure/Math Region Detection Overlay" width="76%"/>
  <em>Annotated QA Debug Overlay (<code>--debug-overlay</code>): <strong style="color:#16a34a">Green</strong> = editable Word prose lines, <strong style="color:#dc2626">Red</strong> = auto-protected vector figures &amp; math equations, <strong style="color:#2563eb">Blue dashed line</strong> = detected two-column gutter.</em>
</p>

---

## Supported Academic Journal LaTeX Templates

Researched and tuned for the **10 most common two-column & scientific LaTeX classes** (auto-detected via `--profile auto` or explicitly selectable):

| Profile | Publisher / Venue | LaTeX Class | Layout & Page Size | Key Fonts & Specific Handling |
| :--- | :--- | :--- | :--- | :--- |
| `ieee` | IEEE Transactions & Conferences | `IEEEtran` | 2-col, US Letter | `NimbusRomNo9L` / `NewTX` / Times → `Times New Roman`; protects `Fig.` vector charts & full-width abstracts |
| `elsevier` | Elsevier Double-Column | `cas-dc`, `elsarticle` `[5p]` | 2-col, A4 / 5p trim | `CMR` / `LMRoman` / `Charter` / `STIX` / `AdvOT`; keeps boxed abstracts & running headers intact |
| `springer` | Springer Nature | `sn-jnl`, `svjour3` | 2-col / 1-col, A4/Letter | `TeXGyreTermes` / `MinionPro` / `MyriadPro`; preserves shaded abstract boxes & column rules |
| `acm` | ACM Proceedings & Transactions | `acmart` `[sigconf]` | 2-col, US Letter | `LinLibertineT` / `LinBiolinumT` → `Georgia` / `Arial`; auto-protects page-1 bottom-left copyright strip |
| `revtex` | APS / AIP Physics (`PRL`, `PRX`) | `revtex4-2` `[reprint]` | 2-col, US Letter | Heavy `CMMI` / `CMSY` / `CMEX` / `MSAM` / `MSBM` math-glyph guard + `widetext` spans |
| `cvpr` | CVPR / ICCV / ECCV | `cvpr.sty`, `iccv.sty` | 2-col, US Letter | Handles top full-width teaser `figure*` & wide benchmark `table*` without scrambling column order |
| `icml` | ICML | `icml*.sty` | 2-col, US Letter (`0.25"` gutter) | Tuned wide-gutter splitting & framed algorithm block protection |
| `acl` | ACL / EMNLP / NAACL | `acl.sty` | 2-col, A4 (`11pt`) | Exact A4 point-for-point section dimensions (no US Letter cropping) |
| `mdpi` | MDPI Journals | `mdpi.cls` | Asymmetric left sidebar + right body, A4 | `URWPalladioL` / `Palatino` → `Palatino Linotype`; auto-protects left metadata sidebar |
| `ctex` | Chinese Academic Journals (GB/T) | `ctexart` | 2-col, A4 | `FandolSong` / `SimSun` / `SimHei` / `KaiTi` / `FangSong`; sets `w:eastAsia` + CJK width metrics |

See [references/journal-templates.md](references/journal-templates.md) for the complete technical matrix.

---

## Core Features

- **Pre-Flight Academic Inspector (`inspect`)**: Detects 1-col vs 2-col gutters per page, embedded LaTeX/math fonts, journal class, mixed portrait/landscape dimensions, and scanned/image-only PDFs *before* converting.
- **Two-Column Hybrid Reconstruction (`fixed`)**:
  - Automatic X-projection gutter detection + **cross-gutter span splitting** so Column 1 and Column 2 never merge horizontally.
  - Strict academic reading order: `top full-width span → Column 1 → Column 2 → bottom span`.
  - **Automatic Figure & Equation Protection (`--auto-regions`)**: Locks embedded images, clustered vector charts, math-font spans (`CMMI`/`CMSY`/`NewTXMI`/`STIXMath`), and equation numbers `(1)` into a razor-sharp 288–300 DPI background layer while exporting inspectable `.regions.json` and `--debug-overlay` PNGs.
  - **Cross-Platform Font & Ligature Engine**: Maps 35+ subsetted LaTeX/publisher/CJK fonts cleanly across Windows, macOS, and Linux, normalizes broken Type-1 ligatures (`ﬁ→fi`, `ﬂ→fl`), preserves bold/italic/RGB colors, and creates dedicated Word sections for mixed portrait + landscape pages.
- **Enhanced Flowing Mode (`convert`)**: Wraps `pdf2docx` with an in-memory whitespace-span merge fix (`preserve_spacing`) so justified LaTeX words aren't glued together — ideal for clean single-column text documents.
- **Smart Auto Router (`auto`)**: Inspects the PDF and automatically picks Hybrid Mode for two-column/math-heavy papers or Flowing Mode for clean single-column prose.
- **Automated Visual QA (`render` & `compare`)**: Re-renders the generated DOCX through a hidden Microsoft Word instance (Windows) or headless LibreOffice (Linux/macOS) and builds a side-by-side comparison PNG with exact **page-count parity** and **pixel-fidelity %**.
- **100% Local & Non-Destructive**: Never uploads unpublished manuscripts to third-party servers; refuses to overwrite existing files unless `--force` is passed.

---

## Quick Start

### Install

```bash
git clone https://github.com/UHEARME/pdf-to-word-layout.git
cd pdf-to-word-layout
pip install -e .
# On Windows (optional, for native Microsoft Word COM visual QA):
pip install pywin32
```

### Usage

```bash
# 1. Inspect a paper first (journal template, two-column gutters, math fonts, recommendation)
pdf-to-word inspect examples/ieee_two_column_demo.pdf

# 2. Smart auto-routed conversion (picks hybrid for 2-col/math papers, flowing for 1-col prose)
pdf-to-word auto paper.pdf outputs/paper.docx --debug-overlay outputs/qa_overlays

# 3. Explicit Hybrid Two-Column mode with custom DPI and page subset
pdf-to-word fixed paper.pdf outputs/paper.docx --profile ieee --pages 1-4 --dpi 300

# 4. Standard Flowing mode (for clean single-column reflowable documents)
pdf-to-word convert report.pdf outputs/report.docx

# 5. Visual QA: Render DOCX via Microsoft Word / LibreOffice and compare side-by-side
pdf-to-word render outputs/paper.docx outputs/qa/rendered.pdf
pdf-to-word compare paper.pdf outputs/qa/rendered.pdf outputs/qa/compare_p1.png --page 1
```

Or run scripts directly without installing the package:

```bash
python scripts/cli.py inspect examples/ieee_two_column_demo.pdf
python scripts/fixed_layout.py examples/ieee_two_column_demo.pdf outputs/demo.docx --debug-overlay outputs/overlays
python scripts/render_word.py outputs/demo.docx outputs/demo_word.pdf --compare examples/ieee_two_column_demo.pdf
```

> **Editability Transparency**: Hybrid mode reconstructs horizontal prose lines as positioned editable Word text boxes over a high-DPI equation/figure background. It preserves exact settled page designs without corrupting formulas, rather than synthesizing native OMML Word equations or semantic reflowing tables. Inspect the generated `.conversion.json` sidecar for exact editable line & character counts.

---

## Use as an AI Agent Skill

Drop this repository into your agent's skills folder (works with **Google Antigravity**, **Claude Code**, **Codex**, and **Cursor**):

```bash
# Antigravity
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.gemini/config/skills/pdf-to-word-layout

# Claude Code / Codex
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.claude/skills/pdf-to-word-layout
```

Then ask your agent:
> *"Convert my IEEE two-column PDF to an editable Word document using pdf-to-word-layout, keep all equations and charts intact, and verify the rendered pages."*

---

## Running Tests & Reproducing the Benchmark

```bash
python -m unittest discover -s tests -v
python examples/generate_demo.py
```

## License

Released under the [MIT License](LICENSE). If this tool saved you from manually re-formatting a two-column LaTeX paper in Word, please leave a **Star**!
