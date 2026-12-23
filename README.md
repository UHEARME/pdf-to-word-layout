<div align="center">

# PDF to Word Layout

**High-Fidelity PDF to Editable Word (DOCX) Conversion & Visual Verification Toolkit for Multi-Column Academic and Technical Documents**

*Two-Column Layout Preservation · Automatic Formula & Vector-Figure Protection · 10 Academic LaTeX Journal Profiles · Automated Word / LibreOffice Visual QA · CLI & AI Agent Skill*

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](pyproject.toml)
[![CI](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml/badge.svg)](https://github.com/UHEARME/pdf-to-word-layout/actions/workflows/ci.yml)
[![Journal Templates](https://img.shields.io/badge/Journal_LaTeX_Templates-10-16A34A)](#supported-journal-and-conference-templates)
[![AI Agent Skill](https://img.shields.io/badge/AI_Agent_Skill-Claude%20%7C%20Codex%20%7C%20Antigravity-0F172A)](#ai-agent-skill-integration)

**English** · [简体中文](README_CN.md)

</div>

---

## Overview

**PDF to Word Layout** is a local Python CLI and AI Agent Skill for converting **multi-column academic papers, technical reports, and LaTeX-compiled PDFs** into editable Microsoft Word (`.docx`) documents while preserving column reading order, mathematical formulas, and vector figures.

Rather than relying on a single heuristic, the toolkit integrates four stages in one reproducible pipeline: **pre-flight layout inspection**, **dual-mode conversion** (reflowable `pdf2docx` for single-column prose or hybrid layout-preserving reconstruction for two-column/formula-heavy manuscripts), **cross-platform LaTeX/CJK font resolution**, and **automated visual verification** in Microsoft Word or LibreOffice.

<p align="center">
  <img src="assets/before-after-comparison.png" alt="Original Two-Column IEEE PDF vs Converted Editable DOCX Rendered by Microsoft Word (98.13% Pixel Fidelity)" width="100%"/>
  <em>End-to-end visual verification: <strong>Original two-column IEEE-style PDF (left)</strong> vs <strong>Converted editable DOCX re-rendered in Microsoft Word (right)</strong> — 1:1 page parity, 98.13% pixel fidelity, 57 editable prose lines, intact vector plot and displayed equation <code>(1)</code>.</em>
</p>

<p align="center">
  <img src="assets/qa-region-detection.png" alt="Automatic Two-Column Gutter, Editable Prose, and Protected Region Detection Overlay" width="76%"/>
  <em>Visual verification overlay (<code>--debug-overlay</code>): <strong>Green</strong> = reconstructed editable prose lines, <strong>Red</strong> = automatically protected figures and equations, <strong>Blue dashed line</strong> = detected two-column gutter.</em>
</p>

---

## Architecture & Core Capabilities

| Stage | CLI Subcommand / Script | Purpose & Function |
| :--- | :--- | :--- |
| **1. Pre-Flight Inspection** | `pdf-to-word inspect` (`journal_profiles.py`) | Detects one- vs two-column gutters via X-projection density, embedded LaTeX/math fonts, mixed portrait/landscape dimensions, journal template match, and scanned-PDF risk. |
| **2. Hybrid Two-Column Reconstruction** | `pdf-to-word fixed` (`fixed_layout.py`) | Splits cross-gutter text spans, orders editable prose in academic reading order (`top span → Col 1 → Col 2 → bottom span`), maps 35+ LaTeX/CJK fonts cross-platform, and preserves vector figures and math lines at 288–300 DPI. |
| **3. Reflowable Conversion** | `pdf-to-word convert` (`convert.py`) | Wraps `pdf2docx` with an in-memory equal-style span merge (`preserve_spacing`) to retain LaTeX justification spaces for clean single-column documents. |
| **4. Integrated Visual QA** | `pdf-to-word render` / `compare` (`render_word.py`) | Re-renders the generated `.docx` via Microsoft Word COM (Windows) or headless LibreOffice (Linux/macOS) and outputs side-by-side comparison proofs with page-count parity and pixel-fidelity metrics. |

---

## Supported Journal and Conference Templates

Built-in layout profiles (`--profile auto | <id>`) cover 10 widely used academic LaTeX document classes:

| Profile | Publisher / Venue | LaTeX Class | Geometry | Typographic & Layout Adaptation |
| :--- | :--- | :--- | :--- | :--- |
| `ieee` | IEEE Transactions & Conferences | `IEEEtran` | 2-col, US Letter | Maps `NimbusRomNo9L` / `NewTX` / Times → `Times New Roman`; preserves full-width abstracts and `Fig.` graphics |
| `elsevier` | Elsevier Double-Column | `cas-dc`, `elsarticle [5p]` | 2-col, A4 / 5p trim | Supports `CMR` / `LMRoman` / `Charter` / `STIX` / `AdvOT`; retains boxed abstracts and running headers |
| `springer` | Springer Nature | `sn-jnl`, `svjour3` | 2-col / 1-col, A4/Letter | Maps `TeXGyreTermes` / `MinionPro` / `MyriadPro`; protects shaded abstract frames |
| `acm` | ACM Proceedings & Transactions | `acmart [sigconf]` | 2-col, US Letter | Maps `LinLibertineT` / `LinBiolinumT` → `Georgia` / `Arial`; protects page-1 bottom-left copyright block |
| `revtex` | APS / AIP Physics (`PRL`, `PRX`) | `revtex4-2 [reprint]` | 2-col, US Letter | Protects `CMMI` / `CMSY` / `CMEX` / `MSAM` / `MSBM` math glyphs and `widetext` blocks |
| `cvpr` | CVPR / ICCV / ECCV | `cvpr.sty`, `iccv.sty` | 2-col, US Letter | Maintains reading order around full-width teaser `figure*` and wide benchmark `table*` |
| `icml` | ICML | `icml*.sty` | 2-col, US Letter (`0.25"` gutter) | Calibrated for wide column separation and framed algorithm blocks |
| `acl` | ACL / EMNLP / NAACL | `acl.sty` | 2-col, A4 (`11pt`) | Preserves exact A4 point dimensions per Word section |
| `mdpi` | MDPI Journals | `mdpi.cls` | Asymmetric left sidebar + main column, A4 | Maps `URWPalladioL` / `Palatino` → `Palatino Linotype`; isolates left metadata sidebar |
| `ctex` | Chinese Academic Journals (GB/T) | `ctexart` | 2-col, A4 | Maps `FandolSong` / `SimSun` / `SimHei` / `KaiTi` / `FangSong` with `w:eastAsia` and CJK width metrics |

See [references/journal-templates.md](references/journal-templates.md) for detailed typography and layout notes.

---

## Quick Start

### Installation

```bash
git clone https://github.com/UHEARME/pdf-to-word-layout.git
cd pdf-to-word-layout
pip install -e .
# Optional on Windows for native Microsoft Word COM visual verification:
pip install pywin32
```

### Usage

```bash
# 1. Inspect page geometry, columns, embedded LaTeX/math fonts, and recommended mode
pdf-to-word inspect examples/ieee_two_column_demo.pdf

# 2. Automatic routing (selects hybrid mode for two-column/math PDFs, flowing mode for 1-column prose)
pdf-to-word auto paper.pdf outputs/paper.docx --debug-overlay outputs/qa_overlays

# 3. Hybrid two-column mode with explicit journal profile, page range, and background DPI
pdf-to-word fixed paper.pdf outputs/paper.docx --profile ieee --pages 1-4 --dpi 300

# 4. Flowing conversion mode for single-column reflowable documents
pdf-to-word convert report.pdf outputs/report.docx

# 5. Automated visual verification in Word / LibreOffice
pdf-to-word render outputs/paper.docx outputs/qa/rendered.pdf
pdf-to-word compare paper.pdf outputs/qa/rendered.pdf outputs/qa/compare_p1.png --page 1
```

> **Editability Scope**: Hybrid mode reconstructs horizontal prose lines as positioned editable Word text boxes over a high-DPI equation and figure layer, preserving exact settled page layouts without altering math symbols. Detailed editable line and character counts are written to the `.conversion.json` sidecar for transparent review.

---

## AI Agent Skill Integration

Compatible with **Google Antigravity**, **Claude Code**, **Codex**, and **Cursor**:

```bash
# Antigravity
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.gemini/config/skills/pdf-to-word-layout

# Claude Code / Codex
git clone https://github.com/UHEARME/pdf-to-word-layout.git ~/.claude/skills/pdf-to-word-layout
```

---

## Testing & Verification

```bash
python -m unittest discover -s tests -v
python examples/generate_demo.py
```

## License

Released under the [MIT License](LICENSE).
