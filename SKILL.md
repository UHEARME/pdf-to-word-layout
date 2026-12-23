---
name: pdf-to-word-layout
description: Convert local PDFs — especially two-column academic LaTeX papers (IEEE, Elsevier, Springer, ACM, REVTeX, CVPR/ICML/ACL, MDPI, CTeX) — to editable Word (DOCX) while preserving column order, math equations, and vector figures, with automated visual QA. Use for PDF转Word、PDF转DOCX、论文双栏PDF转Word、保留公式与图表格式; not for rewriting manuscript content or converting Word to PDF alone.
---

# PDF to Word Layout · 双栏学术 PDF 高保真转 Word

Use a separate output folder. Never overwrite the input PDF or an existing DOCX unless explicitly requested (`--force`). Start from the PDF named by the user or unambiguously active in the conversation.

## 1. Pre-flight Inspection (Always Run First)

Inspect the PDF to detect **one-column vs two-column gutters**, **embedded LaTeX/math fonts**, **journal template**, **mixed page sizes**, and **scanned-PDF risk**:

```bash
python scripts/cli.py inspect INPUT.pdf
```

- **Scanned / image-only PDFs** (`is_scanned_suspect: true`): Report clearly and establish whether local OCR is available first; do not silently substitute an uneditable image-only DOCX.
- **Two-column or math/figure-dense academic PDFs** (`IEEEtran`, `cas-dc`/`elsarticle`, `sn-jnl`, `acmart`, `REVTeX`, `CVPR`/`ICML`/`ACL`, `MDPI`, `CTeX`): Prefer **Hybrid Layout Mode** (`fixed_layout.py` / `cli.py fixed`) so columns never interleave and Type-1 math glyphs (`CMMI`/`CMSY`/`NewTXMI`) stay razor-sharp. See [references/journal-templates.md](references/journal-templates.md).
- **Clean single-column prose PDFs**: Use **Flowing Mode** (`convert.py` / `cli.py convert`) for full paragraph reflow editability.
- **Automatic routing**: Run `python scripts/cli.py auto INPUT.pdf OUTPUT.docx` to let the inspector choose automatically.

## 2. Conversion Modes

### Mode A: Hybrid Two-Column Layout-Preserving (`fixed_layout.py`) — Recommended for Academic Papers

```bash
# Automatic journal detection + automatic figure/equation protection + QA debug overlays
python scripts/fixed_layout.py INPUT.pdf OUTPUT.docx --profile auto --debug-overlay qa_overlays/

# Explicit journal profile and page subset
python scripts/fixed_layout.py INPUT.pdf OUTPUT.docx --profile ieee --pages 1-4 --dpi 300

# Supply custom/edited protected regions JSON (0-based page -> list of [x0,y0,x1,y1] pt boxes)
python scripts/fixed_layout.py INPUT.pdf OUTPUT.docx --regions custom_regions.json
```

What it guarantees:
- **Two-column safety**: Detects the exact gutter on every page, splits any cross-gutter line spans, and writes editable text boxes in strict academic reading order (`top spanning → Column 1 → Column 2 → bottom spanning`).
- **Automatic equation & figure protection**: Raster images, clustered vector plots, math-font lines (`CMMI`/`CMSY`/`CMEX`/`MSAM`/`MSBM`/`NewTXMI`/`STIXMath`), displayed equation numbers, and journal chrome (ACM copyright strip, MDPI sidebar) stay crisp in the 288–300 DPI background layer.
- **Cross-platform LaTeX & CJK font mapping**: Maps 35+ LaTeX/publisher/system fonts (`NimbusRomNo9L`, `CMR`, `LMRoman`, `TeXGyreTermes`, `LinLibertineT`, `URWPalladioL`, `FandolSong`, `SimSun`, `Calibri`, etc.) cleanly with bold/italic/color preservation and ligature normalization (`ﬁ→fi`, `ﬂ→fl`). Supports mixed portrait/landscape page sizes via Word sections.
- **Full transparency**: Writes `OUTPUT.conversion.json` (editable line/char counts, detected columns, protected math lines) and `OUTPUT.regions.json` (auto-detected boxes you can tweak).

> **Editability honesty**: Hybrid mode creates positioned editable text boxes over a protected equation/figure layer; it does not produce native OMML Word equations or semantic reflowing Word tables. Always report editable line/character counts and any protected regions explicitly.

### Mode B: Flowing Reflowable DOCX (`convert.py`)

```bash
python scripts/convert.py INPUT.pdf OUTPUT.docx [--pages 1-5]
```

Wraps Artifex `pdf2docx` with an in-memory fix (`preserve_spacing`) that merges equal-style adjacent spans so LaTeX justification spaces are not dropped.

## 3. Mandatory Visual QA in Target Application

Successful file creation alone is **not** successful conversion. Re-render the generated DOCX and compare visually against the original PDF:

```bash
# Windows (private hidden Microsoft Word instance) or Linux/macOS (LibreOffice headless)
python scripts/render_word.py OUTPUT.docx qa/rendered.pdf --compare INPUT.pdf --compare-out qa/compare_p1.png --page 1
```

Inspect the rendered PDF and side-by-side comparison PNG for:
- Exact page-count parity and two-column reading order
- Intact equations, superscripts/subscripts, Greek symbols, and vector figures
- No text clipping, overlap, or missing captions

Report the actual editability stats, pixel-fidelity score, and any remaining caveats. Never upload unpublished manuscripts to online conversion services.
