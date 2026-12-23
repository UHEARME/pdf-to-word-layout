# Engine Selection & Hybrid Architecture

## Third-Party Engine Trade-offs

- **[ArtifexSoftware/pdf2docx](https://github.com/ArtifexSoftware/pdf2docx)** (MIT): Direct rule-based DOCX reconstruction (paragraphs, tables, columns). Works well for clean single-column business/technical PDFs, especially with our in-memory `preserve_spacing` fix for split LaTeX whitespace spans. However, on dense **two-column academic LaTeX PDFs** (IEEE, Elsevier, ACM, REVTeX, CVPR), rule-based flow reconstruction frequently interleaves columns and corrupts Type-1 math glyphs (`CMMI`/`CMSY`).
- **[Docling](https://github.com/docling-project/docling)** & **[Marker](https://github.com/datalab-to/marker)**: Strong layout-to-Markdown/JSON extractors for LLM RAG pipelines, not designed for exact Word page geometry preservation.

## Our Dual-Mode Architecture

`pdf-to-word-layout` combines both worlds in one verifiable workflow:

1. **Pre-Flight Academic Inspector (`scripts/journal_profiles.py`)**: Detects two-column gutters via X-projection density, identifies embedded LaTeX/math fonts and 10 major journal templates, and flags scanned PDFs upfront.
2. **Flowing Engine (`scripts/convert.py`)**: Wraps `pdf2docx` with an in-memory whitespace-span merge fix (zero disk mutation of installed packages) for clean reflowable documents.
3. **Two-Column Hybrid Engine (`scripts/fixed_layout.py`)**: For two-column papers and math/figure-dense manuscripts, automatically detects figures/vector plots/equations (`--auto-regions`), prevents cross-gutter line merging, sorts text boxes in strict academic reading order (`top span → Col 1 → Col 2 → bottom span`), maps 35+ LaTeX/CJK fonts cross-platform (`scripts/font_resolver.py`), and preserves exact mixed page sizes via Word sections.
4. **Visual QA Renderer (`scripts/render_word.py`)**: Re-renders the generated DOCX through Microsoft Word COM (Windows) or LibreOffice headless (macOS/Linux/Windows) and generates a side-by-side visual comparison PNG with per-page pixel-fidelity scoring.
