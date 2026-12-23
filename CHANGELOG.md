# Changelog

## v1.0.0 (2026-12-23)

- Initial public open-source release under the MIT License.
- Added 10 academic journal & conference LaTeX template profiles (`ieee`, `elsevier`, `springer`, `acm`, `revtex`, `cvpr`, `icml`, `acl`, `mdpi`, `ctex`) plus automatic X-projection two-column gutter detection.
- Added cross-platform LaTeX & CJK font resolver (`scripts/font_resolver.py`) with math-glyph protection (`CMMI`/`CMSY`/`CMEX`/`MSAM`/`MSBM`/`NewTXMI`/`STIXMath`) and Type-1 ligature normalization.
- Upgraded `scripts/fixed_layout.py` with automatic figure/equation protection (`--auto-regions`), cross-gutter line splitting, academic reading-order sorting, mixed portrait/landscape page sections, and `--debug-overlay` visual QA plots.
- Upgraded `scripts/render_word.py` with cross-platform Word COM / LibreOffice rendering and side-by-side pixel-fidelity comparison (`compare`).
- Added unified `pdf-to-word` CLI (`scripts/cli.py`), `pyproject.toml`, and full unit test suite.
