"""Flowing PDF-to-DOCX conversion via pdf2docx with LaTeX whitespace-span preservation and pre-flight checks."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any
import pymupdf

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from fixed_layout import parse_page_selection
from journal_profiles import inspect_pdf

_PATCHED = False


def _install_spacing_patch() -> None:
    """Merge equal-style adjacent spans in memory so LaTeX justification spaces aren't dropped by pdf2docx."""
    global _PATCHED
    if _PATCHED:
        return
    from pdf2docx.page.RawPageFitz import RawPageFitz

    _extract = RawPageFitz._preprocess_text

    def preserve_spacing(self, **settings):
        blocks = _extract(self, **settings)
        for block in blocks:
            for line in block.get("lines", []):
                spans = []
                for span in line["spans"]:
                    if spans and all(spans[-1][key] == span[key] for key in ("font", "size", "flags", "color")):
                        spans[-1]["chars"].extend(span["chars"])
                        spans[-1]["bbox"] = tuple(pymupdf.Rect(spans[-1]["bbox"]) | pymupdf.Rect(span["bbox"]))
                    else:
                        spans.append(span)
                line["spans"] = spans
        return blocks

    RawPageFitz._preprocess_text = preserve_spacing
    _PATCHED = True


def convert_flowing(
    input_pdf: Path,
    output_docx: Path,
    *,
    pages_spec: str | None = None,
    force: bool = False,
    write_report: bool = True,
) -> dict[str, Any]:
    """Convert a text PDF to a flowing Word document while reporting academic layout caveats."""
    src = Path(input_pdf).resolve()
    dst = Path(output_docx).resolve()
    if not src.is_file() or src.suffix.lower() != ".pdf":
        raise ValueError("Input must be an existing PDF")
    if dst.suffix.lower() != ".docx":
        raise ValueError("Output must end with .docx")
    if dst.exists() and not force:
        raise FileExistsError(f"Output already exists: {dst} (pass --force to overwrite)")
    dst.parent.mkdir(parents=True, exist_ok=True)

    inspection = inspect_pdf(src)
    warnings: list[str] = []
    if inspection["is_scanned_suspect"]:
        warnings.append("PDF appears scanned/image-only; run OCR first instead of expecting editable text.")
    if inspection["is_two_column"]:
        warnings.append(
            f"Two-column layout detected ({inspection['detected_profile_name']}); "
            "inspect output carefully and use fixed_layout.py if columns interleave."
        )
    if inspection["math_fonts"]:
        warnings.append(
            f"LaTeX math fonts detected ({', '.join(inspection['math_fonts'][:5])}); "
            "use fixed_layout.py to protect displayed formulas at high DPI."
        )

    _install_spacing_patch()
    from pdf2docx import Converter

    pages = parse_page_selection(pages_spec, inspection["pages"]) if pages_spec else None
    cv = Converter(str(src))
    try:
        cv.convert(str(dst), pages=pages, multi_processing=False)
    finally:
        cv.close()

    report = {
        "mode": "flowing_pdf2docx",
        "input": str(src),
        "output": str(dst),
        "pages_converted": len(pages) if pages is not None else inspection["pages"],
        "detected_profile": inspection["detected_profile"],
        "detected_profile_name": inspection["detected_profile_name"],
        "is_two_column": inspection["is_two_column"],
        "warnings": warnings,
    }
    if write_report:
        dst.with_suffix(".conversion.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    return report


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("input", type=Path, help="Input PDF path")
    p.add_argument("output", type=Path, help="New output DOCX path")
    p.add_argument("--pages", default=None, help="Optional 1-based page range, e.g. '1-3,5'")
    p.add_argument("--force", action="store_true", help="Allow overwriting existing output DOCX")
    p.add_argument("--no-report", action="store_true", help="Skip writing sidecar .conversion.json")
    a = p.parse_args(argv)

    report = convert_flowing(a.input, a.output, pages_spec=a.pages, force=a.force, write_report=not a.no_report)
    if report["warnings"]:
        for w in report["warnings"]:
            print(f"[warning] {w}", file=sys.stderr)
    print(json.dumps(report, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
