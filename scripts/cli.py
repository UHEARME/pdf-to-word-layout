"""Unified CLI for pdf-to-word-layout: inspect, convert, fixed, auto, render, compare."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from convert import convert_flowing
from fixed_layout import reconstruct_fixed_layout
from journal_profiles import JOURNAL_PROFILES, inspect_pdf
from render_word import compare_pdfs, render_docx_to_pdf

__version__ = "1.0.0"


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(
        prog="pdf-to-word",
        description="High-fidelity PDF to Word (DOCX) converter tailored for two-column academic LaTeX papers.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    # inspect
    p_insp = sub.add_parser("inspect", help="Inspect journal template, two-column gutter, LaTeX/math fonts, and recommended mode")
    p_insp.add_argument("input", type=Path, help="Input PDF path")
    p_insp.add_argument("--max-pages", type=int, default=None, help="Limit inspection to first N pages")

    # profiles
    sub.add_parser("profiles", help="List all supported academic journal LaTeX template profiles")

    # convert (flowing pdf2docx)
    p_conv = sub.add_parser("convert", help="Flowing conversion via pdf2docx with LaTeX whitespace-span fix")
    p_conv.add_argument("input", type=Path)
    p_conv.add_argument("output", type=Path)
    p_conv.add_argument("--pages", default=None)
    p_conv.add_argument("--force", action="store_true")

    # fixed (hybrid two-column layout-preserving)
    p_fix = sub.add_parser("fixed", help="Hybrid layout-preserving conversion (editable prose + crisp equations/figures)")
    p_fix.add_argument("input", type=Path)
    p_fix.add_argument("output", type=Path)
    p_fix.add_argument("--regions", type=Path, default=None)
    p_fix.add_argument("--no-auto-regions", action="store_true")
    p_fix.add_argument("--profile", default="auto", choices=["auto", *sorted(JOURNAL_PROFILES.keys())])
    p_fix.add_argument("--dpi", type=int, default=288)
    p_fix.add_argument("--pages", default=None)
    p_fix.add_argument("--debug-overlay", type=Path, default=None)
    p_fix.add_argument("--force", action="store_true")

    # auto (smart router)
    p_auto = sub.add_parser("auto", help="Inspect PDF and automatically pick hybrid fixed mode or flowing mode")
    p_auto.add_argument("input", type=Path)
    p_auto.add_argument("output", type=Path)
    p_auto.add_argument("--profile", default="auto", choices=["auto", *sorted(JOURNAL_PROFILES.keys())])
    p_auto.add_argument("--dpi", type=int, default=288)
    p_auto.add_argument("--pages", default=None)
    p_auto.add_argument("--debug-overlay", type=Path, default=None)
    p_auto.add_argument("--force", action="store_true")

    # render
    p_ren = sub.add_parser("render", help="Render DOCX to PDF via Microsoft Word or LibreOffice for visual QA")
    p_ren.add_argument("input", type=Path)
    p_ren.add_argument("output", type=Path)
    p_ren.add_argument("--engine", default="auto", choices=["auto", "word", "libreoffice"])
    p_ren.add_argument("--force", action="store_true")

    # compare
    p_cmp = sub.add_parser("compare", help="Generate side-by-side visual QA PNG comparing original PDF vs rendered DOCX PDF")
    p_cmp.add_argument("source_pdf", type=Path)
    p_cmp.add_argument("rendered_pdf", type=Path)
    p_cmp.add_argument("output_png", type=Path)
    p_cmp.add_argument("--page", type=int, default=1)
    p_cmp.add_argument("--dpi", type=int, default=160)

    args = parser.parse_args(argv)

    if args.command == "profiles":
        rows = [
            {
                "id": p.id,
                "name": p.name,
                "latex_classes": list(p.latex_classes),
                "columns": p.expected_columns,
                "page_sizes": list(p.page_sizes),
                "notes": p.notes,
            }
            for p in JOURNAL_PROFILES.values()
        ]
        print(json.dumps(rows, indent=2, ensure_ascii=False))
        return

    if args.command == "inspect":
        print(json.dumps(inspect_pdf(args.input, max_sample_pages=args.max_pages), indent=2, ensure_ascii=False))
        return

    if args.command == "convert":
        print(json.dumps(convert_flowing(args.input, args.output, pages_spec=args.pages, force=args.force), indent=2, ensure_ascii=False))
        return

    if args.command == "fixed":
        auto_regions = False if args.no_auto_regions else (True if args.regions is None else None)
        res = reconstruct_fixed_layout(
            args.input,
            args.output,
            regions_path=args.regions,
            auto_regions=auto_regions,
            profile=args.profile,
            dpi=args.dpi,
            pages_spec=args.pages,
            force=args.force,
            debug_overlay_dir=args.debug_overlay,
        )
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return

    if args.command == "auto":
        info = inspect_pdf(args.input)
        if info["recommended_mode"] == "ocr_required":
            raise SystemExit("PDF appears scanned/image-only; run OCR before converting to editable Word.")
        if info["recommended_mode"] == "fixed":
            res = reconstruct_fixed_layout(
                args.input,
                args.output,
                auto_regions=True,
                profile=args.profile,
                dpi=args.dpi,
                pages_spec=args.pages,
                force=args.force,
                debug_overlay_dir=args.debug_overlay,
            )
        else:
            res = convert_flowing(args.input, args.output, pages_spec=args.pages, force=args.force)
        print(json.dumps({"inspection_recommendation": info["recommended_mode"], "result": res}, indent=2, ensure_ascii=False))
        return

    if args.command == "render":
        print(json.dumps(render_docx_to_pdf(args.input, args.output, engine=args.engine, force=args.force), indent=2, ensure_ascii=False))
        return

    if args.command == "compare":
        print(json.dumps(compare_pdfs(args.source_pdf, args.rendered_pdf, args.output_png, page=args.page, dpi=args.dpi), indent=2, ensure_ascii=False))
        return


if __name__ == "__main__":
    main()
