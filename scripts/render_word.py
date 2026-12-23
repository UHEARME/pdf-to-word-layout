"""Render DOCX via Word COM or LibreOffice and run side-by-side visual QA against the source PDF."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFont
import pymupdf as fitz


def _load_banner_font(size: int = 20):
    for name in (
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/System/Library/Fonts/Helvetica.ttc",
    ):
        if Path(name).is_file():
            try:
                return ImageFont.truetype(name, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _render_via_word(src: Path, dst: Path) -> dict[str, Any]:
    import win32com.client

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    doc = None
    try:
        doc = word.Documents.Open(str(src), ReadOnly=True, AddToRecentFiles=False)
        doc.Repaginate()
        pages = int(doc.ComputeStatistics(2))
        doc.ExportAsFixedFormat(str(dst), 17)
        return {"engine": "microsoft_word", "pages": pages, "pdf": str(dst)}
    finally:
        if doc is not None:
            doc.Close(False)
        word.Quit()


def _find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    for cand in (
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
    ):
        if cand.is_file():
            return str(cand)
    return None


def _render_via_libreoffice(src: Path, dst: Path) -> dict[str, Any]:
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) not found on PATH")
    with tempfile.TemporaryDirectory(prefix="pdf2word-lo-") as tmp:
        cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(src)]
        res = subprocess.run(cmd, capture_output=True, text=True, check=False)
        produced = Path(tmp) / f"{src.stem}.pdf"
        if res.returncode != 0 or not produced.is_file():
            raise RuntimeError(f"LibreOffice export failed: {res.stderr.strip() or res.stdout.strip()}")
        shutil.move(str(produced), str(dst))
    pdf = fitz.open(dst)
    try:
        pages = len(pdf)
    finally:
        pdf.close()
    return {"engine": "libreoffice", "pages": pages, "pdf": str(dst)}


def render_docx_to_pdf(input_docx: Path, output_pdf: Path, engine: str = "auto", force: bool = False) -> dict[str, Any]:
    src = Path(input_docx).resolve()
    dst = Path(output_pdf).resolve()
    if not src.is_file() or src.suffix.lower() != ".docx":
        raise ValueError("Expected existing DOCX file")
    if dst.suffix.lower() != ".pdf":
        raise ValueError("Expected output .pdf path")
    if dst.exists() and not force:
        raise FileExistsError(f"Output already exists: {dst} (pass --force to overwrite)")
    dst.parent.mkdir(parents=True, exist_ok=True)

    if engine == "word":
        return _render_via_word(src, dst)
    if engine == "libreoffice":
        return _render_via_libreoffice(src, dst)

    if sys.platform == "win32":
        try:
            return _render_via_word(src, dst)
        except Exception:
            if _find_soffice():
                return _render_via_libreoffice(src, dst)
            raise
    return _render_via_libreoffice(src, dst)


def compare_pdfs(
    source_pdf: Path,
    rendered_pdf: Path,
    output_png: Path,
    *,
    page: int = 1,
    dpi: int = 160,
    left_label: str = "Original PDF",
    right_label: str = "Converted DOCX (Word Rendered)",
) -> dict[str, Any]:
    """Render side-by-side visual QA image and compute layout pixel similarity."""
    src_doc = fitz.open(Path(source_pdf).resolve())
    ren_doc = fitz.open(Path(rendered_pdf).resolve())
    try:
        src_pages = len(src_doc)
        ren_pages = len(ren_doc)
        idx = page - 1
        if idx < 0 or idx >= src_pages or idx >= ren_pages:
            raise ValueError(f"Page {page} out of range (source={src_pages}, rendered={ren_pages})")

        scale = dpi / 72.0
        p1 = src_doc[idx].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        p2 = ren_doc[idx].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
        im1 = Image.frombytes("RGB", (p1.width, p1.height), p1.samples)
        im2 = Image.frombytes("RGB", (p2.width, p2.height), p2.samples)
        if im2.size != im1.size:
            im2 = im2.resize(im1.size, Image.Resampling.LANCZOS)

        # Normalized pixel-level visual fidelity score
        a1 = np.asarray(im1, dtype=np.float32) / 255.0
        a2 = np.asarray(im2, dtype=np.float32) / 255.0
        mae = float(np.mean(np.abs(a1 - a2)))
        similarity_pct = round((1.0 - mae) * 100.0, 2)

        w, h = im1.size
        header = 54
        gap = 36
        pad = 28
        canvas = Image.new("RGB", (w * 2 + gap + pad * 2, h + header + pad * 2), (244, 246, 250))
        draw = ImageDraw.Draw(canvas)

        # Subtle drop border frames
        draw.rectangle([pad - 2, header + pad - 2, pad + w + 2, header + pad + h + 2], outline=(203, 213, 225), width=2)
        draw.rectangle([pad + w + gap - 2, header + pad - 2, pad + w * 2 + gap + 2, header + pad + h + 2], outline=(203, 213, 225), width=2)
        canvas.paste(im1, (pad, header + pad))
        canvas.paste(im2, (pad + w + gap, header + pad))

        # Crisp header labels
        banner_font = _load_banner_font(22)
        draw.rectangle([pad, pad, pad + w, pad + 44], fill=(15, 23, 42))
        draw.rectangle([pad + w + gap, pad, pad + w * 2 + gap, pad + 44], fill=(22, 101, 52))
        draw.text((pad + 16, pad + 10), f"{left_label}  (Page {page}/{src_pages})", fill=(255, 255, 255), font=banner_font)
        draw.text(
            (pad + w + gap + 16, pad + 10),
            f"{right_label}  ·  Pixel Fidelity {similarity_pct:.2f}%",
            fill=(255, 255, 255),
            font=banner_font,
        )

        out = Path(output_png).resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        canvas.save(out)
        return {
            "source_pages": src_pages,
            "rendered_pages": ren_pages,
            "page_count_match": src_pages == ren_pages,
            "compared_page": page,
            "pixel_fidelity_percent": similarity_pct,
            "comparison_png": str(out),
        }
    finally:
        src_doc.close()
        ren_doc.close()


def main(argv: list[str] | None = None) -> None:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("input", type=Path, help="Input DOCX path")
    p.add_argument("output", type=Path, help="Output PDF path")
    p.add_argument("--engine", default="auto", choices=["auto", "word", "libreoffice"], help="Rendering engine")
    p.add_argument("--compare", type=Path, default=None, help="Optional source PDF to compare visually against rendered PDF")
    p.add_argument("--compare-out", type=Path, default=None, help="Output path for side-by-side QA PNG")
    p.add_argument("--page", type=int, default=1, help="1-based page index for side-by-side comparison")
    p.add_argument("--force", action="store_true", help="Allow overwriting existing output PDF")
    a = p.parse_args(argv)

    result = render_docx_to_pdf(a.input, a.output, engine=a.engine, force=a.force)
    if a.compare is not None:
        cmp_out = a.compare_out or a.output.with_suffix(".compare.png")
        result["comparison"] = compare_pdfs(a.compare, a.output, cmp_out, page=a.page)
    print(json.dumps(result, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
