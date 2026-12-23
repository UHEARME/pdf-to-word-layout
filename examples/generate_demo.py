"""Generate the IEEE two-column academic demo PDF and run full hybrid conversion + visual QA."""
from __future__ import annotations

from pathlib import Path
import shutil
import sys
import tempfile
import pymupdf as fitz

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from fixed_layout import reconstruct_fixed_layout
from render_word import compare_pdfs, render_docx_to_pdf


def create_ieee_demo_pdf(pdf_path: Path) -> None:
    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    p = doc.new_page(width=612, height=792)

    win_fonts = Path(r"C:\Windows\Fonts")
    use_ttf = (win_fonts / "times.ttf").is_file() and (win_fonts / "cambria.ttc").is_file()
    if use_ttf:
        p.insert_font(fontname="TNR", fontfile=str(win_fonts / "times.ttf"))
        p.insert_font(fontname="TNRB", fontfile=str(win_fonts / "timesbd.ttf"))
        p.insert_font(fontname="TNRI", fontfile=str(win_fonts / "timesi.ttf"))
        p.insert_font(fontname="ARLB", fontfile=str(win_fonts / "arialbd.ttf"))
        p.insert_font(fontname="MATH", fontfile=str(win_fonts / "cambria.ttc"))
        fr, fb, fi, fsb, fm = "TNR", "TNRB", "TNRI", "ARLB", "MATH"
    else:
        fr, fb, fi, fsb, fm = "tiro", "tibo", "tiit", "hebo", "helv"

    # Journal header
    p.insert_text(
        (54, 38),
        "IEEE TRANSACTIONS ON DOCUMENT ENGINEERING, VOL. 42, NO. 1, JANUARY 2026",
        fontsize=7.5,
        fontname=fr,
        color=(0.35, 0.35, 0.35),
    )
    p.insert_text((552, 38), "1", fontsize=8, fontname=fr, color=(0.35, 0.35, 0.35))

    # Full-width Title & Authors
    p.insert_text((62, 74), "Hybrid Layout Reconstruction for Two-Column Scientific PDFs", fontsize=17, fontname=fb)
    p.insert_text((192, 96), "Alice Zhang, Member, IEEE, and Bob Chen, Member, IEEE", fontsize=10, fontname=fi)

    # Full-width Abstract
    p.insert_textbox(
        fitz.Rect(54, 112, 558, 166),
        "Abstract—Converting two-column academic LaTeX manuscripts into editable Word documents routinely fails "
        "due to cross-column interleaving, broken Type-1 ligatures, and corrupted mathematical glyphs. This paper "
        "demonstrates hybrid column-aware reconstruction across ten major journal templates while preserving equations "
        "and vector figures at 288–300 DPI. Index Terms—PDF to DOCX, IEEEtran, two-column layout, formula preservation.",
        fontsize=9,
        fontname=fr,
    )
    p.draw_line((54, 170), (558, 170), color=(0.18, 0.18, 0.18), width=0.8)

    # Column 1 (x=54..294)
    p.insert_text((54, 190), "I. INTRODUCTION", fontsize=10.5, fontname=fb)
    p.insert_textbox(
        fitz.Rect(54, 198, 294, 280),
        "Two-column LaTeX classes such as IEEEtran, Elsevier cas-dc, Springer sn-jnl, ACM acmart, and APS REVTeX "
        "dominate scientific publishing. When collaborators or production editors request an editable Microsoft Word "
        "(.docx) manuscript, conventional rule-based converters frequently merge lines across the center gutter.",
        fontsize=9.5,
        fontname=fr,
    )
    p.insert_textbox(
        fitz.Rect(54, 282, 294, 348),
        "In addition, pdfLaTeX embeds Type-1 math symbol fonts (CMMI, CMSY, MSAM, MSBM) whose character codes lack "
        "standard Unicode mappings, turning displayed equations into unreadable glyphs.",
        fontsize=9.5,
        fontname=fr,
    )

    p.insert_text((54, 366), "II. COLUMN-AWARE FORMULATION", fontsize=10.5, fontname=fb)
    p.insert_textbox(
        fitz.Rect(54, 374, 294, 426),
        "Given horizontal text-occupancy density h(x) across the central band, the column-gutter separation objective "
        "is formulated as:",
        fontsize=9.5,
        fontname=fr,
    )

    # Crisp displayed math equation + equation number
    eq_text = "L(θ) = ∑ αᵢ · ∂f(x) / ∂xᵢ + √(σ² + ε) ≈ 0" if use_ttf else "L(x) = sum a_i * df/dx_i + sqrt(s^2 + e) = 0"
    p.insert_text((62, 446), eq_text, fontsize=10.2, fontname=fm, color=(0.08, 0.14, 0.28))
    p.insert_text((276, 446), "(1)", fontsize=9.5, fontname=fr)

    p.insert_textbox(
        fitz.Rect(54, 464, 294, 548),
        "where each weight calibrates column separation and prevents zero-division near sparse figures. Lines containing "
        "math fonts or dense mathematical operators are locked into the high-DPI background layer while surrounding prose "
        "stays natively editable.",
        fontsize=9.5,
        fontname=fr,
    )
    p.insert_textbox(
        fitz.Rect(54, 550, 294, 652),
        "Reading order is enforced deterministically: top full-width blocks first, followed by Column 1 top-to-bottom, "
        "Column 2 top-to-bottom, and bottom footnotes. This eliminates cross-column text scrambling during collaborative "
        "Word review.",
        fontsize=9.5,
        fontname=fr,
    )
    p.insert_text((54, 670), "III. FONT & TEMPLATE ADAPTATION", fontsize=10.5, fontname=fb)
    p.insert_textbox(
        fitz.Rect(54, 678, 294, 744),
        "Subsetted LaTeX names (e.g., ABCDEF+NimbusRomNo9L-Regu, LMRoman10, LinLibertineT, FandolSong) are resolved "
        "cross-platform to portable Word families with calibrated character tracking.",
        fontsize=9.5,
        fontname=fr,
    )

    # Column 2 (x=318..558): Vector chart + caption + body + references
    sh = p.new_shape()
    sh.draw_rect(fitz.Rect(320, 188, 556, 336))
    sh.finish(color=(0.20, 0.28, 0.42), fill=(0.975, 0.985, 1.0), width=0.9)
    for gy in (224, 248, 272, 296):
        sh.draw_line((352, gy), (542, gy))
        sh.finish(color=(0.86, 0.89, 0.94), width=0.5)
    sh.draw_line((352, 314), (542, 314))
    sh.finish(color=(0.15, 0.15, 0.15), width=1.0)
    sh.draw_line((352, 212), (352, 314))
    sh.finish(color=(0.15, 0.15, 0.15), width=1.0)
    bars = [
        (368, 266, (0.64, 0.70, 0.78), "Rule"),
        (412, 250, (0.45, 0.58, 0.78), "OCR"),
        (456, 234, (0.20, 0.46, 0.78), "Flow"),
        (500, 216, (0.09, 0.56, 0.35), "Hybrid"),
    ]
    for bx, by, col, _ in bars:
        sh.draw_rect(fitz.Rect(bx, by, bx + 28, 314))
        sh.finish(color=(0.12, 0.12, 0.12), fill=col, width=0.6)
    sh.commit()
    p.insert_text((366, 204), "Two-Column Layout Fidelity (%)", fontsize=8.5, fontname=fsb, color=(0.10, 0.18, 0.34))
    for bx, _, _, lbl in bars:
        p.insert_text((bx + 2, 326), lbl, fontsize=7.5, fontname=fr, color=(0.2, 0.2, 0.2))
    p.insert_text((501, 213), "99%", fontsize=7.5, fontname=fsb, color=(0.09, 0.46, 0.28))

    p.insert_textbox(
        fitz.Rect(318, 342, 558, 378),
        "Fig. 1. Layout fidelity comparison on two-column academic LaTeX PDFs across IEEEtran, Elsevier cas-dc, "
        "ACM acmart, and APS REVTeX.",
        fontsize=8.5,
        fontname=fi,
    )

    p.insert_text((318, 396), "IV. AUTOMATED VISUAL QA", fontsize=10.5, fontname=fb)
    p.insert_textbox(
        fitz.Rect(318, 404, 558, 496),
        "Every converted DOCX is re-rendered via a hidden Microsoft Word instance on Windows or headless LibreOffice "
        "on Linux/macOS. Side-by-side comparison proofs report exact page-count parity and pixel-level layout fidelity "
        "before delivery.",
        fontsize=9.5,
        fontname=fr,
    )
    p.insert_textbox(
        fitz.Rect(318, 498, 558, 590),
        "Users can inspect the auto-generated .regions.json file and annotated debug overlay PNG to verify which "
        "regions remain editable text boxes (green) versus protected vector figures and equations (red).",
        fontsize=9.5,
        fontname=fr,
    )
    p.insert_text((318, 610), "REFERENCES", fontsize=10, fontname=fb)
    p.insert_textbox(
        fitz.Rect(318, 618, 558, 744),
        '[1] IEEE Author Center, "IEEEtran LaTeX Class Specification," 2026.\n'
        '[2] Elsevier, "CAS Double-Column (cas-dc) Author Guide," 2026.\n'
        '[3] ACM, "acmart sigconf Primary Article Template," 2026.\n'
        '[4] APS, "REVTeX 4.2 Author Guide for Physical Review," 2026.',
        fontsize=8.5,
        fontname=fr,
    )

    doc.save(pdf_path)
    doc.close()


def main() -> None:
    pdf_path = ROOT / "examples" / "ieee_two_column_demo.pdf"
    assets_dir = ROOT / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    create_ieee_demo_pdf(pdf_path)

    with tempfile.TemporaryDirectory(prefix="p2w-demo-") as td:
        tdp = Path(td)
        docx_out = tdp / "ieee_two_column_demo.docx"
        overlay_dir = tdp / "overlays"
        rep = reconstruct_fixed_layout(pdf_path, docx_out, profile="auto", dpi=288, debug_overlay_dir=overlay_dir)
        print("RECONSTRUCT:", rep["profile"], "editable_lines=", rep["total_editable_lines"], "protected=", rep["total_protected_regions"])
        shutil.copy2(overlay_dir / "page_001_overlay.png", assets_dir / "qa-region-detection.png")

        ren_pdf = tdp / "word_rendered.pdf"
        ren = render_docx_to_pdf(docx_out, ren_pdf, engine="auto", force=True)
        print("RENDERED:", ren)
        cmp = compare_pdfs(pdf_path, ren_pdf, assets_dir / "before-after-comparison.png", page=1, dpi=150)
        print("COMPARED:", cmp)


if __name__ == "__main__":
    main()
