"""Comprehensive test suite for pdf-to-word-layout (academic two-column & journal templates)."""
from __future__ import annotations

from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

import pymupdf as fitz

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from font_resolver import FontResolver, is_math_line, normalize_ligatures
from fixed_layout import parse_page_selection, reconstruct_fixed_layout
from journal_profiles import JOURNAL_PROFILES, detect_page_columns, inspect_pdf
from render_word import compare_pdfs


def build_synthetic_ieee_two_column_pdf(dest: Path, include_landscape_p2: bool = True) -> Path:
    """Create a realistic IEEE-style two-column academic PDF with math, vector chart, and optional landscape page."""
    doc = fitz.open()

    # Page 1: US Letter (612 x 792 pt), IEEE-style full-width title + 2-column body + equation + vector plot
    p1 = doc.new_page(width=612, height=792)
    # Header
    p1.insert_text((54, 38), "IEEE TRANSACTIONS ON DOCUMENT ENGINEERING, VOL. 42, NO. 1, 2026", fontsize=7.5, fontname="tiro", color=(0.35, 0.35, 0.35))
    # Full-width Title & Author
    p1.insert_text((72, 76), "High-Fidelity Layout Reconstruction for Two-Column Scientific PDFs", fontsize=15.5, fontname="tibo")
    p1.insert_text((214, 96), "Alice Zhang, Member, IEEE, and Bob Chen", fontsize=10, fontname="tiit")
    # Abstract spanning full width
    p1.insert_textbox(
        fitz.Rect(54, 112, 558, 160),
        "Abstract—Converting two-column LaTeX manuscripts into editable Word documents routinely fails due to column interleaving, broken ligatures (first, flow), and corrupted mathematical glyphs. Index Terms—PDF to DOCX, IEEEtran, layout preservation.",
        fontsize=9,
        fontname="tiro",
    )
    p1.draw_line((54, 166), (558, 166), color=(0.2, 0.2, 0.2), width=0.8)

    # Column 1 (left: x=54..294) & Column 2 (right: x=318..558) -> gutter = 24 pt
    left_paras = [
        ("I. INTRODUCTION", "tibo", 10.5, 186),
        ("Modern scientific publishing relies heavily on two-column LaTeX classes such as IEEEtran, Elsevier cas-dc, ACM acmart, and APS REVTeX.", "tiro", 9.5, 202),
        ("Rule-based converters frequently merge lines horizontally across the center gutter when figures or footnotes disrupt text flow.", "tiro", 9.5, 250),
        ("II. MATHEMATICAL FORMULATION", "tibo", 10.5, 314),
        ("Given a page occupancy density h(x), the column separation score is evaluated across the central search band as follows:", "tiro", 9.5, 330),
    ]
    for text, fn, fs, y in left_paras:
        if fs > 10:
            p1.insert_text((54, y), text, fontsize=fs, fontname=fn)
        else:
            p1.insert_textbox(fitz.Rect(54, y, 294, y + 48), text, fontsize=fs, fontname=fn)

    # Simulated displayed math equation + equation number in Column 1
    p1.insert_text((74, 396), "L(x) = ∑ α_i · ∂f / ∂x_i + √(σ² + ε)", fontsize=10, fontname="helv")
    p1.insert_text((274, 396), "(1)", fontsize=9.5, fontname="tiro")

    # More prose below equation in Column 1
    p1.insert_textbox(
        fitz.Rect(54, 418, 294, 520),
        "where α_i denotes the column weight and ε ensures numerical stability. All prose paragraphs remain natively editable in Word while equations stay lossless.",
        fontsize=9.5,
        fontname="tiro",
    )
    p1.insert_textbox(
        fitz.Rect(54, 525, 294, 650),
        "Our hybrid architecture preserves exact reading order from top full-width blocks to Column 1 and then Column 2, preventing horizontal scrambling during collaborative editing.",
        fontsize=9.5,
        fontname="tiro",
    )

    # Column 2 (right: x=318..558): Vector chart + caption + body prose
    # Draw a crisp multi-primitive vector bar/line plot (x=324..552, y=184..316)
    shape = p1.new_shape()
    shape.draw_rect(fitz.Rect(324, 184, 552, 316))
    shape.finish(color=(0.15, 0.25, 0.45), fill=(0.97, 0.98, 1.0), width=1.0)
    # Axes
    shape.draw_line((352, 296), (536, 296))
    shape.finish(color=(0.1, 0.1, 0.1), width=1.0)
    shape.draw_line((352, 200), (352, 296))
    shape.finish(color=(0.1, 0.1, 0.1), width=1.0)
    # 4 bars
    bars = [(372, 252, (0.65, 0.72, 0.82)), (412, 232, (0.45, 0.60, 0.82)), (452, 218, (0.20, 0.48, 0.78)), (492, 206, (0.10, 0.56, 0.36))]
    for bx, by, col in bars:
        shape.draw_rect(fitz.Rect(bx, by, bx + 24, 296))
        shape.finish(color=(0.1, 0.1, 0.1), fill=col, width=0.6)
    shape.commit()
    p1.insert_text((362, 198), "Layout Fidelity by Method (%)", fontsize=8.5, fontname="hebo", color=(0.12, 0.20, 0.36))

    p1.insert_textbox(
        fitz.Rect(318, 322, 558, 354),
        "Fig. 1. Benchmark layout fidelity across two-column academic LaTeX templates (IEEE, Elsevier, ACM, and REVTeX).",
        fontsize=8.5,
        fontname="tiit",
    )
    p1.insert_text((318, 372), "III. EXPERIMENTAL EVALUATION", fontsize=10.5, fontname="tibo")
    p1.insert_textbox(
        fitz.Rect(318, 386, 558, 496),
        "We evaluate ten journal classes covering IEEEtran, Elsevier cas-dc, Springer Nature sn-jnl, ACM acmart, CVPR, ICML, ACL, MDPI, and CTeX Chinese journals.",
        fontsize=9.5,
        fontname="tiro",
    )
    p1.insert_textbox(
        fitz.Rect(318, 502, 558, 636),
        "Visual verification re-renders every DOCX page via Microsoft Word or LibreOffice headless and reports exact page-count parity and pixel-level layout fidelity.",
        fontsize=9.5,
        fontname="tiro",
    )

    # Optional Page 2: Landscape page (792 x 612 pt) to test mixed page sizes!
    if include_landscape_p2:
        p2 = doc.new_page(width=792, height=612)
        p2.insert_text((54, 64), "Appendix A: Landscape Wide Benchmark Summary", fontsize=14, fontname="tibo")
        p2.insert_textbox(
            fitz.Rect(54, 96, 738, 180),
            "This landscape page verifies that mixed portrait and landscape page dimensions create dedicated Word sections without clipping or crashing.",
            fontsize=10.5,
            fontname="tiro",
        )

    doc.save(dest)
    doc.close()
    return dest


class PdfToWordLayoutTests(unittest.TestCase):
    def test_journal_profiles_registry_complete(self) -> None:
        expected = {"ieee", "elsevier", "springer", "acm", "revtex", "cvpr", "icml", "acl", "mdpi", "ctex", "generic"}
        self.assertTrue(expected.issubset(JOURNAL_PROFILES.keys()))

    def test_latex_font_resolution_and_ligatures(self) -> None:
        resolver = FontResolver()
        r_ieee = resolver.resolve("ABCDEF+NimbusRomNo9L-Regu", 0, "Introduction")
        self.assertEqual(r_ieee.word_family, "Times New Roman")
        r_acm = resolver.resolve("XYZQWE+LinLibertineTB", 16, "Abstract")
        self.assertEqual(r_acm.word_family, "Georgia")
        self.assertTrue(r_acm.bold)
        r_cjk = resolver.resolve("FandolSong-Regular", 0, "双栏学术论文排版")
        self.assertEqual(r_cjk.east_asia_family, "SimSun")
        self.assertEqual(normalize_ligatures("ﬁrst ﬂow ﬀ ﬃ"), "first flow ff ffi")

    def test_math_line_detection(self) -> None:
        math_ln = {"spans": [{"font": "ABCDE+CMMI10", "text": "x"}], "bbox": (0, 0, 10, 10)}
        self.assertTrue(is_math_line(math_ln, 612))
        eq_num = {"spans": [{"font": "Times-Roman", "text": "(12)"}], "bbox": (270, 100, 290, 112)}
        self.assertTrue(is_math_line(eq_num, 612))
        prose_ln = {"spans": [{"font": "Times-Roman", "text": "Normal scientific prose paragraph."}], "bbox": (54, 100, 290, 112)}
        self.assertFalse(is_math_line(prose_ln, 612))

    def test_page_range_parsing(self) -> None:
        self.assertEqual(parse_page_selection("1-3,5", 6), [0, 1, 2, 4])
        with self.assertRaises(ValueError):
            parse_page_selection("0-2", 5)

    def test_inspect_and_fixed_layout_two_column_end_to_end(self) -> None:
        with tempfile.TemporaryDirectory(prefix="p2w-test-") as td:
            root = Path(td)
            pdf_path = build_synthetic_ieee_two_column_pdf(root / "ieee_sample.pdf", include_landscape_p2=True)
            info = inspect_pdf(pdf_path)

            self.assertEqual(info["pages"], 2)
            self.assertTrue(info["mixed_page_sizes"])
            self.assertTrue(info["is_two_column"])
            self.assertEqual(info["detected_profile"], "ieee")
            self.assertEqual(info["recommended_mode"], "fixed")
            self.assertEqual(info["page_details"][0]["columns"], 2)
            self.assertGreater(info["page_details"][0]["gutter_width_pt"], 12.0)

            out_docx = root / "ieee_sample.docx"
            overlay_dir = root / "overlays"
            report = reconstruct_fixed_layout(
                pdf_path,
                out_docx,
                profile="auto",
                dpi=144,
                debug_overlay_dir=overlay_dir,
            )
            self.assertTrue(out_docx.is_file())
            self.assertTrue(out_docx.with_suffix(".conversion.json").is_file())
            self.assertTrue(out_docx.with_suffix(".regions.json").is_file())
            self.assertTrue((overlay_dir / "page_001_overlay.png").is_file())
            self.assertEqual(report["profile"], "ieee")
            self.assertEqual(report["pages_converted"], 2)
            self.assertGreater(report["total_editable_lines"], 18)
            self.assertGreater(report["pages"][0]["protected_regions"], 0)
            self.assertGreater(report["pages"][0]["protected_math_lines"], 0)

            # Verify ligatures were normalized and text exists inside DOCX XML
            with zipfile.ZipFile(out_docx) as zf:
                xml = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("first", xml)
            self.assertIn("flow", xml)
            self.assertIn("IEEEtran", xml)
            self.assertIn("Landscape Wide Benchmark Summary", xml)

            # Overwrite guard must refuse without --force
            with self.assertRaises(FileExistsError):
                reconstruct_fixed_layout(pdf_path, out_docx)

            # Self-comparison visual QA helper produces valid PNG at ~100% fidelity
            cmp_png = root / "cmp.png"
            cmp = compare_pdfs(pdf_path, pdf_path, cmp_png, page=1, dpi=96)
            self.assertTrue(cmp_png.is_file())
            self.assertTrue(cmp["page_count_match"])
            self.assertGreaterEqual(cmp["pixel_fidelity_percent"], 99.9)

    def test_flowing_convert_single_column_pdf(self) -> None:
        from convert import convert_flowing

        with tempfile.TemporaryDirectory(prefix="p2w-flow-") as td:
            root = Path(td)
            pdf_path = root / "single.pdf"
            doc = fitz.open()
            p = doc.new_page(width=595, height=842)
            p.insert_text((72, 90), "Single-Column Technical Note", fontsize=16, fontname="hebo")
            p.insert_textbox(
                fitz.Rect(72, 120, 523, 300),
                "This clean single-column note tests flowing pdf2docx conversion with in-memory whitespace span preservation.",
                fontsize=11,
                fontname="helv",
            )
            doc.save(pdf_path)
            doc.close()

            info = inspect_pdf(pdf_path)
            self.assertEqual(info["recommended_mode"], "convert")
            out_docx = root / "single.docx"
            res = convert_flowing(pdf_path, out_docx)
            self.assertTrue(out_docx.is_file())
            self.assertEqual(res["mode"], "flowing_pdf2docx")
            self.assertEqual(res["pages_converted"], 1)


if __name__ == "__main__":
    unittest.main()
