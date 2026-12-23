"""Two-column aware hybrid PDF-to-DOCX reconstruction: editable prose + crisp vector/math protection."""
from __future__ import annotations

import argparse
from copy import deepcopy
from io import BytesIO
import json
from pathlib import Path
import sys
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree
import pymupdf as fitz

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from font_resolver import FontResolver, is_math_line, normalize_ligatures
from journal_profiles import JOURNAL_PROFILES, detect_page_columns, inspect_pdf

VML_NS = "urn:schemas-microsoft-com:vml"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def parse_page_selection(spec: str | None, total_pages: int) -> list[int]:
    """Parse 1-based page ranges like '1-3,5' into sorted 0-based indices."""
    if not spec:
        return list(range(total_pages))
    selected: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            lo_s, hi_s = part.split("-", 1)
            lo = int(lo_s) if lo_s.strip() else 1
            hi = int(hi_s) if hi_s.strip() else total_pages
            if lo < 1 or hi > total_pages or lo > hi:
                raise ValueError(f"Invalid page range {part!r} for {total_pages}-page PDF")
            selected.update(range(lo - 1, hi))
        else:
            p = int(part)
            if p < 1 or p > total_pages:
                raise ValueError(f"Page {p} out of range 1..{total_pages}")
            selected.add(p - 1)
    if not selected:
        raise ValueError("Empty page selection")
    return sorted(selected)


def _merge_rects(rects: list[fitz.Rect], pad: float = 4.0) -> list[fitz.Rect]:
    """Cluster nearby or overlapping rectangles into clean protected regions."""
    if not rects:
        return []
    boxes = [fitz.Rect(r) for r in rects if r.width > 1 and r.height > 1]
    merged = True
    while merged:
        merged = False
        out: list[fitz.Rect] = []
        used = [False] * len(boxes)
        for i in range(len(boxes)):
            if used[i]:
                continue
            cur = fitz.Rect(boxes[i])
            used[i] = True
            for j in range(i + 1, len(boxes)):
                if used[j]:
                    continue
                expanded = fitz.Rect(cur.x0 - pad, cur.y0 - pad, cur.x1 + pad, cur.y1 + pad)
                if expanded.intersects(boxes[j]):
                    cur |= boxes[j]
                    used[j] = True
                    merged = True
            out.append(cur)
        boxes = out
    return boxes


def detect_protected_regions(
    page: fitz.Page,
    profile_id: str = "generic",
    page_index: int = 0,
    col_info: dict[str, Any] | None = None,
) -> list[list[float]]:
    """Automatically detect figures, vector charts, and displayed equations to protect."""
    pw, ph = float(page.rect.width), float(page.rect.height)
    page_area = pw * ph
    raw: list[fitz.Rect] = []

    # 1. Embedded raster images (figures, plots, logos)
    for info in page.get_image_info(xrefs=True):
        r = fitz.Rect(info["bbox"]) & page.rect
        if r.width >= 14 and r.height >= 14 and (r.get_area() < page_area * 0.92):
            raw.append(r)

    # 2. Vector drawings clustered into charts / diagrams / framed graphics
    # Filter out single thin decorative horizontal/vertical rules and full-page frames
    drawing_rects: list[fitz.Rect] = []
    for d in page.get_drawings():
        r = fitz.Rect(d["rect"]) & page.rect
        if r.is_empty:
            continue
        if r.width > pw * 0.94 and r.height > ph * 0.94:
            continue
        # Ignore isolated thin horizontal rules (header/footer/footnote rules)
        if r.height < 2.2 and r.width > 20:
            continue
        if r.width < 2.2 and r.height > 20:
            continue
        drawing_rects.append(r)

    clustered_drawings = _merge_rects(drawing_rects, pad=8.0)
    for r in clustered_drawings:
        # Count how many primitive drawings fall inside this cluster
        count = sum(1 for dr in drawing_rects if r.intersects(dr))
        if (r.width >= 55 and r.height >= 36 and count >= 4) or (r.width >= 90 and r.height >= 55 and count >= 2):
            # Avoid accidentally swallowing an entire page text box unless very dense vector art
            if r.get_area() < page_area * 0.72:
                raw.append(fitz.Rect(r.x0 - 2, r.y0 - 2, r.x1 + 2, r.y1 + 2) & page.rect)

    # 3. Displayed math / equation lines (keep math glyphs crisp in background)
    math_rects: list[fitz.Rect] = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            if is_math_line(line, pw):
                r = fitz.Rect(line["bbox"]) & page.rect
                if not r.is_empty:
                    math_rects.append(fitz.Rect(r.x0 - 2, r.y0 - 2, r.x1 + 2, r.y1 + 2) & page.rect)
    raw.extend(_merge_rects(math_rects, pad=6.0))

    # 4. Journal-specific layout chrome protection
    prof = JOURNAL_PROFILES.get(profile_id, JOURNAL_PROFILES["generic"])
    if prof.protect_bottom_left_copyright and page_index == 0:
        raw.append(fitz.Rect(0, ph * 0.80, pw * 0.50, ph))
    if prof.sidebar_left_pt > 0:
        raw.append(fitz.Rect(0, 0, min(prof.sidebar_left_pt, pw * 0.30), ph))

    merged = _merge_rects(raw, pad=4.0)
    return [[round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)] for r in merged]


def split_cross_gutter_line(line: dict[str, Any], col_info: dict[str, Any]) -> list[dict[str, Any]]:
    """Prevent accidental cross-column text merging when PyMuPDF groups left & right column spans."""
    if col_info.get("columns") != 2:
        return [line]
    gx0 = col_info["gutter_x0"]
    gx1 = col_info["gutter_x1"]
    gmid = col_info["gutter_mid"]
    spans = line.get("spans", [])
    if len(spans) < 2:
        return [line]

    # Check if there is a genuine gap across the detected column gutter between adjacent spans
    ordered = sorted(spans, key=lambda s: s["bbox"][0])
    left_spans = [s for s in ordered if (s["bbox"][0] + s["bbox"][2]) / 2.0 < gmid]
    right_spans = [s for s in ordered if (s["bbox"][0] + s["bbox"][2]) / 2.0 >= gmid]
    if not left_spans or not right_spans:
        return [line]

    max_left_x1 = max(s["bbox"][2] for s in left_spans)
    min_right_x0 = min(s["bbox"][0] for s in right_spans)
    gap = min_right_x0 - max_left_x1
    # Only split if the gap clearly spans the column gutter (not a normal full-width title/abstract line!)
    if gap >= max(8.0, col_info["gutter_width_pt"] * 0.70) and max_left_x1 <= gx1 + 4.0 and min_right_x0 >= gx0 - 4.0:
        def make_sub(sub_spans: list[dict[str, Any]]) -> dict[str, Any]:
            x0 = min(s["bbox"][0] for s in sub_spans)
            y0 = min(s["bbox"][1] for s in sub_spans)
            x1 = max(s["bbox"][2] for s in sub_spans)
            y1 = max(s["bbox"][3] for s in sub_spans)
            return {"bbox": (x0, y0, x1, y1), "dir": line.get("dir", (1.0, 0.0)), "spans": sub_spans}

        return [make_sub(left_spans), make_sub(right_spans)]
    return [line]


def sort_lines_academic_order(lines: list[dict[str, Any]], col_info: dict[str, Any], page_height: float) -> list[dict[str, Any]]:
    """Sort lines in true academic reading order: top full-width -> Col 1 -> Col 2 -> bottom full-width."""
    if col_info.get("columns") != 2:
        return sorted(lines, key=lambda ln: (round(ln["bbox"][1], 1), ln["bbox"][0]))

    gx0 = col_info["gutter_x0"]
    gx1 = col_info["gutter_x1"]
    top_spans: list[dict[str, Any]] = []
    left_col: list[dict[str, Any]] = []
    right_col: list[dict[str, Any]] = []
    bottom_spans: list[dict[str, Any]] = []

    # First identify column vertical range
    col_candidates = [ln for ln in lines if ln["bbox"][2] <= gx1 + 4.0 or ln["bbox"][0] >= gx0 - 4.0]
    col_mid_y = (
        sum((ln["bbox"][1] + ln["bbox"][3]) / 2.0 for ln in col_candidates) / len(col_candidates)
        if col_candidates
        else page_height * 0.5
    )

    for ln in lines:
        x0, y0, x1, y1 = ln["bbox"]
        if x1 <= gx1 + 4.0:
            left_col.append(ln)
        elif x0 >= gx0 - 4.0:
            right_col.append(ln)
        else:
            if (y0 + y1) / 2.0 <= col_mid_y:
                top_spans.append(ln)
            else:
                bottom_spans.append(ln)

    by_y = lambda ln: (round(ln["bbox"][1], 1), ln["bbox"][0])
    return sorted(top_spans, key=by_y) + sorted(left_col, key=by_y) + sorted(right_col, key=by_y) + sorted(bottom_spans, key=by_y)


def _rgb_hex(color_int: int) -> str | None:
    if color_int is None:
        return None
    val = int(color_int) & 0xFFFFFF
    if val == 0:
        return None
    return f"{val:06X}"


def _add_textbox(anchor, line: dict[str, Any], uid: int, resolver: FontResolver) -> int:
    spans = line["spans"]
    x0, y0, x1, y1 = line["bbox"]
    max_size = max(s["size"] for s in spans)
    first_text = normalize_ligatures(spans[0].get("text", ""))
    first_resolved = resolver.resolve(spans[0].get("font", ""), spans[0].get("flags", 0), first_text)
    baseline = spans[0]["origin"][1] if "origin" in spans[0] else (y0 + max_size * first_resolved.baseline_ratio)
    top = max(0.0, baseline - max_size * first_resolved.baseline_ratio)

    shape = etree.Element("{" + VML_NS + "}rect", nsmap={"v": VML_NS, "w": W_NS})
    shape.set("id", f"Text{uid}")
    shape.set("filled", "f")
    shape.set("stroked", "f")
    shape.set(
        "style",
        f"position:absolute;margin-left:{x0:.3f}pt;margin-top:{top:.3f}pt;"
        f"width:{max(8.0, x1 - x0 + 6.0):.3f}pt;height:{max_size + 6.0:.3f}pt;z-index:10;"
        f"mso-position-horizontal-relative:page;mso-position-vertical-relative:page",
    )
    tb = etree.SubElement(shape, "{" + VML_NS + "}textbox", inset="0,0,0,0", style="mso-fit-shape-to-text:f")
    tx = etree.SubElement(tb, "{" + W_NS + "}txbxContent")
    p = etree.SubElement(tx, "{" + W_NS + "}p")
    pp = etree.SubElement(p, "{" + W_NS + "}pPr")
    space = etree.SubElement(pp, "{" + W_NS + "}spacing")
    space.set(qn("w:before"), "0")
    space.set(qn("w:after"), "0")
    space.set(qn("w:line"), str(max(20, round(max_size * 20))))
    space.set(qn("w:lineRule"), "exact")

    chars_written = 0
    for s in spans:
        txt = normalize_ligatures(s.get("text", ""))
        if not txt:
            continue
        fs = max(4.0, float(s.get("size", max_size)))
        rf_info = resolver.resolve(s.get("font", ""), s.get("flags", 0), txt)

        r = etree.SubElement(p, "{" + W_NS + "}r")
        rp = etree.SubElement(r, "{" + W_NS + "}rPr")
        rf = etree.SubElement(rp, "{" + W_NS + "}rFonts")
        rf.set(qn("w:ascii"), rf_info.word_family)
        rf.set(qn("w:hAnsi"), rf_info.word_family)
        rf.set(qn("w:eastAsia"), rf_info.east_asia_family)
        rf.set(qn("w:cs"), rf_info.word_family)

        sz = etree.SubElement(rp, "{" + W_NS + "}sz")
        sz.set(qn("w:val"), str(round(fs * 2)))
        sz_cs = etree.SubElement(rp, "{" + W_NS + "}szCs")
        sz_cs.set(qn("w:val"), str(round(fs * 2)))

        if rf_info.italic:
            etree.SubElement(rp, "{" + W_NS + "}i")
        if rf_info.bold:
            etree.SubElement(rp, "{" + W_NS + "}b")

        hex_color = _rgb_hex(s.get("color"))
        if hex_color:
            col_el = etree.SubElement(rp, "{" + W_NS + "}color")
            col_el.set(qn("w:val"), hex_color)

        natural = rf_info.metrics_font.text_length(txt, fontsize=fs)
        target = max(0.0, float(s["bbox"][2] - s["bbox"][0]))
        if natural > 0 and len(txt) > 1:
            delta_twips = round((target - natural) / len(txt) * 20)
            # Clamp extreme tracking caused by approximate fallback metrics
            delta_twips = max(-18, min(24, delta_twips))
            if delta_twips != 0:
                sp = etree.SubElement(rp, "{" + W_NS + "}spacing")
                sp.set(qn("w:val"), str(delta_twips))

        t = etree.SubElement(r, "{" + W_NS + "}t")
        t.set(XML_SPACE, "preserve")
        t.text = txt
        chars_written += len(txt)

    pict = OxmlElement("w:pict")
    pict.append(shape)
    anchor.add_run()._r.append(pict)
    return chars_written


def _add_background(anchor, png: bytes, width: float, height: float) -> None:
    inline = anchor.add_run().add_picture(BytesIO(png), width=Pt(width), height=Pt(height))._inline
    a = OxmlElement("wp:anchor")
    for k, val in {
        "distT": "0",
        "distB": "0",
        "distL": "0",
        "distR": "0",
        "simplePos": "0",
        "relativeHeight": "0",
        "behindDoc": "1",
        "locked": "1",
        "layoutInCell": "1",
        "allowOverlap": "1",
    }.items():
        a.set(k, val)
    a.append(parse_xml('<wp:simplePos xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" x="0" y="0"/>'))
    for axis in ("H", "V"):
        el = OxmlElement("wp:position" + axis)
        el.set("relativeFrom", "page")
        off = OxmlElement("wp:posOffset")
        off.text = "0"
        el.append(off)
        a.append(el)
    a.append(deepcopy(inline.find(qn("wp:extent"))))
    a.append(OxmlElement("wp:wrapNone"))
    for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
        e = inline.find(qn(tag))
        if e is not None:
            a.append(deepcopy(e))
    inline.getparent().replace(inline, a)


def _configure_section(sec, width: float, height: float) -> None:
    sec.page_width = Pt(width)
    sec.page_height = Pt(height)
    sec.top_margin = sec.bottom_margin = sec.left_margin = sec.right_margin = Pt(0)
    sec.header_distance = sec.footer_distance = Pt(0)


def _save_debug_overlay(
    orig_page: fitz.Page,
    editable_lines: list[dict[str, Any]],
    protected_rects: list[fitz.Rect],
    col_info: dict[str, Any],
    dest_png: Path,
) -> None:
    """Render an annotated QA PNG: green = editable prose, red = protected regions, blue = column gutter."""
    doc_copy = fitz.open()
    doc_copy.insert_pdf(orig_page.parent, from_page=orig_page.number, to_page=orig_page.number)
    p = doc_copy[0]
    shape = p.new_shape()
    for ln in editable_lines:
        shape.draw_rect(fitz.Rect(ln["bbox"]))
        shape.finish(color=(0.08, 0.62, 0.30), fill=(0.08, 0.62, 0.30), fill_opacity=0.10, width=0.6)
    for r in protected_rects:
        shape.draw_rect(r)
        shape.finish(color=(0.85, 0.16, 0.16), fill=(0.85, 0.16, 0.16), fill_opacity=0.14, width=1.4)
    if col_info.get("columns") == 2 and col_info.get("gutter_mid"):
        gx = col_info["gutter_mid"]
        shape.draw_line(fitz.Point(gx, 0), fitz.Point(gx, p.rect.height))
        shape.finish(color=(0.10, 0.36, 0.85), width=1.6, dashes="[4 4] 0")
    shape.commit()
    dest_png.parent.mkdir(parents=True, exist_ok=True)
    p.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False).save(str(dest_png))
    doc_copy.close()


def reconstruct_fixed_layout(
    input_pdf: Path,
    output_docx: Path,
    *,
    regions_path: Path | None = None,
    auto_regions: bool | None = None,
    profile: str = "auto",
    dpi: int = 288,
    pages_spec: str | None = None,
    force: bool = False,
    debug_overlay_dir: Path | None = None,
) -> dict[str, Any]:
    """Reconstruct PDF into layout-faithful editable DOCX with two-column & equation awareness."""
    src = Path(input_pdf).resolve()
    out = Path(output_docx).resolve()
    if not src.is_file() or src.suffix.lower() != ".pdf":
        raise ValueError("Input must be an existing PDF")
    if out.suffix.lower() != ".docx":
        raise ValueError("Output must end with .docx")
    if out.exists() and not force:
        raise FileExistsError(f"Output already exists: {out} (pass --force to overwrite)")
    out.parent.mkdir(parents=True, exist_ok=True)

    inspection = inspect_pdf(src)
    resolved_profile = inspection["detected_profile"] if profile == "auto" else profile
    if resolved_profile not in JOURNAL_PROFILES:
        raise ValueError(f"Unknown journal profile {resolved_profile!r}. Available: {', '.join(sorted(JOURNAL_PROFILES))}")

    manual_regions: dict[int, list[list[float]]] = {}
    if regions_path is not None:
        manual_regions = {int(k): v for k, v in json.loads(Path(regions_path).read_text(encoding="utf-8")).items()}
    use_auto = (regions_path is None) if auto_regions is None else auto_regions

    pdf = fitz.open(src)
    resolver = FontResolver()
    doc = Document()
    doc.settings.element.append(OxmlElement("w:doNotAutoCompressPictures"))

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = Pt(10)

    selected_indices = parse_page_selection(pages_spec, len(pdf))
    scale = dpi / 72.0
    stats: list[dict[str, Any]] = []
    exported_regions: dict[str, list[list[float]]] = {}
    uid = 0
    prev_dims: tuple[float, float] | None = None

    try:
        for out_idx, page_idx in enumerate(selected_indices):
            page = pdf[page_idx]
            w, h = float(page.rect.width), float(page.rect.height)
            if out_idx == 0:
                _configure_section(doc.sections[0], w, h)
                anchor = doc.add_paragraph()
            elif prev_dims and (abs(prev_dims[0] - w) > 0.5 or abs(prev_dims[1] - h) > 0.5):
                sec = doc.add_section(WD_SECTION.NEW_PAGE)
                _configure_section(sec, w, h)
                anchor = doc.add_paragraph()
            else:
                anchor = doc.add_paragraph()
                anchor.paragraph_format.page_break_before = True
            prev_dims = (w, h)

            anchor.paragraph_format.space_after = Pt(0)
            anchor.paragraph_format.line_spacing = Pt(1)

            min_gutter = JOURNAL_PROFILES[resolved_profile].min_gutter_pt
            col_info = detect_page_columns(page, min_gutter_pt=min_gutter)

            raw_region_lists: list[list[float]] = list(manual_regions.get(page_idx, []))
            if use_auto:
                raw_region_lists.extend(detect_protected_regions(page, resolved_profile, page_idx, col_info))
            protected = _merge_rects([fitz.Rect(r) for r in raw_region_lists], pad=3.0)
            exported_regions[str(page_idx)] = [[round(r.x0, 2), round(r.y0, 2), round(r.x1, 2), round(r.y1, 2)] for r in protected]

            editable_lines: list[dict[str, Any]] = []
            protected_math_lines = 0
            for block in page.get_text("dict").get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    if line.get("dir") != (1.0, 0.0):
                        continue
                    for sub_line in split_cross_gutter_line(line, col_info):
                        rect = fitz.Rect(sub_line["bbox"])
                        if any(rect.intersects(r) for r in protected):
                            if is_math_line(sub_line, w):
                                protected_math_lines += 1
                            continue
                        if is_math_line(sub_line, w):
                            protected_math_lines += 1
                            continue
                        editable_lines.append(sub_line)

            editable_lines = sort_lines_academic_order(editable_lines, col_info, h)

            if debug_overlay_dir is not None:
                _save_debug_overlay(
                    page,
                    editable_lines,
                    protected,
                    col_info,
                    Path(debug_overlay_dir) / f"page_{page_idx + 1:03d}_overlay.png",
                )

            # Erase only reconstructed editable prose; all math, figures, charts, rules stay lossless in background
            for ln in editable_lines:
                r = fitz.Rect(ln["bbox"])
                shrink = fitz.Rect(r.x0 + 0.1, r.y0 + 0.1, max(r.x0 + 0.2, r.x1 - 0.1), max(r.y0 + 0.2, r.y1 - 0.1))
                page.add_redact_annot(shrink, fill=False)
            page.apply_redactions(images=0, graphics=0, text=0)

            bg_png = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False).tobytes("png")
            _add_background(anchor, bg_png, w, h)

            chars_count = 0
            for ln in editable_lines:
                uid += 1
                chars_count += _add_textbox(anchor, ln, uid, resolver)

            stats.append({
                "page": page_idx + 1,
                "width_pt": round(w, 1),
                "height_pt": round(h, 1),
                "columns": col_info["columns"],
                "gutter_width_pt": col_info["gutter_width_pt"],
                "protected_regions": len(protected),
                "protected_math_lines": protected_math_lines,
                "editable_lines": len(editable_lines),
                "editable_characters": chars_count,
            })

        doc.save(out)
    finally:
        pdf.close()

    report = {
        "mode": "fixed_layout",
        "input": str(src),
        "output": str(out),
        "profile": resolved_profile,
        "profile_name": JOURNAL_PROFILES[resolved_profile].name,
        "dpi": dpi,
        "auto_regions": use_auto,
        "pages_converted": len(stats),
        "total_editable_lines": sum(s["editable_lines"] for s in stats),
        "total_editable_characters": sum(s["editable_characters"] for s in stats),
        "total_protected_regions": sum(s["protected_regions"] for s in stats),
        "pages": stats,
    }
    out.with_suffix(".conversion.json").write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    if use_auto:
        out.with_suffix(".regions.json").write_text(json.dumps(exported_regions, indent=2), encoding="utf-8")
    return report


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Input PDF path")
    parser.add_argument("output", type=Path, help="New output DOCX path")
    parser.add_argument("--regions", type=Path, default=None, help="Optional JSON mapping 0-based page index to [x0,y0,x1,y1] protected boxes")
    parser.add_argument("--no-auto-regions", action="store_true", help="Disable automatic figure/equation protection")
    parser.add_argument(
        "--profile",
        default="auto",
        choices=["auto", *sorted(JOURNAL_PROFILES.keys())],
        help="Journal LaTeX template profile (default: auto)",
    )
    parser.add_argument("--dpi", type=int, default=288, help="Background figure/equation raster DPI (default: 288)")
    parser.add_argument("--pages", default=None, help="Optional 1-based page selection, e.g. '1-3,5'")
    parser.add_argument("--debug-overlay", type=Path, default=None, help="Optional directory to save annotated QA overlay PNGs")
    parser.add_argument("--force", action="store_true", help="Allow overwriting existing output DOCX")
    args = parser.parse_args(argv)

    auto_regions = False if args.no_auto_regions else (True if args.regions is None else None)
    report = reconstruct_fixed_layout(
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
    print(json.dumps(report, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
