"""Academic journal LaTeX template profiles and two-column layout analysis."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any
import pymupdf as fitz


@dataclass(frozen=True)
class JournalProfile:
    id: str
    name: str
    latex_classes: tuple[str, ...]
    expected_columns: int
    page_sizes: tuple[str, ...]  # 'letter', 'a4', 'elsevier5p'
    typical_fonts: tuple[str, ...]
    min_gutter_pt: float
    sidebar_left_pt: float = 0.0
    protect_bottom_left_copyright: bool = False
    notes: str = ""


JOURNAL_PROFILES: dict[str, JournalProfile] = {
    "ieee": JournalProfile(
        id="ieee",
        name="IEEE Transactions / Conference (IEEEtran)",
        latex_classes=("IEEEtran",),
        expected_columns=2,
        page_sizes=("letter", "a4"),
        typical_fonts=("nimbusromno9l", "times", "newtx", "texgyretermes", "ptmr"),
        min_gutter_pt=10.0,
        notes="US Letter two-column, 10pt Times body, 8pt captions ('Fig. 1.'), Roman section headers.",
    ),
    "elsevier": JournalProfile(
        id="elsevier",
        name="Elsevier (cas-dc / elsarticle 5p)",
        latex_classes=("cas-dc", "elsarticle"),
        expected_columns=2,
        page_sizes=("a4", "elsevier5p", "letter"),
        typical_fonts=("nimbusromno9l", "cmr", "lmroman", "times", "charter", "stix", "advot"),
        min_gutter_pt=10.0,
        notes="Double-column cas-dc or 5p layout with boxed abstract/highlights and running journal headers.",
    ),
    "springer": JournalProfile(
        id="springer",
        name="Springer Nature (sn-jnl / svjour3)",
        latex_classes=("sn-jnl", "svjour3"),
        expected_columns=2,
        page_sizes=("a4", "letter"),
        typical_fonts=("texgyretermes", "nimbusromno9l", "times", "cmr", "minion", "myriad"),
        min_gutter_pt=10.0,
        notes="Unified sn-jnl / iicol template; often uses shaded abstract boxes and Times/Termes text.",
    ),
    "acm": JournalProfile(
        id="acm",
        name="ACM Conference / Transactions (acmart sigconf)",
        latex_classes=("acmart",),
        expected_columns=2,
        page_sizes=("letter",),
        typical_fonts=("linlibertine", "libertinus", "linbiolinum", "inconsolata"),
        min_gutter_pt=12.0,
        protect_bottom_left_copyright=True,
        notes="US Letter two-column using Linux Libertine/Biolinum with page-1 bottom-left copyright strip.",
    ),
    "revtex": JournalProfile(
        id="revtex",
        name="APS / AIP Physics (REVTeX 4.2 reprint)",
        latex_classes=("revtex4-2", "revtex4-1"),
        expected_columns=2,
        page_sizes=("letter",),
        typical_fonts=("cmr", "lmroman", "nimbusromno9l", "times", "texgyretermes"),
        min_gutter_pt=10.0,
        notes="Dense inline/displayed equations (CMMI/CMSY/MSAM/MSBM) and occasional full-width widetext blocks.",
    ),
    "cvpr": JournalProfile(
        id="cvpr",
        name="CVPR / ICCV / ECCV",
        latex_classes=("cvpr", "iccv", "eccv"),
        expected_columns=2,
        page_sizes=("letter", "a4"),
        typical_fonts=("nimbusromno9l", "times", "texgyretermes", "ptmr", "cmr"),
        min_gutter_pt=14.0,
        notes="Two-column 10pt Times with full-width top teaser figures (figure*) and dense benchmark tables.",
    ),
    "icml": JournalProfile(
        id="icml",
        name="ICML",
        latex_classes=("icml",),
        expected_columns=2,
        page_sizes=("letter",),
        typical_fonts=("nimbusromno9l", "times", "texgyretermes", "cmr"),
        min_gutter_pt=14.0,
        notes="Two-column 6.75x9.0 in text block, 0.25 in (18 pt) gutter, frequent algorithm blocks.",
    ),
    "acl": JournalProfile(
        id="acl",
        name="ACL / EMNLP / NAACL",
        latex_classes=("acl", "emnlp", "naacl"),
        expected_columns=2,
        page_sizes=("a4", "letter"),
        typical_fonts=("nimbusromno9l", "times", "texgyretermes", "newtx"),
        min_gutter_pt=12.0,
        notes="A4 two-column 11pt Times; dense linguistic tables and example boxes.",
    ),
    "mdpi": JournalProfile(
        id="mdpi",
        name="MDPI Journals (mdpi.cls)",
        latex_classes=("mdpi",),
        expected_columns=1,
        page_sizes=("a4",),
        typical_fonts=("urwpalladiol", "palatino", "texgyrepagella", "fpl"),
        min_gutter_pt=12.0,
        sidebar_left_pt=125.0,
        notes="A4 with wide left metadata sidebar (~4.6 cm) and Palatino/Pagella main text column.",
    ),
    "ctex": JournalProfile(
        id="ctex",
        name="Chinese Academic Journals (CTeX / GB/T)",
        latex_classes=("ctexart", "ctexbook"),
        expected_columns=2,
        page_sizes=("a4",),
        typical_fonts=("fandolsong", "simsun", "nsimsun", "fangsong", "simhei", "kaiti", "fz", "microsoftyahei"),
        min_gutter_pt=10.0,
        notes="A4 two-column Chinese journals mixing SimSun/FandolSong/SimHei with Times New Roman.",
    ),
    "generic": JournalProfile(
        id="generic",
        name="Generic Academic / Technical PDF",
        latex_classes=(),
        expected_columns=1,
        page_sizes=("a4", "letter"),
        typical_fonts=(),
        min_gutter_pt=10.0,
        notes="General-purpose automatic column and font detection.",
    ),
}

MATH_FONT_RE = re.compile(
    r"(?:^|[\+\-_])(?:cmmi|cmsy|cmex|msam|msbm|euex|eufm|eurm|eusb|stmary|wasy|"
    r"txmi|txsy|txex|pxmi|pxsy|pxex|rtxmi|rtxr|zpsy|newtxmi|newtxsy|newtxex|"
    r"stix2?math|cambria\s*math|latinmodernmath|lmmath|xitsmath|asanamath|"
    r"symbol|mtextra|mathematica|euclid\s*math|mathdesign|fourier-?math)",
    re.IGNORECASE,
)


def strip_subset_prefix(font_name: str) -> str:
    """Remove 6-uppercase-letter PDF subset prefixes such as 'ABCDEF+NimbusRomNo9L-Regu'."""
    if "+" in font_name:
        prefix, rest = font_name.split("+", 1)
        if len(prefix) == 6 and prefix.isupper() and prefix.isalpha():
            return rest
    return font_name


def classify_page_size(width: float, height: float) -> str:
    w, h = sorted((width, height))
    if abs(w - 612) <= 10 and abs(h - 792) <= 10:
        return "letter"
    if abs(w - 595.3) <= 10 and abs(h - 841.9) <= 10:
        return "a4"
    if abs(w - 544) <= 18 and abs(h - 742) <= 22:
        return "elsevier5p"
    return f"custom({width:.0f}x{height:.0f}pt)"


def detect_page_columns(page: fitz.Page, min_gutter_pt: float = 8.0) -> dict[str, Any]:
    """Detect whether a page is single-column or two-column using X-projection density."""
    width = float(page.rect.width)
    height = float(page.rect.height)
    top_cut = height * 0.06
    bot_cut = height * 0.94

    # Gather body line bounding boxes
    lines: list[tuple[float, float, float, float]] = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            x0, y0, x1, y1 = line["bbox"]
            if y1 < top_cut or y0 > bot_cut:
                continue
            txt = "".join(s.get("text", "") for s in line.get("spans", [])).strip()
            if not txt:
                continue
            if x1 - x0 < 6:
                continue
            lines.append((x0, y0, x1, y1))

    if len(lines) < 6:
        return {
            "columns": 1,
            "gutter_x0": None,
            "gutter_x1": None,
            "gutter_mid": None,
            "gutter_width_pt": 0.0,
            "left_lines": 0,
            "right_lines": 0,
            "span_lines": len(lines),
            "confidence": 0.0,
        }

    # Build 1-pt occupancy histogram across horizontal bins using narrow lines (< 56% page width)
    nbins = max(1, int(round(width)))
    hist = [0] * nbins
    narrow_lines = [b for b in lines if (b[2] - b[0]) < width * 0.56]
    for x0, _, x1, _ in narrow_lines:
        lo = max(0, int(x0))
        hi = min(nbins, int(x1))
        for x in range(lo, hi):
            hist[x] += 1

    # Search central band [36%, 64%] of page width for the widest low-density gutter valley
    search_lo = int(width * 0.36)
    search_hi = int(width * 0.64)
    if not narrow_lines:
        return {
            "columns": 1,
            "gutter_x0": None,
            "gutter_x1": None,
            "gutter_mid": None,
            "gutter_width_pt": 0.0,
            "left_lines": 0,
            "right_lines": 0,
            "span_lines": len(lines),
            "confidence": 0.0,
        }

    peak_left = max(hist[int(width * 0.08):search_lo] or [0])
    peak_right = max(hist[search_hi:int(width * 0.92)] or [0])
    valley_thresh = max(1, int(min(peak_left, peak_right) * 0.12))

    best_run = (0, 0)
    run_start: int | None = None
    for x in range(search_lo, search_hi):
        if hist[x] <= valley_thresh:
            if run_start is None:
                run_start = x
        else:
            if run_start is not None:
                if (x - run_start) > (best_run[1] - best_run[0]):
                    best_run = (run_start, x)
                run_start = None
    if run_start is not None and (search_hi - run_start) > (best_run[1] - best_run[0]):
        best_run = (run_start, search_hi)

    gutter_w = float(best_run[1] - best_run[0])
    if gutter_w < min_gutter_pt or peak_left < 3 or peak_right < 3:
        return {
            "columns": 1,
            "gutter_x0": None,
            "gutter_x1": None,
            "gutter_mid": None,
            "gutter_width_pt": 0.0,
            "left_lines": 0,
            "right_lines": 0,
            "span_lines": len(lines),
            "confidence": 0.0,
        }

    gutter_x0 = float(best_run[0])
    gutter_x1 = float(best_run[1])
    gutter_mid = (gutter_x0 + gutter_x1) / 2.0

    left_n = sum(1 for x0, _, x1, _ in lines if x1 <= gutter_x1 + 3.0)
    right_n = sum(1 for x0, _, x1, _ in lines if x0 >= gutter_x0 - 3.0)
    span_n = len(lines) - left_n - right_n

    col_share = (left_n + right_n) / max(1, len(lines))
    balance = min(left_n, right_n) / max(1, max(left_n, right_n))
    is_two_col = left_n >= 4 and right_n >= 4 and col_share >= 0.45
    confidence = round(min(1.0, col_share * (0.65 + 0.35 * balance)), 3) if is_two_col else 0.0

    if not is_two_col:
        return {
            "columns": 1,
            "gutter_x0": None,
            "gutter_x1": None,
            "gutter_mid": None,
            "gutter_width_pt": 0.0,
            "left_lines": 0,
            "right_lines": 0,
            "span_lines": len(lines),
            "confidence": 0.0,
        }

    return {
        "columns": 2,
        "gutter_x0": round(gutter_x0, 2),
        "gutter_x1": round(gutter_x1, 2),
        "gutter_mid": round(gutter_mid, 2),
        "gutter_width_pt": round(gutter_w, 2),
        "left_lines": left_n,
        "right_lines": right_n,
        "span_lines": span_n,
        "confidence": confidence,
    }


def detect_journal_profile(
    page_sizes: list[str],
    fonts: set[str],
    first_page_text: str,
    two_col_pages: int,
    total_pages: int,
) -> tuple[str, list[str]]:
    """Heuristically identify the closest academic journal LaTeX template."""
    lower_fonts = {strip_subset_prefix(f).lower() for f in fonts}
    text = first_page_text or ""
    text_low = text.lower()
    clues: list[str] = []

    scores: dict[str, int] = {k: 0 for k in JOURNAL_PROFILES if k != "generic"}

    # Strong venue / textual signatures (weighted much higher in page-1 header/front-matter than body prose)
    header_low = text_low[:850]

    def boost(pid: str, pattern: str, clue: str, header_pts: int = 8, body_pts: int = 2) -> None:
        if re.search(pattern, header_low):
            scores[pid] += header_pts
            clues.append(clue)
        elif re.search(pattern, text_low):
            scores[pid] += body_pts

    boost("ieee", r"ieee\s+transactions|member,\s*ieee|index\s+terms\s*[—\-:]|\bieee\s+access\b|\bieee\b", "IEEE / Index Terms signature")
    boost("elsevier", r"elsevier|article\s+info|sciencedirect|journal\s+homepage:\s*www\.elsevier", "Elsevier / Article Info signature")
    boost("springer", r"springer\s+nature|nature\s+portfolio|\bsn\s+computer|\bsn\s+applied|springer-verlag", "Springer Nature signature")
    boost("acm", r"ccs\s+concepts|acm\s+reference\s+format|permission\s+to\s+make\s+digital|association\s+for\s+computing\s+machinery", "ACM CCS / copyright signature", header_pts=9)
    boost("revtex", r"physical\s+review|american\s+physical\s+society|doi:\s*10\.1103|revtex", "APS / Physical Review signature")
    boost("cvpr", r"\bcvpr\b|\biccv\b|\beccv\b|computer\s+vision\s+foundation", "CVPR / ICCV / ECCV signature")
    boost("icml", r"proceedings\s+of\s+the\s+.*international\s+conference\s+on\s+machine\s+learning|\bicml\b", "ICML proceedings signature")
    boost("acl", r"association\s+for\s+computational\s+linguistics|\bacl\b|\bemnlp\b|\bnaacl\b", "ACL / EMNLP signature")
    boost("mdpi", r"\bmdpi\b|academic\s+editor:|citation:.*mdpi|creativecommons\.org/licenses/by", "MDPI editorial header signature")
    if re.search(r"[\u4e00-\u9fff]{6,}", text) and any(
        k in f for f in lower_fonts for k in ("simsun", "fandol", "fangsong", "simhei", "kaiti", "fz", "yahei")
    ):
        scores["ctex"] += 7
        clues.append("Chinese academic typography (CTeX / SimSun / Fandol)")

    # Font & geometry signals
    for pid, prof in JOURNAL_PROFILES.items():
        if pid == "generic":
            continue
        if any(any(tf in f for tf in prof.typical_fonts) for f in lower_fonts):
            scores[pid] += 2
        if page_sizes and page_sizes[0] in prof.page_sizes:
            scores[pid] += 1
        if two_col_pages > 0 and prof.expected_columns == 2:
            scores[pid] += 1

    # Libertine strongly signals ACM
    if any("libertin" in f for f in lower_fonts):
        scores["acm"] += 4
        clues.append("Linux Libertine font family")
    # Palatino + A4 single column signals MDPI
    if any("palladio" in f or "palatino" in f or "pagella" in f for f in lower_fonts) and "a4" in page_sizes:
        scores["mdpi"] += 3
        clues.append("Palatino / Pagella A4 typography")

    best_id, best_score = max(scores.items(), key=lambda kv: kv[1])
    if best_score < 5:
        return "generic", clues
    return best_id, clues


def inspect_pdf(pdf_path: Path, max_sample_pages: int | None = None) -> dict[str, Any]:
    """Run full layout, font, journal-template, and convertibility diagnostics on a PDF."""
    src = Path(pdf_path).resolve()
    pdf = fitz.open(src)
    try:
        total_pages = len(pdf)
        if total_pages == 0:
            raise ValueError("Empty PDF")
        limit = min(total_pages, max_sample_pages) if max_sample_pages else total_pages

        page_sizes: list[str] = []
        unique_dims: set[tuple[int, int]] = set()
        all_fonts: set[str] = set()
        math_fonts: set[str] = set()
        pages_info: list[dict[str, Any]] = []
        total_chars = 0
        total_images = 0
        total_drawings = 0
        two_col_pages = 0

        for idx in range(limit):
            page = pdf[idx]
            w, h = float(page.rect.width), float(page.rect.height)
            ps = classify_page_size(w, h)
            page_sizes.append(ps)
            unique_dims.add((round(w), round(h)))

            txt = page.get_text("text") or ""
            chars = len(txt.strip())
            total_chars += chars

            imgs = page.get_image_info(xrefs=True)
            drawings = page.get_drawings()
            total_images += len(imgs)
            total_drawings += len(drawings)

            for block in page.get_text("dict").get("blocks", []):
                for line in block.get("lines", []):
                    for span in line.get("spans", []):
                        fn = span.get("font", "")
                        if fn:
                            clean = strip_subset_prefix(fn)
                            all_fonts.add(clean)
                            if MATH_FONT_RE.search(clean):
                                math_fonts.add(clean)

            col = detect_page_columns(page)
            if col["columns"] == 2:
                two_col_pages += 1

            pages_info.append({
                "page": idx + 1,
                "size": ps,
                "width_pt": round(w, 1),
                "height_pt": round(h, 1),
                "chars": chars,
                "images": len(imgs),
                "vector_drawings": len(drawings),
                **col,
            })

        first_text = (pdf[0].get_text("text") or "")[:4000]
        profile_id, clues = detect_journal_profile(page_sizes, all_fonts, first_text, two_col_pages, limit)
        avg_chars = total_chars / max(1, limit)
        is_scanned = avg_chars < 40 and total_images >= limit

        reasons: list[str] = []
        if is_scanned:
            recommended_mode = "ocr_required"
            reasons.append("PDF appears scanned/image-only (<40 extractable chars/page); run local OCR before Word conversion.")
        elif two_col_pages > 0 or math_fonts or total_drawings > limit * 40:
            recommended_mode = "fixed"
            if two_col_pages > 0:
                reasons.append(f"Two-column layout detected on {two_col_pages}/{limit} page(s); hybrid fixed-layout preserves exact column order without interleaving.")
            if math_fonts:
                reasons.append(f"LaTeX/scientific math fonts detected ({', '.join(sorted(math_fonts)[:5])}); hybrid mode protects equations at high DPI.")
            if total_drawings > limit * 40:
                reasons.append(f"Dense vector graphics detected ({total_drawings} drawing primitives); hybrid mode protects figures from vector explosion.")
        else:
            recommended_mode = "convert"
            reasons.append("Clean single-column text PDF without math-font glyphs; standard flowing pdf2docx mode gives maximum reflow editability.")

        return {
            "file": str(src),
            "pages": total_pages,
            "inspected_pages": limit,
            "mixed_page_sizes": len(unique_dims) > 1,
            "primary_page_size": page_sizes[0],
            "two_column_pages": two_col_pages,
            "is_two_column": two_col_pages > 0,
            "is_scanned_suspect": is_scanned,
            "avg_chars_per_page": round(avg_chars, 1),
            "fonts": sorted(all_fonts),
            "math_fonts": sorted(math_fonts),
            "detected_profile": profile_id,
            "detected_profile_name": JOURNAL_PROFILES[profile_id].name,
            "profile_clues": clues,
            "recommended_mode": recommended_mode,
            "reasons": reasons,
            "page_details": pages_info,
        }
    finally:
        pdf.close()
