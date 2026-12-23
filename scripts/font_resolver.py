"""Cross-platform PDF/LaTeX font mapping, ligature normalization, and math-line detection."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import os
import re
import sys
import pymupdf as fitz

from journal_profiles import MATH_FONT_RE, strip_subset_prefix


@dataclass(frozen=True)
class ResolvedFont:
    word_family: str
    east_asia_family: str
    bold: bool
    italic: bool
    baseline_ratio: float
    metrics_font: fitz.Font


LIGATURE_MAP = str.maketrans({
    "\ufb00": "ff",
    "\ufb01": "fi",
    "\ufb02": "fl",
    "\ufb03": "ffi",
    "\ufb04": "ffl",
    "\ufb05": "st",
    "\ufb06": "st",
    "\u00a0": " ",
})

MATH_UNICODE_RE = re.compile(
    r"[\u2200-\u22FF\u2A00-\u2AFF\u27C0-\u27EF\u2100-\u214F\u0391-\u03C9"
    r"\u00B1\u00D7\u00F7\u2020\u2021\u2032\u2033\u2190-\u21FF]"
)
EQ_NUMBER_RE = re.compile(r"^\s*\(\s*\d+(?:\.\d+|[a-z])?\s*\)\s*$")
CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]")

# Canonical LaTeX / Publisher / System font family table -> (Word family, EastAsia family, Base14 fallback prefix, baseline ratio)
FONT_FAMILY_RULES: list[tuple[re.Pattern[str], str, str, str, float]] = [
    # Times & LaTeX Times clones (IEEE, Elsevier, Springer, CVPR, ICML, ACL)
    (re.compile(r"nimbusrom|texgyretermes|newtx|times|ptmr|ptmb|ptmri|stix(?:general|two)?text|advot|charter|gulliver", re.I),
     "Times New Roman", "SimSun", "times", 0.78),
    # Computer Modern / Latin Modern prose (REVTeX, Elsevier, arXiv)
    (re.compile(r"^(?:cmr|cmbx|cmti|cmsl|cmss|cmtt|lmroman|lmsans|ecrm|ecbx|ecti|sfrm|sfbx|sfti)", re.I),
     "Times New Roman", "SimSun", "times", 0.78),
    # Linux Libertine / Libertinus (ACM acmart)
    (re.compile(r"linlibertin|libertinus|minion|garamond|georgia", re.I),
     "Georgia", "SimSun", "times", 0.79),
    # Palatino / Pagella (MDPI, mathpazo)
    (re.compile(r"urwpalladio|palatino|texgyrepagella|fplm|ppl", re.I),
     "Palatino Linotype", "SimSun", "times", 0.78),
    # Calibri / Cambria
    (re.compile(r"calibri", re.I), "Calibri", "Microsoft YaHei", "helv", 0.80),
    (re.compile(r"cambria(?!.*math)", re.I), "Cambria", "SimSun", "times", 0.79),
    # Sans-serif (Helvetica, Arial, NimbusSanL, Biolinum, Myriad, Inter, Segoe)
    (re.compile(r"arial|helvet|nimbussan|texgyreheros|linbiolinum|myriad|segoe|inter|roboto|liberation\s*sans|dejavu\s*sans|noto\s*sans|phvr|phvb", re.I),
     "Arial", "Microsoft YaHei", "helv", 0.79),
    # Monospace (Courier, Consolas, Inconsolata, CMTT, LMMono)
    (re.compile(r"courier|consola|inconsolata|nimbusmono|texgyrecursor|lmmono|cmtt|dejavu\s*sans\s*mono|pcrr", re.I),
     "Consolas", "SimSun", "cour", 0.79),
    # Chinese academic fonts (CTeX, Fandol, Founder/FZ, Windows CJK)
    (re.compile(r"fandolsong|simsun|nsimsun|songti|fzshu|fzxbs|stsong|noto\s*serif\s*cjk", re.I),
     "Times New Roman", "SimSun", "cjk", 0.84),
    (re.compile(r"fandolhei|simhei|heiti|yahei|msyh|pingfang|fzh|stheiti|noto\s*sans\s*cjk", re.I),
     "Arial", "Microsoft YaHei", "cjk", 0.84),
    (re.compile(r"fandolkai|kaiti|stkaiti|fzkai", re.I),
     "Times New Roman", "KaiTi", "cjk", 0.84),
    (re.compile(r"fandolfang|fangsong|stfangsong|fzfang", re.I),
     "Times New Roman", "FangSong", "cjk", 0.84),
]

# Candidate system TTF/TTC files for precise width calculation when present on host OS
SYSTEM_FONT_CANDIDATES: dict[tuple[str, bool, bool], tuple[str, ...]] = {
    ("Calibri", False, False): ("calibri.ttf",),
    ("Calibri", True, False): ("calibrib.ttf",),
    ("Calibri", False, True): ("calibrii.ttf",),
    ("Calibri", True, True): ("calibriz.ttf",),
    ("Times New Roman", False, False): ("times.ttf", "Times New Roman.ttf", "LiberationSerif-Regular.ttf", "NimbusRoman-Regular.otf"),
    ("Times New Roman", True, False): ("timesbd.ttf", "Times New Roman Bold.ttf", "LiberationSerif-Bold.ttf"),
    ("Times New Roman", False, True): ("timesi.ttf", "Times New Roman Italic.ttf", "LiberationSerif-Italic.ttf"),
    ("Times New Roman", True, True): ("timesbi.ttf", "Times New Roman Bold Italic.ttf", "LiberationSerif-BoldItalic.ttf"),
    ("Arial", False, False): ("arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"),
    ("Arial", True, False): ("arialbd.ttf", "Arial Bold.ttf", "LiberationSans-Bold.ttf"),
    ("Arial", False, True): ("ariali.ttf", "Arial Italic.ttf", "LiberationSans-Italic.ttf"),
    ("Arial", True, True): ("arialbi.ttf", "Arial Bold Italic.ttf", "LiberationSans-BoldItalic.ttf"),
    ("Georgia", False, False): ("georgia.ttf", "Georgia.ttf"),
    ("Georgia", True, False): ("georgiab.ttf", "Georgia Bold.ttf"),
    ("Georgia", False, True): ("georgiai.ttf", "Georgia Italic.ttf"),
    ("Georgia", True, True): ("georgiaz.ttf", "Georgia Bold Italic.ttf"),
    ("Palatino Linotype", False, False): ("pala.ttf", "Palatino.ttc"),
    ("Palatino Linotype", True, False): ("palab.ttf",),
    ("Palatino Linotype", False, True): ("palai.ttf",),
    ("Palatino Linotype", True, True): ("palabi.ttf",),
    ("Cambria", False, False): ("cambria.ttc",),
    ("Cambria", True, False): ("cambriab.ttf",),
    ("Cambria", False, True): ("cambriai.ttf",),
    ("Cambria", True, True): ("cambriaz.ttf",),
    ("Consolas", False, False): ("consola.ttf", "DejaVuSansMono.ttf"),
    ("Consolas", True, False): ("consolab.ttf",),
    ("Consolas", False, True): ("consolai.ttf",),
    ("Consolas", True, True): ("consolaz.ttf",),
    ("SimSun", False, False): ("simsun.ttc", "NotoSerifCJK-Regular.ttc"),
    ("Microsoft YaHei", False, False): ("msyh.ttc", "NotoSansCJK-Regular.ttc"),
    ("SimHei", False, False): ("simhei.ttf",),
    ("KaiTi", False, False): ("simkai.ttf",),
    ("FangSong", False, False): ("simfang.ttf",),
}


def _system_font_dirs() -> list[Path]:
    dirs: list[Path] = []
    if sys.platform == "win32":
        win = Path(os.environ.get("WINDIR", r"C:\Windows"))
        dirs.append(win / "Fonts")
        local_fonts = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"
        if local_fonts.is_dir():
            dirs.append(local_fonts)
    elif sys.platform == "darwin":
        dirs.extend([Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts"])
    else:
        dirs.extend([Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".local/share/fonts"])
    return [d for d in dirs if d.is_dir()]


class FontResolver:
    """Resolve arbitrary PDF/LaTeX font names to portable Word families and PyMuPDF metrics fonts."""

    def __init__(self) -> None:
        self._font_index: dict[str, Path] = {}
        for root in _system_font_dirs():
            try:
                for p in root.rglob("*"):
                    if p.is_file() and p.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                        self._font_index.setdefault(p.name.lower(), p)
            except OSError:
                continue
        self._cache: dict[tuple[str, int, bool], ResolvedFont] = {}
        self._base14_cache: dict[str, fitz.Font] = {}

    def _base14(self, group: str, bold: bool, italic: bool) -> fitz.Font:
        if group == "cjk":
            key = "china-ss"
        elif group == "times":
            key = "tibi" if (bold and italic) else "tibo" if bold else "tiit" if italic else "tiro"
        elif group == "cour":
            key = "cobi" if (bold and italic) else "cobo" if bold else "coit" if italic else "cour"
        else:
            key = "hebi" if (bold and italic) else "hebo" if bold else "heit" if italic else "helv"
        if key not in self._base14_cache:
            try:
                self._base14_cache[key] = fitz.Font(key)
            except Exception:
                self._base14_cache[key] = fitz.Font("helv")
        return self._base14_cache[key]

    def _load_metrics_font(self, family: str, bold: bool, italic: bool, fallback_group: str) -> fitz.Font:
        for key in [(family, bold, italic), (family, False, False)]:
            for fname in SYSTEM_FONT_CANDIDATES.get(key, ()):
                path = self._font_index.get(fname.lower())
                if path is not None:
                    try:
                        return fitz.Font(fontfile=str(path))
                    except Exception:
                        continue
        return self._base14(fallback_group, bold, italic)

    def resolve(self, pdf_font: str, flags: int = 0, text: str = "") -> ResolvedFont:
        clean = strip_subset_prefix(pdf_font or "")
        has_cjk = bool(CJK_RE.search(text or ""))
        cache_key = (clean, flags & 0x12, has_cjk)
        if cache_key in self._cache:
            return self._cache[cache_key]

        # PDF flags bit 1 (2) = italic, bit 4 (16) = bold
        italic = bool(flags & 2) or bool(re.search(r"italic|oblique|slant|(?:^|[-_])(?:ti|it|sl|mi)\d*$|cmti|cmsl|ptmri|ptmbi", clean, re.I))
        bold = bool(flags & 16) or bool(re.search(r"bold|demi|heavy|black|(?:^|[-_])(?:bx|bd|b)\d*$|cmbx|ptmb|phvb", clean, re.I))

        word_family = "Times New Roman"
        east_asia = "SimSun"
        group = "times"
        baseline = 0.79

        for pat, wf, ea, grp, br in FONT_FAMILY_RULES:
            if pat.search(clean):
                word_family, east_asia, group, baseline = wf, ea, grp, br
                break

        if has_cjk and group != "cjk":
            # Measure with CJK metrics font when line contains Chinese/Japanese/Korean characters
            metrics = self._load_metrics_font(east_asia, False, False, "cjk")
            baseline = 0.84
        else:
            metrics = self._load_metrics_font(word_family, bold, italic, group)

        resolved = ResolvedFont(
            word_family=word_family,
            east_asia_family=east_asia,
            bold=bold,
            italic=italic,
            baseline_ratio=baseline,
            metrics_font=metrics,
        )
        self._cache[cache_key] = resolved
        return resolved


def normalize_ligatures(text: str) -> str:
    return text.translate(LIGATURE_MAP)


def is_math_span(span: dict) -> bool:
    """Return True if a PyMuPDF text span belongs to a math/symbol font or PUA glyph."""
    clean = strip_subset_prefix(span.get("font", ""))
    if MATH_FONT_RE.search(clean):
        return True
    txt = span.get("text", "")
    if not txt.strip():
        return False
    # Private-Use Area characters from legacy Type-1 math encodings
    if any(0xE000 <= ord(ch) <= 0xF8FF for ch in txt):
        return True
    return False


def is_math_line(line: dict, page_width: float) -> bool:
    """Return True if a line should stay protected in the vector/image background as an equation."""
    spans = line.get("spans", [])
    if not spans:
        return False
    if any(is_math_span(s) for s in spans):
        return True

    full = "".join(s.get("text", "") for s in spans).strip()
    if not full:
        return False

    # Standalone displayed equation number such as "(1)" or "(2.4)" near a column right margin
    if EQ_NUMBER_RE.match(full):
        return True

    non_space = re.sub(r"\s+", "", full)
    if not non_space:
        return False
    math_chars = len(MATH_UNICODE_RE.findall(non_space))
    # High density of mathematical operators/Greek letters or equation-like equals with operators
    if math_chars >= 2 and (math_chars / len(non_space)) >= 0.14:
        return True
    if "=" in non_space and math_chars >= 1 and len(non_space) <= 45:
        return True
    return False
