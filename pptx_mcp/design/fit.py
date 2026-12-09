"""Text measurement with real font metrics (Pillow + local font files).

ROBUST mode (default): every measurement takes the WIDER of the theme font and a wide fallback (Arial /
Liberation Sans), and the TALLER line height. A slide that fits under those metrics also fits in PowerPoint,
Keynote, Google Slides, LibreOffice and mobile previewers that substitute fonts. Disable with
PPTX_MCP_ROBUST_FIT=0 (tighter fit, only safe where the theme font is installed)."""
from __future__ import annotations

import functools
import os
import sys
from pathlib import Path

try:
    from PIL import ImageFont
except ImportError:  # pragma: no cover
    ImageFont = None

MIN_LINE_HEIGHT = 1.2
WIDTH_SAFETY = 0.96      # keep 4% horizontal slack
FALLBACK_FAMILY = "arial"

_FILES = {
    # family: (regular candidates, bold candidates) in priority order
    "calibri": (["calibri.ttf", "Carlito-Regular.ttf"], ["calibrib.ttf", "Carlito-Bold.ttf"]),
    "segoe ui": (["segoeui.ttf"], ["segoeuib.ttf"]),
    "segoe ui semibold": (["seguisb.ttf"], ["seguisb.ttf"]),
    "arial": (["arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"],
              ["arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"]),
    "aptos": (["aptos.ttf"], ["aptos-bold.ttf"]),
    "verdana": (["verdana.ttf", "DejaVuSans.ttf"], ["verdanab.ttf", "DejaVuSans-Bold.ttf"]),
    "inter": (["Inter-Regular.ttf", "InterVariable.ttf"], ["Inter-Bold.ttf", "InterVariable.ttf"]),
    "georgia": (["georgia.ttf", "Gelasio-Regular.ttf"], ["georgiab.ttf", "Gelasio-Bold.ttf"]),
}

# Used when no font file can be found at all (average advance in em, line height)
_HEURISTIC = {"regular": 0.56, "bold": 0.60}


def robust() -> bool:
    return os.environ.get("PPTX_MCP_ROBUST_FIT", "1") != "0"


def _font_dirs() -> list[Path]:
    dirs = []
    extra = os.environ.get("PPTX_MCP_FONT_DIR")
    if extra:
        dirs.append(Path(extra))
    if sys.platform == "win32":
        dirs.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
        local = os.environ.get("LOCALAPPDATA")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    dirs += [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts",
             Path("/Library/Fonts"), Path.home() / "Library/Fonts", Path("/System/Library/Fonts")]
    return [d for d in dirs if d.exists()]


@functools.lru_cache(maxsize=1)
def _index() -> dict[str, Path]:
    idx: dict[str, Path] = {}
    for d in _font_dirs():
        for p in d.rglob("*"):
            if p.suffix.lower() in (".ttf", ".otf", ".ttc"):
                idx.setdefault(p.name.lower(), p)
    return idx


@functools.lru_cache(maxsize=64)
def _font_path(family: str, bold: bool) -> Path | None:
    cands = _FILES.get(family.lower())
    names = (cands[1] if bold else cands[0]) if cands else [f"{family}.ttf", f"{family.replace(' ', '')}.ttf"]
    idx = _index()
    for n in names:
        p = idx.get(n.lower())
        if p:
            return p
    return None


@functools.lru_cache(maxsize=256)
def _pil(family: str, bold: bool, size10: int):
    p = _font_path(family, bold)
    if p is None or ImageFont is None:
        return None
    try:
        return ImageFont.truetype(str(p), size10)
    except OSError:
        return None


@functools.lru_cache(maxsize=64)
def _line_ratio(family: str, bold: bool) -> float:
    """Line height / font size as PowerPoint computes it on Windows (usWinAscent + usWinDescent)."""
    p = _font_path(family, bold)
    if p is None:
        return 1.22
    try:
        from fontTools.ttLib import TTFont
        f = TTFont(str(p), fontNumber=0, lazy=True)
        upm = f["head"].unitsPerEm
        os2 = f["OS/2"]
        hhea = f["hhea"]
        win = (os2.usWinAscent + os2.usWinDescent) / upm
        hh = (hhea.ascent - hhea.descent + hhea.lineGap) / upm
        return max(win, hh, MIN_LINE_HEIGHT)
    except Exception:  # noqa: BLE001
        return 1.22


def _families(family: str) -> list[str]:
    fams = [family]
    if robust() and family.lower() != FALLBACK_FAMILY:
        fams.append(FALLBACK_FAMILY)
    return fams


def line_height(family: str, bold: bool = False) -> float:
    return max(_line_ratio(f, bold) for f in _families(family))


def text_width_pt(text: str, size_pt: float, family: str, bold: bool = False, spacing_pt: float = 0.0) -> float:
    widths = []
    size10 = max(10, int(round(size_pt * 10)))
    for fam in _families(family):
        f = _pil(fam, bold, size10)
        if f is not None:
            widths.append(f.getlength(text) * size_pt / size10)
    if not widths:
        widths.append(len(text) * size_pt * _HEURISTIC["bold" if bold else "regular"])
    return max(widths) + spacing_pt * len(text)


def wrap(text: str, size_pt: float, width_pt: float, family: str, bold: bool = False,
         spacing_pt: float = 0.0) -> list[str]:
    limit = width_pt * WIDTH_SAFETY
    lines: list[str] = []
    for para in str(text).split("\n"):
        words = para.split(" ")
        cur = ""
        for w in words:
            trial = w if not cur else cur + " " + w
            if not cur or text_width_pt(trial, size_pt, family, bold, spacing_pt) <= limit:
                cur = trial
            else:
                lines.append(cur)
                cur = w
        lines.append(cur)
    return lines


def text_height_pt(text: str, size_pt: float, width_pt: float, family: str, bold: bool = False,
                   line_spacing: float = 1.0, spacing_pt: float = 0.0) -> float:
    n = len(wrap(text, size_pt, width_pt, family, bold, spacing_pt))
    return n * size_pt * line_height(family, bold) * line_spacing


def longest_word_fits(text: str, size_pt: float, width_pt: float, family: str, bold: bool,
                      spacing_pt: float = 0.0) -> bool:
    return all(text_width_pt(w, size_pt, family, bold, spacing_pt) <= width_pt * WIDTH_SAFETY
               for w in str(text).split())


def fit_size(text: str, w_cm: float, h_cm: float, family: str, bold: bool, max_pt: float, min_pt: float,
             line_spacing: float = 1.0, max_lines: int | None = None, spacing_pt: float = 0.0) -> float | None:
    """Largest size in [min_pt, max_pt] (0.5pt steps) where text fits the box. None if it never fits."""
    w_pt, h_pt = w_cm * 28.3465, h_cm * 28.3465
    size = max_pt
    while size >= min_pt - 1e-6:
        lines = wrap(text, size, w_pt, family, bold, spacing_pt)
        ok_h = len(lines) * size * line_height(family, bold) * line_spacing <= h_pt
        ok_lines = max_lines is None or len(lines) <= max_lines
        if ok_h and ok_lines and longest_word_fits(text, size, w_pt, family, bold, spacing_pt):
            return size
        size -= 0.5
    return None


def metrics_source(family: str) -> str:
    return "font-file" if _font_path(family, False) is not None else "heuristic"
