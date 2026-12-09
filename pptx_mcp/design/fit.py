"""Text measurement with real font metrics (Pillow + local TTF files), heuristic fallback.

Looks for fonts in the Windows font folders first, then Linux/macOS folders. Calibri falls back to Carlito
(metric-compatible), so measurements match PowerPoint on Windows."""
from __future__ import annotations

import functools
import os
import sys
from pathlib import Path

try:
    from PIL import ImageFont
except ImportError:  # pragma: no cover
    ImageFont = None

LINE_HEIGHT = 1.2  # PowerPoint single spacing ≈ 1.2 em

_FILES = {
    # family: (regular, bold) candidates, in priority order
    "calibri": (["calibri.ttf", "Carlito-Regular.ttf"], ["calibrib.ttf", "Carlito-Bold.ttf"]),
    "segoe ui": (["segoeui.ttf"], ["segoeuib.ttf"]),
    "segoe ui semibold": (["seguisb.ttf"], ["seguisb.ttf"]),
    "arial": (["arial.ttf", "LiberationSans-Regular.ttf"], ["arialbd.ttf", "LiberationSans-Bold.ttf"]),
    "aptos": (["aptos.ttf"], ["aptos-bold.ttf"]),
    "verdana": (["verdana.ttf", "DejaVuSans.ttf"], ["verdanab.ttf", "DejaVuSans-Bold.ttf"]),
    "inter": (["Inter-Regular.ttf", "InterVariable.ttf"], ["Inter-Bold.ttf", "InterVariable.ttf"]),
}


def _font_dirs() -> list[Path]:
    dirs = []
    if sys.platform == "win32":
        dirs.append(Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts")
        local = os.environ.get("LOCALAPPDATA")
        if local:
            dirs.append(Path(local) / "Microsoft" / "Windows" / "Fonts")
    dirs += [Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts",
             Path("/Library/Fonts"), Path.home() / "Library/Fonts"]
    extra = os.environ.get("PPTX_MCP_FONT_DIR")
    if extra:
        dirs.insert(0, Path(extra))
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
def _font(family: str, bold: bool, size10: int):
    if ImageFont is None:
        return None
    cands = _FILES.get(family.lower())
    names = (cands[1] if bold else cands[0]) if cands else [f"{family}.ttf"]
    idx = _index()
    for n in names:
        p = idx.get(n.lower())
        if p:
            try:
                return ImageFont.truetype(str(p), size10)
            except OSError:
                continue
    return None


def text_width_pt(text: str, size_pt: float, family: str, bold: bool = False) -> float:
    f = _font(family, bold, int(size_pt * 10))
    if f is None:
        return len(text) * size_pt * (0.55 if bold else 0.5)
    return f.getlength(text) / 10


def wrap(text: str, size_pt: float, width_pt: float, family: str, bold: bool = False) -> list[str]:
    lines: list[str] = []
    for para in str(text).split("\n"):
        words = para.split(" ")
        cur = ""
        for w in words:
            trial = w if not cur else cur + " " + w
            if text_width_pt(trial, size_pt, family, bold) <= width_pt * 0.97 or not cur:
                cur = trial
            else:
                lines.append(cur)
                cur = w
        lines.append(cur)
    return lines


def text_height_pt(text: str, size_pt: float, width_pt: float, family: str, bold: bool = False,
                   line_spacing: float = 1.0) -> float:
    n = len(wrap(text, size_pt, width_pt, family, bold))
    return n * size_pt * LINE_HEIGHT * line_spacing


def longest_word_fits(text: str, size_pt: float, width_pt: float, family: str, bold: bool) -> bool:
    return all(text_width_pt(w, size_pt, family, bold) <= width_pt for w in str(text).split())


def fit_size(text: str, w_cm: float, h_cm: float, family: str, bold: bool, max_pt: float, min_pt: float,
             line_spacing: float = 1.0, max_lines: int | None = None) -> float | None:
    """Largest size in [min_pt, max_pt] (0.5pt steps) where text fits the box. None if it never fits."""
    w_pt, h_pt = w_cm * 28.3465, h_cm * 28.3465
    size = max_pt
    while size >= min_pt - 1e-6:
        lines = wrap(text, size, w_pt, family, bold)
        ok_h = len(lines) * size * LINE_HEIGHT * line_spacing <= h_pt
        ok_lines = max_lines is None or len(lines) <= max_lines
        if ok_h and ok_lines and longest_word_fits(text, size, w_pt, family, bold):
            return size
        size -= 0.5
    return None


def metrics_source(family: str) -> str:
    return "font-file" if _font(family, False, 100) is not None else "heuristic"
