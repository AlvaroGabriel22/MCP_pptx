"""Design tokens: colors, fonts, type scale and grid. All creative decisions live here, not in the agent."""
from __future__ import annotations

import json
from dataclasses import dataclass, field, asdict
from pathlib import Path

from ..core import PptxToolError, resolve_path

# 16:9 canvas (cm)
SLIDE_W, SLIDE_H = 33.867, 19.05


@dataclass
class Theme:
    name: str
    primary: str          # dark brand color (titles, header rows, cover background)
    secondary: str        # second data color
    accent: str           # highlight (eyebrows, markers, emphasis)
    text: str             # body text
    muted: str            # captions, labels
    surface: str          # light panels / zebra
    border: str           # hairlines
    background: str = "#FFFFFF"
    on_primary: str = "#FFFFFF"        # text on primary
    on_primary_muted: str = "#AEBBCC"  # secondary text on primary
    positive: str = "#1F9D55"
    negative: str = "#D64545"
    chart_palette: list[str] = field(default_factory=list)
    heading_font: str = "Calibri"
    body_font: str = "Calibri"
    logo_path: str | None = None
    footer_text: str | None = None
    # layout grid
    margin_x: float = 1.6
    content_top: float = 4.7
    content_bottom: float = 16.75
    source_y: float = 17.1
    footer_y: float = 17.75

    @property
    def content_w(self) -> float:
        return SLIDE_W - 2 * self.margin_x

    @property
    def content_h(self) -> float:
        return self.content_bottom - self.content_top

    def palette(self) -> list[str]:
        return self.chart_palette or [self.primary, self.accent, self.secondary, self.muted, self.border]


# Type scale (pt) — fixed hierarchy
TYPE = {
    "display": 44, "h1": 28, "h2": 20, "h3": 16, "body": 14, "small": 12, "caption": 10, "eyebrow": 10.5,
    "kpi": 38, "big": 110,
}

PRESETS: dict[str, Theme] = {
    "executivo": Theme(
        name="executivo", primary="#0B1F3A", secondary="#3C77AA", accent="#E8A33D", text="#1E2630",
        muted="#6B7685", surface="#F3F5F8", border="#DCE2EA",
        chart_palette=["#0B1F3A", "#3C77AA", "#E8A33D", "#9AA8B8", "#C9D3DE"]),
    "moderno": Theme(
        name="moderno", primary="#111827", secondary="#5F62E7", accent="#14B8A6", text="#1F2937",
        muted="#6B7280", surface="#F3F4F6", border="#E5E7EB", on_primary_muted="#9CA3AF",
        chart_palette=["#111827", "#14B8A6", "#5F62E7", "#9CA3AF", "#D1D5DB"]),
    "vibrante": Theme(
        name="vibrante", primary="#2A1B5C", secondary="#7C3AED", accent="#F43F5E", text="#1F1B2E",
        muted="#6E6A80", surface="#F5F3FA", border="#E4E0EE", on_primary_muted="#B9B0D6",
        chart_palette=["#2A1B5C", "#7C3AED", "#F43F5E", "#A8A3B8", "#DDD8EA"]),
    "verde": Theme(
        name="verde", primary="#0F3D33", secondary="#2A8065", accent="#F2B134", text="#1C2B27",
        muted="#647570", surface="#F1F6F4", border="#D8E4DF", on_primary_muted="#A9C3BA",
        chart_palette=["#0F3D33", "#2A8065", "#F2B134", "#94ABA4", "#CFDDD8"]),
}


def load_theme(theme: str | dict | None) -> Theme:
    """theme: preset name, path to a JSON file, or a dict overriding a preset (key 'base')."""
    if theme is None:
        return PRESETS["executivo"]
    if isinstance(theme, Theme):
        return theme
    if isinstance(theme, str):
        if theme in PRESETS:
            return PRESETS[theme]
        p = resolve_path(theme, must_exist=True)
        theme = json.loads(Path(p).read_text(encoding="utf-8"))
    if not isinstance(theme, dict):
        raise PptxToolError("theme must be a preset name, a JSON path or an object")
    base = PRESETS.get(theme.get("base", "executivo"))
    if base is None:
        raise PptxToolError(f"Unknown base theme. Presets: {list(PRESETS)}")
    data = {**asdict(base), **{k: v for k, v in theme.items() if k != "base"}}
    allowed = set(Theme.__dataclass_fields__)
    unknown = set(data) - allowed
    if unknown:
        raise PptxToolError(f"Unknown theme keys {sorted(unknown)}. Allowed: {sorted(allowed)}")
    return Theme(**data)


def mix(hex_a: str, hex_b: str, t: float) -> str:
    """Blend two colors (t=0 → a, t=1 → b). Used for tints (e.g. light accent backgrounds)."""
    a = [int(hex_a.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(hex_b.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))
