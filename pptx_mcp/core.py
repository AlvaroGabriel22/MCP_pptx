"""Shared infrastructure: tool registry, sessions, units, colors, lookups, path safety."""
from __future__ import annotations

import os
import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu

# --------------------------------------------------------------------------- #
# Tool registry
# --------------------------------------------------------------------------- #
TOOLS: dict[str, Callable[..., Any]] = {}
BATCHABLE: set[str] = set()


def tool(batchable: bool = True):
    """Register a function as an MCP tool (and optionally as an apply_operations op)."""

    def deco(fn: Callable[..., Any]) -> Callable[..., Any]:
        TOOLS[fn.__name__] = fn
        if batchable:
            BATCHABLE.add(fn.__name__)
        return fn

    return deco


class PptxToolError(ValueError):
    """Error with an actionable message for the agent."""


# --------------------------------------------------------------------------- #
# Path safety (optional sandbox via PPTX_MCP_WORKDIR)
# --------------------------------------------------------------------------- #
def resolve_path(path: str, must_exist: bool = False) -> Path:
    root = os.environ.get("PPTX_MCP_WORKDIR")
    p = Path(os.path.expandvars(os.path.expanduser(path)))
    if root:
        root_p = Path(root).resolve()
        if not p.is_absolute():
            p = root_p / p
        p = p.resolve()
        if root_p != p and root_p not in p.parents:
            raise PptxToolError(f"Path '{path}' is outside the allowed folder {root_p} (PPTX_MCP_WORKDIR).")
    else:
        p = p.resolve()
    if must_exist and not p.exists():
        raise PptxToolError(f"File not found: {p}")
    return p


# --------------------------------------------------------------------------- #
# Sessions
# --------------------------------------------------------------------------- #
@dataclass
class Session:
    pres_id: str
    prs: Any
    path: Path | None = None
    meta: dict = field(default_factory=dict)


SESSIONS: dict[str, Session] = {}
_ACTIVE: list[str] = []  # stack; last = active


def new_session(prs, path: Path | None) -> Session:
    pres_id = uuid.uuid4().hex[:8]
    s = Session(pres_id, prs, path)
    SESSIONS[pres_id] = s
    _ACTIVE.append(pres_id)
    return s


def get_session(pres_id: str | None) -> Session:
    if not SESSIONS:
        raise PptxToolError("No presentation is open. Call create_presentation or open_presentation first.")
    if pres_id is None:
        pres_id = _ACTIVE[-1]
    s = SESSIONS.get(pres_id)
    if s is None:
        raise PptxToolError(f"Presentation '{pres_id}' not found. Open ids: {list(SESSIONS)}")
    if _ACTIVE[-1] != pres_id:
        _ACTIVE.remove(pres_id)
        _ACTIVE.append(pres_id)
    return s


def close_session(pres_id: str) -> None:
    SESSIONS.pop(pres_id, None)
    if pres_id in _ACTIVE:
        _ACTIVE.remove(pres_id)


def open_pptx(path: str | None):
    return Presentation(str(resolve_path(path, must_exist=True))) if path else Presentation()


# --------------------------------------------------------------------------- #
# Units  (numbers = centimetres; strings may carry a unit: "2cm", "36pt", "1in", "914400emu", "50%")
# --------------------------------------------------------------------------- #
_EMU_PER = {"cm": 360000, "mm": 36000, "in": 914400, "pt": 12700, "px": 9525, "emu": 1}
_LEN_RE = re.compile(r"^\s*(-?\d+(?:\.\d+)?)\s*(cm|mm|in|pt|px|emu)?\s*$", re.I)


def to_emu(value, default_unit: str = "cm") -> Emu | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return Emu(int(round(value * _EMU_PER[default_unit])))
    m = _LEN_RE.match(str(value))
    if not m:
        raise PptxToolError(f"Invalid length '{value}'. Use a number (cm) or a string like '2cm', '36pt', '1in'.")
    unit = (m.group(2) or default_unit).lower()
    return Emu(int(round(float(m.group(1)) * _EMU_PER[unit])))


def emu_to_cm(v) -> float | None:
    return None if v is None else round(int(v) / 360000, 2)


def to_pt(value) -> float | None:
    """Font sizes / line widths: numbers are points."""
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    return to_emu(value, "pt") / 12700


# --------------------------------------------------------------------------- #
# Colors
# --------------------------------------------------------------------------- #
NAMED_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "00B050", "blue": "0070C0",
    "yellow": "FFFF00", "orange": "FFA500", "gray": "808080", "grey": "808080", "lightgray": "D9D9D9",
    "darkgray": "404040", "navy": "1F3864", "purple": "7030A0", "teal": "008080",
}


def to_rgb(color: str | None) -> RGBColor | None:
    if color is None:
        return None
    c = str(color).strip().lower()
    c = NAMED_COLORS.get(c, c).lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", c):
        raise PptxToolError(f"Invalid color '{color}'. Use hex like '#1F4E79' or a basic name ({', '.join(NAMED_COLORS)}).")
    return RGBColor.from_string(c.upper())


def rgb_hex(color_format) -> str | None:
    try:
        if color_format.type is not None and color_format.rgb is not None:
            return "#" + str(color_format.rgb)
    except (AttributeError, TypeError):
        pass
    try:
        if color_format.theme_color is not None:
            return f"theme:{color_format.theme_color}"
    except (AttributeError, TypeError, ValueError):
        pass
    return None


# --------------------------------------------------------------------------- #
# Lookups
# --------------------------------------------------------------------------- #
def get_slide(s: Session, slide_number: int):
    n = len(s.prs.slides)
    if not isinstance(slide_number, int) or slide_number < 1 or slide_number > n:
        raise PptxToolError(f"slide_number {slide_number} is invalid. The presentation has {n} slide(s) (1-based).")
    return s.prs.slides[slide_number - 1]


def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type is not None and getattr(sh, "shapes", None) is not None and sh.shape_type == 6:  # GROUP
            yield from iter_shapes(sh.shapes)


def get_shape(slide, shape_id: int):
    for sh in iter_shapes(slide.shapes):
        if sh.shape_id == shape_id:
            return sh
    ids = [f"{sh.shape_id}:{sh.name}" for sh in slide.shapes]
    raise PptxToolError(f"shape_id {shape_id} not found on this slide. Available: {ids}")


def require_text_frame(shape):
    if not shape.has_text_frame:
        raise PptxToolError(f"Shape {shape.shape_id} ('{shape.name}') has no text (it is a {shape.shape_type}).")
    return shape.text_frame


def require_table(shape):
    if not getattr(shape, "has_table", False) or not shape.has_table:
        raise PptxToolError(f"Shape {shape.shape_id} ('{shape.name}') is not a table.")
    return shape.table


def require_chart(shape):
    if not getattr(shape, "has_chart", False) or not shape.has_chart:
        raise PptxToolError(f"Shape {shape.shape_id} ('{shape.name}') is not a chart.")
    return shape.chart


def enum_lookup(enum_cls, name: str, label: str):
    key = str(name).strip().upper().replace(" ", "_").replace("-", "_")
    for member in enum_cls:
        if member.name == key:
            return member
    raise PptxToolError(f"Unknown {label} '{name}'. Examples: {[m.name.lower() for m in list(enum_cls)[:25]]}")


def shape_ref(shape) -> dict:
    return {"shape_id": shape.shape_id, "name": shape.name}
