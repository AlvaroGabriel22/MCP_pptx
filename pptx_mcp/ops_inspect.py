"""Inspection (the agent's 'eyes'), layout checks and batch execution."""
from __future__ import annotations

from typing import Any

from pptx.enum.shapes import MSO_SHAPE_TYPE

from .core import (
    BATCHABLE, TOOLS, PptxToolError, emu_to_cm, get_session, get_shape, get_slide, iter_shapes, rgb_hex, tool,
)
from .ops_text import estimate_text_height_pt


def _kind(sh) -> str:
    if sh.is_placeholder:
        return "placeholder:" + str(sh.placeholder_format.type).split(".")[-1].split(" ")[0].lower()
    if getattr(sh, "has_table", False) and sh.has_table:
        return "table"
    if getattr(sh, "has_chart", False) and sh.has_chart:
        return "chart"
    st = sh.shape_type
    if st == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if st == MSO_SHAPE_TYPE.GROUP:
        return "group"
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        return "textbox"
    if st in (MSO_SHAPE_TYPE.LINE,) or sh._element.tag.endswith("cxnSp"):
        return "line"
    if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
        try:
            return "autoshape:" + str(sh.auto_shape_type).split(".")[-1].split(" ")[0].lower()
        except Exception:
            return "autoshape"
    return str(st).split(".")[-1].split(" ")[0].lower() if st else "unknown"


def _font_summary(tf) -> dict:
    for p in tf.paragraphs:
        for r in p.runs:
            f = r.font
            return {k: v for k, v in {
                "font": f.name, "size_pt": f.size.pt if f.size else None, "bold": f.bold,
                "color": rgb_hex(f.color)}.items() if v is not None}
    return {}


def _fill(sh) -> str | None:
    try:
        f = sh.fill
        if f.type is None:
            return None
        t = str(f.type).split(".")[-1].split(" ")[0].lower()
        if t == "solid":
            return rgb_hex(f.fore_color)
        return t
    except Exception:
        return None


def describe_shape(sh, detail: bool = False, max_text: int = 300) -> dict:
    d: dict[str, Any] = {
        "shape_id": sh.shape_id, "name": sh.name, "kind": _kind(sh),
        "left_cm": emu_to_cm(sh.left), "top_cm": emu_to_cm(sh.top),
        "width_cm": emu_to_cm(sh.width), "height_cm": emu_to_cm(sh.height),
    }
    if sh.rotation:
        d["rotation"] = sh.rotation
    fill = _fill(sh)
    if fill:
        d["fill"] = fill
    if sh.has_text_frame:
        txt = sh.text_frame.text
        d["text"] = txt if detail or len(txt) <= max_text else txt[:max_text] + "…"
        d.update(_font_summary(sh.text_frame))
        if detail:
            tf = sh.text_frame
            d["text_frame"] = {"margins_cm": [emu_to_cm(tf.margin_left), emu_to_cm(tf.margin_top),
                                              emu_to_cm(tf.margin_right), emu_to_cm(tf.margin_bottom)],
                               "word_wrap": tf.word_wrap, "anchor": str(tf.vertical_anchor)}
            d["paragraphs"] = [{
                "index": i, "level": p.level, "align": str(p.alignment).split(".")[-1].split(" ")[0] if p.alignment else None,
                "runs": [{"text": r.text, "font": r.font.name, "size_pt": r.font.size.pt if r.font.size else None,
                          "bold": r.font.bold, "italic": r.font.italic, "color": rgb_hex(r.font.color)} for r in p.runs],
            } for i, p in enumerate(tf.paragraphs)]
    if getattr(sh, "has_table", False) and sh.has_table:
        t = sh.table
        d["rows"], d["cols"] = len(t.rows), len(t.columns)
        cells = [[t.cell(r, c).text for c in range(len(t.columns))] for r in range(len(t.rows))]
        d["cells"] = cells if detail else cells[:6]
        if detail:
            d["col_widths_cm"] = [emu_to_cm(c.width) for c in t.columns]
            d["row_heights_cm"] = [emu_to_cm(r.height) for r in t.rows]
            d["cell_fills"] = [[_cell_fill(t.cell(r, c)) for c in range(len(t.columns))] for r in range(len(t.rows))]
    if getattr(sh, "has_chart", False) and sh.has_chart:
        ch = sh.chart
        d["chart_type"] = str(ch.chart_type).split(".")[-1].split(" ")[0].lower()
        try:
            d["categories"] = list(ch.plots[0].categories)
        except Exception:
            pass
        d["series"] = [{"name": s.name, "values": list(s.values)} for s in ch.plots[0].series]
    if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
        d["children"] = [describe_shape(c, detail) for c in sh.shapes]
    return d


def _cell_fill(cell):
    try:
        return rgb_hex(cell.fill.fore_color) if cell.fill.type is not None else None
    except Exception:
        return None


@tool()
def get_presentation_outline(pres_id: str | None = None) -> dict:
    """Overview of the whole deck: slide size and, per slide, layout, title/first text and shape counts.
    Call this first when editing an existing file."""
    s = get_session(pres_id)
    slides = []
    for i, sl in enumerate(s.prs.slides, 1):
        title = sl.shapes.title.text if sl.shapes.title is not None and sl.shapes.title.has_text_frame else None
        if not title:
            texts = [sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
            title = texts[0][:80] if texts else None
        kinds: dict[str, int] = {}
        for sh in sl.shapes:
            k = _kind(sh).split(":")[0]
            kinds[k] = kinds.get(k, 0) + 1
        slides.append({"slide_number": i, "layout": sl.slide_layout.name, "title": title, "shapes": kinds,
                       "has_notes": sl.has_notes_slide and bool(sl.notes_slide.notes_text_frame.text.strip())})
    return {"pres_id": s.pres_id, "path": str(s.path) if s.path else None,
            "slide_width_cm": emu_to_cm(s.prs.slide_width), "slide_height_cm": emu_to_cm(s.prs.slide_height),
            "slides": slides}


@tool()
def inspect_slide(slide_number: int, pres_id: str | None = None) -> dict:
    """List every shape on a slide with shape_id, kind, position/size (cm), fill, text and main font.
    Use the shape_id values with every other tool."""
    s = get_session(pres_id)
    sl = get_slide(s, slide_number)
    bg = None
    try:
        if sl.background.fill.type is not None:
            bg = _fill(sl.background)
    except Exception:
        pass
    return {"slide_number": slide_number, "layout": sl.slide_layout.name, "background": bg,
            "slide_width_cm": emu_to_cm(s.prs.slide_width), "slide_height_cm": emu_to_cm(s.prs.slide_height),
            "shapes": [describe_shape(sh) for sh in sl.shapes]}


@tool()
def get_shape_details(slide_number: int, shape_id: int, pres_id: str | None = None) -> dict:
    """Full details of one shape: every paragraph and run with its formatting, text margins, table cells,
    widths/heights and fills, chart series."""
    s = get_session(pres_id)
    return describe_shape(get_shape(get_slide(s, slide_number), shape_id), detail=True)


@tool()
def check_layout(slide_number: int | None = None, min_font_size: float = 10, pres_id: str | None = None) -> dict:
    """Quality check (your substitute for looking at the slide): shapes outside the slide, overlapping shapes,
    text probably overflowing its box, fonts smaller than min_font_size, empty placeholders.
    Run it before saving and fix what it reports."""
    s = get_session(pres_id)
    W, H = s.prs.slide_width, s.prs.slide_height
    slides = [(slide_number, get_slide(s, slide_number))] if slide_number else list(enumerate(s.prs.slides, 1))
    issues = []
    for n, sl in slides:
        shapes = list(sl.shapes)
        for sh in shapes:
            if sh.left is None or sh.width is None or sh.name.startswith("tpl_"):
                continue  # designed shapes were already fitted with real font metrics
            if sh.left < 0 or sh.top < 0 or sh.left + sh.width > W + 1 or sh.top + sh.height > H + 1:
                if sh.name != "Background Image" and not sh.name.startswith("tpl_deco"):
                    issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "outside_slide",
                                   "detail": f"box ends at ({emu_to_cm(sh.left + sh.width)}, {emu_to_cm(sh.top + sh.height)}) cm; "
                                             f"slide is {emu_to_cm(W)} x {emu_to_cm(H)} cm"})
            if sh.has_text_frame:
                tf = sh.text_frame
                if sh.is_placeholder and not tf.text.strip():
                    issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "empty_placeholder",
                                   "detail": "Shows 'Click to add text' in PowerPoint: fill it or delete it."})
                if tf.text.strip() and tf.word_wrap is not False:
                    need = estimate_text_height_pt(tf, sh.width)
                    have = sh.height / 12700
                    if need > have * 1.05:
                        issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "text_may_overflow",
                                       "detail": f"needs ~{need:.0f}pt of height, box has {have:.0f}pt. "
                                                 "Use shrink_text_to_fit, enlarge the box or cut text."})
                small = sorted({r.font.size.pt for p in tf.paragraphs for r in p.runs
                                if r.font.size is not None and r.font.size.pt < min_font_size and r.text.strip()})
                if small:
                    issues.append({"slide": n, "shape_id": sh.shape_id, "issue": "small_font", "detail": f"sizes {small} pt"})
        boxes = [sh for sh in shapes if sh.width and sh.name != "Background Image" and not sh.name.startswith("tpl_")
                 and not _kind(sh).startswith("line")]
        for i, a in enumerate(boxes):
            for b in boxes[i + 1:]:
                ix = min(a.left + a.width, b.left + b.width) - max(a.left, b.left)
                iy = min(a.top + a.height, b.top + b.height) - max(a.top, b.top)
                if ix > 0 and iy > 0:
                    small_area = min(a.width * a.height, b.width * b.height) or 1
                    ratio = ix * iy / small_area
                    contained = ratio > 0.98
                    if ratio > 0.05 and not contained:
                        issues.append({"slide": n, "shape_id": a.shape_id, "other_shape_id": b.shape_id,
                                       "issue": "overlap", "detail": f"{ratio:.0%} of the smaller shape overlaps"})
    return {"issues": issues, "ok": not issues,
            "note": "Shapes fully inside another (e.g. text on a card) are not reported as overlap. "
                    "Designed (slide_*) elements are validated at creation and skipped here."}


@tool(batchable=False)
def apply_operations(operations: list[dict], stop_on_error: bool = True, pres_id: str | None = None) -> dict:
    """Run many operations in one call (much faster than one call each).
    operations: [{"op": "add_textbox", "args": {"slide_number": 2, "text": "Hi", "left": 2, "top": 2}}, ...]
    'op' is any tool name except create/open/save/close/preview/apply_operations. pres_id is injected if missing.
    Returns each op's result (with shape_ids) or error."""
    results = []
    for i, item in enumerate(operations):
        op, args = item.get("op"), dict(item.get("args") or {})
        if op not in BATCHABLE:
            res = {"index": i, "op": op, "error": f"'{op}' is not a valid batch op. Valid: {sorted(BATCHABLE)}"}
            results.append(res)
            if stop_on_error:
                break
            continue
        if pres_id and "pres_id" not in args:
            args["pres_id"] = pres_id
        try:
            results.append({"index": i, "op": op, "result": TOOLS[op](**args)})
        except Exception as e:  # noqa: BLE001 — report to agent
            results.append({"index": i, "op": op, "error": f"{type(e).__name__}: {e}"})
            if stop_on_error:
                break
    ok = all("error" not in r for r in results) and len(results) == len(operations)
    return {"ok": ok, "executed": len(results), "total": len(operations), "results": results}
