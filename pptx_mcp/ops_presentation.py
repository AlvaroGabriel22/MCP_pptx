"""Presentation and slide level operations."""
from __future__ import annotations

import copy
from typing import Literal

from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

from .core import (
    PptxToolError, close_session, emu_to_cm, get_session, get_slide, new_session, open_pptx,
    resolve_path, to_emu, to_rgb, tool,
)

SLIDE_SIZES = {
    "16:9": ("33.867cm", "19.05cm"),
    "4:3": ("25.4cm", "19.05cm"),
    "a4": ("29.7cm", "21cm"),
    "a4_portrait": ("21cm", "29.7cm"),
}


# --------------------------------------------------------------------------- #
# Presentation
# --------------------------------------------------------------------------- #
@tool(batchable=False)
def create_presentation(template_path: str | None = None, slide_size: str | None = "16:9",
                        remove_template_slides: bool = False, theme: str | dict | None = None) -> dict:
    """Create a new presentation (blank, or based on a .pptx/.potx template) and make it active.

    slide_size: '16:9' (default), '4:3', 'a4', 'a4_portrait'. Ignored when a template is given.
    remove_template_slides: when using a template, delete its existing slides and keep only layouts/theme.
    theme: visual theme for slide_* designed layouts ('executivo', 'moderno', 'vibrante', 'verde' or custom).
    Returns pres_id; most tools default to the active presentation when pres_id is omitted.
    """
    prs = open_pptx(template_path)
    if template_path is None and slide_size:
        if slide_size not in SLIDE_SIZES:
            raise PptxToolError(f"slide_size must be one of {list(SLIDE_SIZES)}")
        w, h = SLIDE_SIZES[slide_size]
        prs.slide_width, prs.slide_height = to_emu(w), to_emu(h)
    s = new_session(prs, None)
    if theme is not None:
        from .design.theme import load_theme
        s.meta["theme"] = load_theme(theme)
    if template_path and remove_template_slides:
        for _ in range(len(prs.slides)):
            _delete_slide(prs, 0)
    return {"pres_id": s.pres_id, **_summary(s)}


@tool(batchable=False)
def open_presentation(path: str) -> dict:
    """Open an existing .pptx file for editing and make it active. Returns pres_id and a summary."""
    p = resolve_path(path, must_exist=True)
    s = new_session(open_pptx(str(p)), p)
    return {"pres_id": s.pres_id, **_summary(s)}


@tool(batchable=False)
def save_presentation(path: str | None = None, pres_id: str | None = None) -> dict:
    """Save the presentation to disk (.pptx). path is required the first time for new presentations."""
    s = get_session(pres_id)
    if path:
        s.path = resolve_path(path)
    if s.path is None:
        raise PptxToolError("This presentation has never been saved: provide 'path', e.g. 'C:/temp/deck.pptx'.")
    if s.path.suffix.lower() != ".pptx":
        raise PptxToolError("The output file must end with .pptx")
    s.path.parent.mkdir(parents=True, exist_ok=True)
    from .ops_templates import renumber
    renumber(s.prs)
    s.prs.save(str(s.path))
    return {"saved": str(s.path), "slides": len(s.prs.slides)}


@tool(batchable=False)
def close_presentation(pres_id: str | None = None) -> dict:
    """Close a presentation without saving (frees memory)."""
    s = get_session(pres_id)
    close_session(s.pres_id)
    return {"closed": s.pres_id}


@tool()
def set_slide_size(width: float | str | None = None, height: float | str | None = None,
                   preset: str | None = None, pres_id: str | None = None) -> dict:
    """Change slide size. Use preset ('16:9','4:3','a4','a4_portrait') or width/height (cm or '10in').
    Existing shapes are NOT rescaled."""
    s = get_session(pres_id)
    if preset:
        if preset not in SLIDE_SIZES:
            raise PptxToolError(f"preset must be one of {list(SLIDE_SIZES)}")
        width, height = SLIDE_SIZES[preset]
    if width is None or height is None:
        raise PptxToolError("Provide preset or both width and height.")
    s.prs.slide_width, s.prs.slide_height = to_emu(width), to_emu(height)
    return {"slide_width_cm": emu_to_cm(s.prs.slide_width), "slide_height_cm": emu_to_cm(s.prs.slide_height)}


@tool()
def list_layouts(pres_id: str | None = None) -> dict:
    """List available slide layouts (index, name, placeholders) from all slide masters."""
    s = get_session(pres_id)
    out = []
    for i, lay in enumerate(_all_layouts(s.prs)):
        out.append({
            "layout_index": i, "name": lay.name,
            "placeholders": [{"idx": ph.placeholder_format.idx, "type": str(ph.placeholder_format.type).split(".")[-1].split(" ")[0],
                              "name": ph.name} for ph in lay.placeholders],
        })
    return {"layouts": out}


# --------------------------------------------------------------------------- #
# Slides
# --------------------------------------------------------------------------- #
@tool()
def add_slide(layout: str | int = "Blank", position: int | None = None, title: str | None = None,
              pres_id: str | None = None) -> dict:
    """Add a slide. layout: layout name (e.g. 'Blank', 'Title Only', 'Title and Content') or layout_index
    from list_layouts. position: 1-based target position (default: end). title: fills the title placeholder if any."""
    s = get_session(pres_id)
    lay = _find_layout(s.prs, layout)
    slide = s.prs.slides.add_slide(lay)
    if title is not None:
        if slide.shapes.title is None:
            raise PptxToolError(f"Layout '{lay.name}' has no title placeholder. Use add_textbox instead.")
        slide.shapes.title.text = title
    n = len(s.prs.slides)
    if position is not None and position != n:
        _move(s.prs, n, position)
        n = position
    return {"slide_number": n, "layout": lay.name, "shapes": _shape_list(slide)}


@tool()
def duplicate_slide(slide_number: int, position: int | None = None, pres_id: str | None = None) -> dict:
    """Duplicate a slide (shapes, images, charts, notes not included). position: 1-based (default: right after)."""
    s = get_session(pres_id)
    src = get_slide(s, slide_number)
    new = s.prs.slides.add_slide(src.slide_layout)
    for shp in list(new.shapes):
        shp._element.getparent().remove(shp._element)

    rid_map = {}
    for rid, rel in src.part.rels.items():
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        if rel.is_external:
            rid_map[rid] = new.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        elif rel.reltype == RT.CHART:
            rid_map[rid] = new.part.relate_to(_clone_chart_part(rel.target_part, s.prs), RT.CHART)
        else:
            rid_map[rid] = new.part.relate_to(rel.target_part, rel.reltype)

    for el in src.shapes._spTree.iterchildren():
        if el.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        new_el = copy.deepcopy(el)
        for node in new_el.iter():
            for attr in (qn("r:embed"), qn("r:link"), qn("r:id"), qn("r:pict")):
                if node.get(attr) in rid_map:
                    node.set(attr, rid_map[node.get(attr)])
        new.shapes._spTree.append(new_el)
    # background
    src_bg = src._element.cSld.find(qn("p:bg"))
    if src_bg is not None:
        new._element.cSld.insert(0, copy.deepcopy(src_bg))

    n = len(s.prs.slides)
    target = position if position is not None else slide_number + 1
    if target != n:
        _move(s.prs, n, target)
    return {"slide_number": target}


@tool()
def delete_slide(slide_number: int, pres_id: str | None = None) -> dict:
    """Delete a slide (1-based)."""
    s = get_session(pres_id)
    get_slide(s, slide_number)
    _delete_slide(s.prs, slide_number - 1)
    return {"deleted": slide_number, "slides": len(s.prs.slides)}


@tool()
def move_slide(slide_number: int, new_position: int, pres_id: str | None = None) -> dict:
    """Move a slide to a new 1-based position."""
    s = get_session(pres_id)
    get_slide(s, slide_number)
    _move(s.prs, slide_number, new_position)
    return {"moved": slide_number, "to": new_position}


@tool()
def set_slide_background(slide_number: int, color: str | None = None, image_path: str | None = None,
                         gradient: list[str] | None = None, gradient_angle: float = 90,
                         pres_id: str | None = None) -> dict:
    """Set slide background: solid color ('#0B1F3A'), 2+ color gradient (['#000','#333']), or a full-bleed image
    (inserted as a picture sent to back)."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    if image_path:
        p = resolve_path(image_path, must_exist=True)
        pic = slide.shapes.add_picture(str(p), 0, 0, s.prs.slide_width, s.prs.slide_height)
        pic.name = "Background Image"
        tree = slide.shapes._spTree
        tree.remove(pic._element)
        tree.insert(2, pic._element)
        return {"background": "image", "shape_id": pic.shape_id}
    fill = slide.background.fill
    if gradient:
        if len(gradient) < 2:
            raise PptxToolError("gradient needs at least 2 colors")
        fill.gradient()
        fill.gradient_angle = gradient_angle
        stops = fill.gradient_stops
        stops[0].color.rgb = to_rgb(gradient[0])
        stops[-1].color.rgb = to_rgb(gradient[-1])
        return {"background": "gradient"}
    if color:
        fill.solid()
        fill.fore_color.rgb = to_rgb(color)
        return {"background": color}
    raise PptxToolError("Provide color, gradient or image_path.")


@tool()
def set_notes(slide_number: int, text: str, pres_id: str | None = None) -> dict:
    """Set the speaker notes of a slide (replaces existing notes)."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    slide.notes_slide.notes_text_frame.text = text
    return {"slide_number": slide_number, "notes_chars": len(text)}


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def _all_layouts(prs):
    for master in prs.slide_masters:
        yield from master.slide_layouts


def _find_layout(prs, layout):
    layouts = list(_all_layouts(prs))
    if isinstance(layout, int) or (isinstance(layout, str) and layout.isdigit()):
        i = int(layout)
        if 0 <= i < len(layouts):
            return layouts[i]
        raise PptxToolError(f"layout_index {i} out of range (0..{len(layouts) - 1}).")
    for lay in layouts:
        if lay.name.strip().lower() == str(layout).strip().lower():
            return lay
    raise PptxToolError(f"Layout '{layout}' not found. Available: {[l.name for l in layouts]}")


def _move(prs, slide_number: int, new_position: int):
    lst = prs.slides._sldIdLst
    n = len(lst)
    if not 1 <= new_position <= n:
        raise PptxToolError(f"new_position must be between 1 and {n}")
    el = lst[slide_number - 1]
    lst.remove(el)
    lst.insert(new_position - 1, el)


def _delete_slide(prs, index0: int):
    lst = prs.slides._sldIdLst
    sld = lst[index0]
    prs.part.drop_rel(sld.rId)
    lst.remove(sld)


def _clone_chart_part(chart_part, prs):
    from pptx.parts.chart import ChartPart
    package = chart_part.package
    partname = package.next_partname(ChartPart.partname_template)
    new_part = ChartPart.load(partname, chart_part.content_type, package, chart_part.blob)
    wb = chart_part.chart_workbook.xlsx_part
    ext = new_part._element.find(qn("c:externalData"))
    if ext is not None:  # points to the source part's rel; recreated below
        new_part._element.remove(ext)
    if wb is not None:
        new_part.chart_workbook.update_from_xlsx_blob(wb.blob)
    return new_part


def _shape_list(slide):
    return [{"shape_id": sh.shape_id, "name": sh.name,
             "placeholder": str(sh.placeholder_format.type).split(".")[-1].split(" ")[0] if sh.is_placeholder else None}
            for sh in slide.shapes]


def _summary(s):
    return {
        "slides": len(s.prs.slides),
        "slide_width_cm": emu_to_cm(s.prs.slide_width),
        "slide_height_cm": emu_to_cm(s.prs.slide_height),
        "layouts": [l.name for l in _all_layouts(s.prs)],
    }
