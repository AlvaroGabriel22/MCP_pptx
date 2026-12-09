"""Shapes: text boxes, autoshapes, images, lines; geometry, fill, line, z-order, alignment."""
from __future__ import annotations

import copy
from typing import Literal

from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.oxml.ns import qn
from pptx.util import Pt

from .core import (
    PptxToolError, emu_to_cm, enum_lookup, get_session, get_shape, get_slide, resolve_path, shape_ref, to_emu,
    to_pt, to_rgb, tool,
)
from .ops_text import ANCHOR_MAP, write_paragraphs

Dash = Literal["solid", "dash", "dash_dot", "long_dash", "round_dot", "square_dot"]
DASH_MAP = {"solid": MSO_LINE_DASH_STYLE.SOLID, "dash": MSO_LINE_DASH_STYLE.DASH,
            "dash_dot": MSO_LINE_DASH_STYLE.DASH_DOT, "long_dash": MSO_LINE_DASH_STYLE.LONG_DASH,
            "round_dot": MSO_LINE_DASH_STYLE.ROUND_DOT, "square_dot": MSO_LINE_DASH_STYLE.SQUARE_DOT}


def _pos(s, left, top, width, height):
    sw, sh = s.prs.slide_width, s.prs.slide_height
    return (to_emu(left) if left is not None else 0, to_emu(top) if top is not None else 0,
            to_emu(width) if width is not None else sw, to_emu(height) if height is not None else sh)


def style_fill_line(shape, fill_color=None, fill_transparency=None, no_fill=None, line_color=None,
                    line_width=None, line_dash=None, no_line=None, gradient=None, gradient_angle=None):
    if no_fill:
        shape.fill.background()
    elif gradient:
        shape.fill.gradient()
        if gradient_angle is not None:
            shape.fill.gradient_angle = gradient_angle
        stops = shape.fill.gradient_stops
        stops[0].color.rgb = to_rgb(gradient[0])
        stops[-1].color.rgb = to_rgb(gradient[-1])
    elif fill_color is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = to_rgb(fill_color)
    if fill_transparency is not None:
        _set_alpha(shape, fill_transparency)
    if no_line:
        shape.line.fill.background()
    else:
        if line_color is not None:
            shape.line.color.rgb = to_rgb(line_color)
        if line_width is not None:
            shape.line.width = Pt(to_pt(line_width))
        if line_dash is not None:
            shape.line.dash_style = DASH_MAP[line_dash]


def _set_alpha(shape, transparency: float):
    """transparency 0..100 (%) on a solid fill."""
    if not 0 <= transparency <= 100:
        raise PptxToolError("fill_transparency must be 0..100 (%)")
    spPr = shape._element.spPr
    solid = spPr.find(qn("a:solidFill"))
    if solid is None or len(solid) == 0:
        raise PptxToolError("fill_transparency requires a solid fill_color")
    clr = solid[0]
    for a in clr.findall(qn("a:alpha")):
        clr.remove(a)
    from lxml import etree
    etree.SubElement(clr, qn("a:alpha")).set("val", str(int((100 - transparency) * 1000)))


def _no_shadow(shape):
    """Remove the theme's default shadow/effects from an autoshape (flatter, modern look)."""
    style = shape._element.find(qn("p:style"))
    if style is not None:
        eff = style.find(qn("a:effectRef"))
        if eff is not None:
            eff.set("idx", "0")


TEXT_KW = ("font_name", "font_size", "bold", "italic", "color", "align")


@tool()
def add_textbox(slide_number: int, text: str | None = None, left: float | str = 1, top: float | str = 1,
                width: float | str = 10, height: float | str = 2, paragraphs: list | None = None,
                font_name: str | None = None, font_size: float | None = 18, bold: bool | None = None,
                italic: bool | None = None, color: str | None = None,
                align: Literal["left", "center", "right", "justify"] | None = None,
                vertical_anchor: Literal["top", "middle", "bottom"] | None = None, word_wrap: bool = True,
                fill_color: str | None = None, line_color: str | None = None, name: str | None = None,
                pres_id: str | None = None) -> dict:
    """Add a text box. Positions/sizes in cm (or strings like '36pt', '1in'). Font size in pt.
    Use paragraphs for rich text (see set_text). Returns shape_id."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    tb = slide.shapes.add_textbox(*_pos(s, left, top, width, height))
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    if vertical_anchor:
        tf.vertical_anchor = ANCHOR_MAP[vertical_anchor]
    write_paragraphs(tf, text if text is not None or paragraphs is not None else "", paragraphs,
                     font_name=font_name, font_size=font_size, bold=bold, italic=italic, color=color, align=align)
    style_fill_line(tb, fill_color=fill_color, line_color=line_color)
    if name:
        tb.name = name
    return shape_ref(tb)


@tool()
def add_shape(slide_number: int, shape_type: str = "rectangle", left: float | str = 1, top: float | str = 1,
              width: float | str = 5, height: float | str = 3, fill_color: str | None = None,
              line_color: str | None = None, line_width: float | None = None, no_line: bool = False,
              text: str | None = None, font_size: float | None = None, font_name: str | None = None,
              font_color: str | None = None, bold: bool | None = None,
              align: Literal["left", "center", "right", "justify"] | None = "center",
              vertical_anchor: Literal["top", "middle", "bottom"] | None = "middle",
              corner_radius: float | None = None, shadow: bool = False, name: str | None = None,
              pres_id: str | None = None) -> dict:
    """Add an autoshape: rectangle, rounded_rectangle, oval, triangle, right_arrow, left_arrow, chevron,
    pentagon, hexagon, diamond, star_5_point, cloud, flowchart_process, line_callout_1, etc. (any MSO_AUTO_SHAPE_TYPE).
    corner_radius: 0..0.5 for rounded_rectangle. shadow=False removes the default theme shadow."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    st = enum_lookup(MSO_AUTO_SHAPE_TYPE, shape_type, "shape_type")
    shp = slide.shapes.add_shape(st, *_pos(s, left, top, width, height))
    style_fill_line(shp, fill_color=fill_color, line_color=line_color, line_width=line_width, no_line=no_line)
    if not shadow:
        _no_shadow(shp)
    if corner_radius is not None and len(shp.adjustments) > 0:
        shp.adjustments[0] = corner_radius
    if text is not None:
        tf = shp.text_frame
        tf.word_wrap = True
        if vertical_anchor:
            tf.vertical_anchor = ANCHOR_MAP[vertical_anchor]
        write_paragraphs(tf, text, None, font_name=font_name, font_size=font_size, bold=bold,
                         color=font_color, align=align)
    if name:
        shp.name = name
    return shape_ref(shp)


@tool()
def add_image(slide_number: int, image_path: str, left: float | str = 1, top: float | str = 1,
              width: float | str | None = None, height: float | str | None = None,
              name: str | None = None, pres_id: str | None = None) -> dict:
    """Insert an image (png/jpg/gif/bmp/tiff/emf/wmf). Give width OR height to keep aspect ratio."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    p = resolve_path(image_path, must_exist=True)
    pic = slide.shapes.add_picture(str(p), to_emu(left), to_emu(top), to_emu(width), to_emu(height))
    if name:
        pic.name = name
    return {**shape_ref(pic), "width_cm": emu_to_cm(pic.width), "height_cm": emu_to_cm(pic.height)}


@tool()
def add_line(slide_number: int, x1: float | str, y1: float | str, x2: float | str, y2: float | str,
             color: str = "#000000", width: float = 1.5, dash: Dash | None = None,
             end_arrow: bool = False, begin_arrow: bool = False, name: str | None = None,
             pres_id: str | None = None) -> dict:
    """Draw a straight line/connector from (x1,y1) to (x2,y2) in cm. width in pt. Optional arrowheads."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, to_emu(x1), to_emu(y1), to_emu(x2), to_emu(y2))
    ln.line.color.rgb = to_rgb(color)
    ln.line.width = Pt(width)
    if dash:
        ln.line.dash_style = DASH_MAP[dash]
    from lxml import etree
    lnel = ln.line._get_or_add_ln()
    for flag, tag in ((begin_arrow, "a:headEnd"), (end_arrow, "a:tailEnd")):
        if flag:
            e = etree.SubElement(lnel, qn(tag))
            e.set("type", "triangle")
    if name:
        ln.name = name
    return shape_ref(ln)


@tool()
def update_shape(slide_number: int, shape_id: int, left: float | str | None = None, top: float | str | None = None,
                 width: float | str | None = None, height: float | str | None = None,
                 rotation: float | None = None, fill_color: str | None = None,
                 fill_transparency: float | None = None, no_fill: bool | None = None,
                 gradient: list[str] | None = None, gradient_angle: float | None = None,
                 line_color: str | None = None, line_width: float | None = None, line_dash: Dash | None = None,
                 no_line: bool | None = None, shadow: bool | None = None, name: str | None = None,
                 pres_id: str | None = None) -> dict:
    """Move/resize/rotate a shape and change its fill (solid, transparency %, gradient, none) and outline
    (color, width pt, dash, none). Only given arguments change."""
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    for attr, v in (("left", left), ("top", top), ("width", width), ("height", height)):
        if v is not None:
            setattr(shape, attr, to_emu(v))
    if rotation is not None:
        shape.rotation = rotation
    if any(v is not None for v in (fill_color, fill_transparency, no_fill, gradient, line_color, line_width,
                                   line_dash, no_line)):
        if not hasattr(shape, "fill") and (fill_color or gradient or no_fill):
            raise PptxToolError(f"Shape {shape_id} does not support fill.")
        style_fill_line(shape, fill_color, fill_transparency, no_fill, line_color, line_width, line_dash, no_line,
                        gradient, gradient_angle)
    if shadow is False:
        _no_shadow(shape)
    if name:
        shape.name = name
    return {"shape_id": shape_id, "left_cm": emu_to_cm(shape.left), "top_cm": emu_to_cm(shape.top),
            "width_cm": emu_to_cm(shape.width), "height_cm": emu_to_cm(shape.height)}


@tool()
def delete_shape(slide_number: int, shape_id: int, pres_id: str | None = None) -> dict:
    """Delete a shape from a slide."""
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    shape._element.getparent().remove(shape._element)
    return {"deleted": shape_id}


@tool()
def duplicate_shape(slide_number: int, shape_id: int, offset_x: float | str = 0.5, offset_y: float | str = 0.5,
                    target_slide_number: int | None = None, pres_id: str | None = None) -> dict:
    """Copy a shape (same slide or another slide) with an offset in cm. Charts cannot be copied across slides."""
    s = get_session(pres_id)
    src_slide = get_slide(s, slide_number)
    shape = get_shape(src_slide, shape_id)
    dst = get_slide(s, target_slide_number) if target_slide_number else src_slide
    el = copy.deepcopy(shape._element)
    if dst is not src_slide:
        if getattr(shape, "has_chart", False) and shape.has_chart:
            raise PptxToolError("Charts can only be duplicated on the same slide (or use duplicate_slide).")
        for node in el.iter():
            for attr in (qn("r:embed"), qn("r:link"), qn("r:id")):
                rid = node.get(attr)
                if rid:
                    rel = src_slide.part.rels[rid]
                    new_rid = (dst.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref) if rel.is_external
                               else dst.part.relate_to(rel.target_part, rel.reltype))
                    node.set(attr, new_rid)
    dst.shapes._spTree.append(el)
    new_shape = dst.shapes[-1]
    new_id = dst.shapes._next_shape_id
    new_shape._element.nvXxPr.cNvPr.id = new_id
    new_shape.left = shape.left + to_emu(offset_x)
    new_shape.top = shape.top + to_emu(offset_y)
    return {"shape_id": new_id, "slide_number": target_slide_number or slide_number}


@tool()
def set_z_order(slide_number: int, shape_id: int,
                action: Literal["bring_to_front", "send_to_back", "bring_forward", "send_backward"],
                pres_id: str | None = None) -> dict:
    """Change stacking order of a shape."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    el = get_shape(slide, shape_id)._element
    tree = el.getparent()
    kids = [k for k in tree if k.tag not in (qn("p:nvGrpSpPr"), qn("p:grpSpPr"), qn("p:extLst"))]
    i = kids.index(el)
    first_idx = list(tree).index(kids[0])
    tree.remove(el)
    kids.pop(i)
    new_i = {"bring_to_front": len(kids), "send_to_back": 0,
             "bring_forward": min(len(kids), i + 1), "send_backward": max(0, i - 1)}[action]
    if new_i >= len(kids):
        (kids[-1].addnext(el) if kids else tree.insert(first_idx, el))
    else:
        kids[new_i].addprevious(el)
    return {"shape_id": shape_id, "z_index": new_i}


@tool()
def align_shapes(slide_number: int, shape_ids: list[int],
                 align: Literal["left", "center", "right", "top", "middle", "bottom"],
                 relative_to: Literal["selection", "slide"] = "selection", pres_id: str | None = None) -> dict:
    """Align shapes to each other (selection bounds) or to the slide."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    shapes = [get_shape(slide, i) for i in shape_ids]
    if relative_to == "slide":
        L, T, R, B = 0, 0, s.prs.slide_width, s.prs.slide_height
    else:
        L = min(x.left for x in shapes); T = min(x.top for x in shapes)
        R = max(x.left + x.width for x in shapes); B = max(x.top + x.height for x in shapes)
    for x in shapes:
        if align == "left": x.left = L
        elif align == "right": x.left = R - x.width
        elif align == "center": x.left = int(L + (R - L - x.width) / 2)
        elif align == "top": x.top = T
        elif align == "bottom": x.top = B - x.height
        elif align == "middle": x.top = int(T + (B - T - x.height) / 2)
    return {"aligned": shape_ids}


@tool()
def distribute_shapes(slide_number: int, shape_ids: list[int], direction: Literal["horizontal", "vertical"],
                      gap: float | str | None = None, pres_id: str | None = None) -> dict:
    """Distribute shapes evenly. Without gap: keeps first/last fixed and equalizes spacing.
    With gap (cm): places shapes one after another with that exact gap, starting at the first."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    shapes = [get_shape(slide, i) for i in shape_ids]
    if len(shapes) < 2:
        raise PptxToolError("Need at least 2 shapes")
    pos, size = ("left", "width") if direction == "horizontal" else ("top", "height")
    shapes.sort(key=lambda x: getattr(x, pos))
    if gap is not None:
        g = to_emu(gap)
        cur = getattr(shapes[0], pos)
        for x in shapes:
            setattr(x, pos, cur)
            cur += getattr(x, size) + g
    else:
        start = getattr(shapes[0], pos)
        end = getattr(shapes[-1], pos) + getattr(shapes[-1], size)
        total = sum(getattr(x, size) for x in shapes)
        g = (end - start - total) / (len(shapes) - 1)
        cur = start
        for x in shapes:
            setattr(x, pos, int(cur))
            cur += getattr(x, size) + g
    return {"distributed": [x.shape_id for x in shapes]}


@tool()
def group_shapes(slide_number: int, shape_ids: list[int], name: str | None = None,
                 pres_id: str | None = None) -> dict:
    """Group shapes so they move together. Returns the group shape_id."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    shapes = [get_shape(slide, i) for i in shape_ids]
    grp = slide.shapes.add_group_shape(shapes)
    if name:
        grp.name = name
    return shape_ref(grp)
