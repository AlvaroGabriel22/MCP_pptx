"""Text content and formatting."""
from __future__ import annotations

import copy
import math
from typing import Literal

from lxml import etree
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Pt

from .core import (
    PptxToolError, get_session, get_shape, get_slide, require_text_frame, to_emu, to_pt, to_rgb, tool,
)

Align = Literal["left", "center", "right", "justify"]
Anchor = Literal["top", "middle", "bottom"]

ALIGN_MAP = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
ANCHOR_MAP = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
RUN_KEYS = ("font_name", "font_size", "bold", "italic", "underline", "color", "hyperlink")
PARA_KEYS = ("align", "line_spacing", "space_before", "space_after", "level")


# --------------------------------------------------------------------------- #
# low-level helpers (also used by shapes/tables)
# --------------------------------------------------------------------------- #
def apply_font(run_or_font, font_name=None, font_size=None, bold=None, italic=None, underline=None,
               color=None, size_delta=None, hyperlink=None, base_size=None):
    font = getattr(run_or_font, "font", run_or_font)
    if font_name is not None:
        font.name = font_name
        rPr = font._element if font._element.tag == qn("a:rPr") or font._element.tag == qn("a:defRPr") else None
        if rPr is not None:  # also set east-asian / complex script so Windows honours it everywhere
            for tag in ("a:ea", "a:cs"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = etree.SubElement(rPr, qn(tag))
                el.set("typeface", font_name)
            _reorder_rpr(rPr)
    if font_size is not None:
        font.size = Pt(to_pt(font_size))
    if size_delta:
        current = font.size.pt if font.size is not None else (base_size or 18)
        font.size = Pt(max(1, current + size_delta))
    if bold is not None:
        font.bold = bold
    if italic is not None:
        font.italic = italic
    if underline is not None:
        font.underline = underline
    if color is not None:
        font.color.rgb = to_rgb(color)
    if hyperlink is not None and hasattr(run_or_font, "hyperlink"):
        run_or_font.hyperlink.address = hyperlink or None


_RPR_ORDER = ["a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
              "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill",
              "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"]


def _reorder_rpr(rPr):
    order = {qn(t): i for i, t in enumerate(_RPR_ORDER)}
    children = sorted(list(rPr), key=lambda c: order.get(c.tag, 99))
    for c in children:
        rPr.remove(c)
        rPr.append(c)


def apply_paragraph(p, align=None, line_spacing=None, space_before=None, space_after=None, level=None):
    if align is not None:
        if align not in ALIGN_MAP:
            raise PptxToolError(f"align must be one of {list(ALIGN_MAP)}")
        p.alignment = ALIGN_MAP[align]
    if line_spacing is not None:
        # <= 5 -> multiple of line height (1.0, 1.15, 1.5); otherwise points
        p.line_spacing = float(line_spacing) if float(line_spacing) <= 5 else Pt(float(line_spacing))
    if space_before is not None:
        p.space_before = Pt(to_pt(space_before))
    if space_after is not None:
        p.space_after = Pt(to_pt(space_after))
    if level is not None:
        p.level = int(level)


def _split(kwargs: dict, keys) -> dict:
    return {k: kwargs[k] for k in keys if kwargs.get(k) is not None}


def write_paragraphs(tf, text: str | None = None, paragraphs: list | None = None, append: bool = False, **defaults):
    """text: plain string (\\n = new paragraph). paragraphs: list of strings or dicts:
    {"text": "...", "level": 0, "bold": true, "color": "#C00000", "align": "center", "bullet": "bullet",
     "runs": [{"text": "Bold ", "bold": true}, {"text": "normal"}]}"""
    if text is None and paragraphs is None:
        raise PptxToolError("Provide text or paragraphs.")
    items = paragraphs if paragraphs is not None else str(text).split("\n")
    if not append:
        # keep first paragraph element (preserves inherited pPr), drop the rest
        for p in list(tf.paragraphs)[1:]:
            p._p.getparent().remove(p._p)
        first = tf.paragraphs[0]
        for r in list(first._p.iterchildren(qn("a:r"), qn("a:br"), qn("a:fld"))):
            first._p.remove(r)
        start_new = False
    else:
        start_new = True
    for i, item in enumerate(items):
        if isinstance(item, str):
            item = {"text": item}
        if not isinstance(item, dict):
            raise PptxToolError("Each paragraph must be a string or an object with 'text' or 'runs'.")
        p = tf.paragraphs[0] if (i == 0 and not start_new) else tf.add_paragraph()
        para_kw = {**_split(defaults, PARA_KEYS), **_split(item, PARA_KEYS)}
        apply_paragraph(p, **para_kw)
        runs = item.get("runs") or [{"text": item.get("text", "")}]
        base_run_kw = {**_split(defaults, RUN_KEYS), **_split(item, RUN_KEYS)}
        for rspec in runs:
            r = p.add_run()
            r.text = str(rspec.get("text", ""))
            apply_font(r, **{**base_run_kw, **_split(rspec, RUN_KEYS)})
        if item.get("bullet") is not None:
            set_bullet_xml(p, item["bullet"], item.get("bullet_char"))
    return len(tf.paragraphs)


def select_paragraphs(tf, paragraph_indices):
    paras = list(tf.paragraphs)
    if paragraph_indices is None:
        return paras
    try:
        return [paras[i] for i in paragraph_indices]
    except IndexError:
        raise PptxToolError(f"paragraph index out of range; this shape has {len(paras)} paragraph(s) (0-based).")


_PPR_ORDER = ["a:lnSpc", "a:spcBef", "a:spcAft", "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts",
              "a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip", "a:tabLst", "a:defRPr",
              "a:extLst"]


def set_bullet_xml(p, style: str, char: str | None = None, color: str | None = None, indent_cm: float = 0.6):
    pPr = p._p.get_or_add_pPr()
    for tag in ("a:buClrTx", "a:buClr", "a:buFontTx", "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    new = []
    if style == "none":
        new.append(etree.Element(qn("a:buNone")))
        pPr.set("indent", "0")
        pPr.set("marL", "0")
    elif style in ("bullet", "number"):
        if color:
            clr = etree.Element(qn("a:buClr"))
            etree.SubElement(clr, qn("a:srgbClr")).set("val", str(to_rgb(color)))
            new.append(clr)
        if style == "bullet":
            f = etree.Element(qn("a:buFont"))
            f.set("typeface", "Arial")
            new.append(f)
            c = etree.Element(qn("a:buChar"))
            c.set("char", char or "•")
            new.append(c)
        else:
            a = etree.Element(qn("a:buAutoNum"))
            a.set("type", char or "arabicPeriod")
            new.append(a)
        lvl = p.level or 0
        ind = int(indent_cm * 360000)
        pPr.set("marL", str(ind * (lvl + 1)))
        pPr.set("indent", str(-ind))
    else:
        raise PptxToolError("bullet style must be 'bullet', 'number' or 'none'")
    order = {qn(t): i for i, t in enumerate(_PPR_ORDER)}
    for el in new:
        pPr.append(el)
    for c in sorted(list(pPr), key=lambda c: order.get(c.tag, 99)):
        pPr.remove(c)
        pPr.append(c)


def _split_runs_on(p, match: str, match_case: bool):
    """Split runs so that every occurrence of `match` is its own run; return those runs."""
    from pptx.text.text import _Run
    hits = []
    for r_el in list(p._p.iterchildren(qn("a:r"))):
        t = r_el.find(qn("a:t"))
        txt = t.text or ""
        hay, needle = (txt, match) if match_case else (txt.lower(), match.lower())
        if needle not in hay:
            continue
        pieces, pos = [], 0
        while True:
            i = hay.find(needle, pos)
            if i < 0:
                break
            if i > pos:
                pieces.append((txt[pos:i], False))
            pieces.append((txt[i:i + len(match)], True))
            pos = i + len(match)
        if pos < len(txt):
            pieces.append((txt[pos:], False))
        anchor = r_el
        for k, (piece, is_hit) in enumerate(pieces):
            if k == 0:
                t.text = piece
                el = r_el
            else:
                el = copy.deepcopy(r_el)
                el.find(qn("a:t")).text = piece
                anchor.addnext(el)
            anchor = el
            if is_hit:
                hits.append(_Run(el, p))
    return hits


# --------------------------------------------------------------------------- #
# text size estimation (no font files needed; conservative heuristic)
# --------------------------------------------------------------------------- #
def estimate_text_height_pt(tf, width_emu: int, default_size: float = 18.0) -> float:
    width_pt = max(1.0, width_emu / 12700 - (tf.margin_left + tf.margin_right) / 12700)
    total = 0.0
    for p in tf.paragraphs:
        sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
        size = max(sizes) if sizes else default_size
        text = "".join(r.text for r in p.runs)
        chars_per_line = max(1, int(width_pt / (size * 0.52)))
        lines = max(1, math.ceil(len(text) / chars_per_line)) if text else 1
        spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
        total += lines * size * 1.2 * spacing
        total += (p.space_before.pt if p.space_before else 0) + (p.space_after.pt if p.space_after else 0)
    return total + (tf.margin_top + tf.margin_bottom) / 12700


# --------------------------------------------------------------------------- #
# Tools
# --------------------------------------------------------------------------- #
@tool()
def set_text(slide_number: int, shape_id: int, text: str | None = None, paragraphs: list | None = None,
             append: bool = False, font_name: str | None = None, font_size: float | None = None,
             bold: bool | None = None, italic: bool | None = None, color: str | None = None,
             align: Align | None = None, pres_id: str | None = None) -> dict:
    """Replace (or append) the text of a shape, placeholder or text box.

    text: plain text; '\\n' starts a new paragraph.
    paragraphs: rich text — list of strings or objects like
      {"text": "Item", "level": 1, "bold": true, "color": "#C00000", "font_size": 14, "align": "left",
       "bullet": "bullet"|"number"|"none", "runs": [{"text": "Bold part ", "bold": true}, {"text": "normal"}]}
    The font_* / color / align arguments are defaults applied to every paragraph.
    """
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    tf = require_text_frame(shape)
    n = write_paragraphs(tf, text, paragraphs, append, font_name=font_name, font_size=font_size, bold=bold,
                         italic=italic, color=color, align=align)
    return {"shape_id": shape_id, "paragraphs": n}


@tool()
def format_text(slide_number: int, shape_id: int, paragraph_indices: list[int] | None = None,
                match: str | None = None, match_case: bool = False,
                font_name: str | None = None, font_size: float | None = None, size_delta: float | None = None,
                bold: bool | None = None, italic: bool | None = None, underline: bool | None = None,
                color: str | None = None, hyperlink: str | None = None,
                align: Align | None = None, line_spacing: float | None = None,
                space_before: float | None = None, space_after: float | None = None, level: int | None = None,
                pres_id: str | None = None) -> dict:
    """Format existing text without changing it.

    paragraph_indices: 0-based paragraphs to affect (default: all).
    match: only format occurrences of this word/phrase (e.g. make 'R$ 2 mi' bold and red).
    size_delta: relative size change in pt (e.g. -2 to shrink, +4 to enlarge).
    line_spacing: <=5 means multiple (1.0, 1.5); >5 means exact points. space_before/after in pt.
    """
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    tf = require_text_frame(shape)
    paras = select_paragraphs(tf, paragraph_indices)
    run_kw = dict(font_name=font_name, font_size=font_size, size_delta=size_delta, bold=bold, italic=italic,
                  underline=underline, color=color, hyperlink=hyperlink)
    touched = 0
    for p in paras:
        if match is None:
            apply_paragraph(p, align, line_spacing, space_before, space_after, level)
            runs = list(p.runs)
            if not runs and any(v is not None for v in run_kw.values()):
                apply_font(p.font, **{k: v for k, v in run_kw.items() if k != "hyperlink"})
        else:
            runs = _split_runs_on(p, match, match_case)
        for r in runs:
            apply_font(r, **run_kw)
            touched += 1
    if match is not None and touched == 0:
        raise PptxToolError(f"'{match}' not found in shape {shape_id}.")
    return {"shape_id": shape_id, "runs_formatted": touched, "paragraphs": len(paras)}


@tool()
def set_text_frame(slide_number: int, shape_id: int, margin_left: float | str | None = None,
                   margin_right: float | str | None = None, margin_top: float | str | None = None,
                   margin_bottom: float | str | None = None, margin_all: float | str | None = None,
                   vertical_anchor: Anchor | None = None, word_wrap: bool | None = None,
                   autofit: Literal["none", "shape_to_fit_text", "shrink_text_on_overflow"] | None = None,
                   columns: int | None = None, column_spacing: float | str | None = None,
                   pres_id: str | None = None) -> dict:
    """Internal margins (padding, cm), vertical alignment, word wrap, autofit and text columns of a text shape."""
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    tf = require_text_frame(shape)
    if margin_all is not None:
        margin_left = margin_right = margin_top = margin_bottom = margin_all
    for attr, v in (("margin_left", margin_left), ("margin_right", margin_right),
                    ("margin_top", margin_top), ("margin_bottom", margin_bottom)):
        if v is not None:
            setattr(tf, attr, to_emu(v))
    if vertical_anchor is not None:
        tf.vertical_anchor = ANCHOR_MAP[vertical_anchor]
    if word_wrap is not None:
        tf.word_wrap = word_wrap
    if autofit is not None:
        tf.auto_size = {"none": MSO_AUTO_SIZE.NONE, "shape_to_fit_text": MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT,
                        "shrink_text_on_overflow": MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE}[autofit]
    if columns is not None or column_spacing is not None:
        bodyPr = tf._txBody.bodyPr
        if columns is not None:
            bodyPr.set("numCol", str(int(columns)))
        if column_spacing is not None:
            bodyPr.set("spcCol", str(int(to_emu(column_spacing))))
    return {"shape_id": shape_id, "ok": True}


@tool()
def set_bullets(slide_number: int, shape_id: int, style: Literal["bullet", "number", "none"] = "bullet",
                paragraph_indices: list[int] | None = None, bullet_char: str | None = None,
                color: str | None = None, indent_cm: float = 0.6, pres_id: str | None = None) -> dict:
    """Turn paragraphs into bullets, numbered list or remove bullets.
    bullet_char: for 'bullet' any char ('•','–','✓','▪'); for 'number' a scheme like 'arabicPeriod',
    'arabicParenR', 'alphaLcPeriod', 'romanUcPeriod'."""
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    tf = require_text_frame(shape)
    paras = select_paragraphs(tf, paragraph_indices)
    for p in paras:
        set_bullet_xml(p, style, bullet_char, color, indent_cm)
    return {"shape_id": shape_id, "paragraphs": len(paras)}


@tool()
def replace_text(find: str, replace: str, slide_number: int | None = None, match_case: bool = True,
                 include_tables: bool = True, pres_id: str | None = None) -> dict:
    """Find & replace text across the presentation (or one slide), keeping formatting when possible.
    Ideal for templates with placeholders like {{CLIENT}}."""
    s = get_session(pres_id)
    slides = [get_slide(s, slide_number)] if slide_number else list(s.prs.slides)
    count = 0

    def frames(slide):
        from .core import iter_shapes
        for sh in iter_shapes(slide.shapes):
            if sh.has_text_frame:
                yield sh.text_frame
            if include_tables and getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        yield cell.text_frame

    for slide in slides:
        for tf in frames(slide):
            for p in tf.paragraphs:
                full = "".join(r.text for r in p.runs)
                hay = full if match_case else full.lower()
                needle = find if match_case else find.lower()
                if needle not in hay:
                    continue
                occurrences = hay.count(needle)
                for r in p.runs:
                    if match_case and find in r.text:
                        r.text = r.text.replace(find, replace)
                    elif not match_case and needle in r.text.lower():
                        import re
                        r.text = re.sub(re.escape(find), lambda _: replace, r.text, flags=re.I)
                after = "".join(r.text for r in p.runs)
                if (find in after) if match_case else (needle in after.lower()):
                    # occurrence spans runs: merge into first run (keeps first run formatting)
                    import re
                    merged = re.sub(re.escape(find), lambda _: replace, after, flags=0 if match_case else re.I)
                    runs = list(p.runs)
                    runs[0].text = merged
                    for r in runs[1:]:
                        r._r.getparent().remove(r._r)
                count += occurrences
    return {"replacements": count}


@tool()
def shrink_text_to_fit(slide_number: int, shape_id: int, min_font_size: float = 10,
                       pres_id: str | None = None) -> dict:
    """Reduce font sizes (proportionally) until the text is estimated to fit inside the shape.
    Use after inspect_slide/check_layout reports possible overflow. Heuristic (no font metrics)."""
    s = get_session(pres_id)
    shape = get_shape(get_slide(s, slide_number), shape_id)
    tf = require_text_frame(shape)
    for p in tf.paragraphs:
        for r in p.runs:
            if r.font.size is None:
                r.font.size = Pt(18)
    steps = 0
    while estimate_text_height_pt(tf, shape.width) > shape.height / 12700 and steps < 40:
        sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs]
        if not sizes or max(sizes) <= min_font_size:
            break
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.size = Pt(max(min_font_size, r.font.size.pt - 1))
        steps += 1
    fits = estimate_text_height_pt(tf, shape.width) <= shape.height / 12700
    sizes = sorted({r.font.size.pt for p in tf.paragraphs for r in p.runs})
    return {"shape_id": shape_id, "font_sizes_pt": sizes, "estimated_fit": fits,
            "hint": None if fits else "Still overflowing at min size: enlarge the shape or cut text."}
