"""Tables: create, fill, format cells, borders, merge, rows/columns."""
from __future__ import annotations

import copy
from typing import Literal

from lxml import etree
from pptx.oxml.ns import qn
from pptx.util import Pt

from .core import (
    PptxToolError, emu_to_cm, get_session, get_shape, get_slide, require_table, shape_ref, to_emu, to_pt, to_rgb,
    tool,
)
from .ops_shapes import DASH_MAP, Dash
from .ops_text import ALIGN_MAP, ANCHOR_MAP, apply_font, apply_paragraph

TABLE_STYLES = {
    "none": "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",          # No Style, No Grid
    "grid": "{5940675A-B579-460E-94D1-54222C63F5DA}",          # No Style, Table Grid
    "medium2": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",       # Medium Style 2 - Accent 1 (PowerPoint default)
    "light1": "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}",        # Light Style 1 - Accent 1
    "themed1": "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}",       # Themed Style 1 - Accent 1
}

_TCPR_ORDER = ["a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr", "a:cell3D", "a:noFill",
               "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill", "a:headers", "a:extLst"]
_SIDE_TAG = {"left": "a:lnL", "right": "a:lnR", "top": "a:lnT", "bottom": "a:lnB"}
_OPPOSITE = {"left": ("right", 0, -1), "right": ("left", 0, 1), "top": ("bottom", -1, 0), "bottom": ("top", 1, 0)}


# --------------------------------------------------------------------------- #
# helpers
# --------------------------------------------------------------------------- #
def _get_table(s, slide_number, shape_id):
    shape = get_shape(get_slide(s, slide_number), shape_id)
    return shape, require_table(shape)


def _range(table, rows, cols):
    """rows/cols: None (all) | [start, end] inclusive 0-based | single int."""
    nr, nc = len(table.rows), len(table.columns)

    def norm(v, n, label):
        if v is None:
            return 0, n - 1
        if isinstance(v, int):
            v = [v, v]
        if len(v) != 2:
            raise PptxToolError(f"{label} must be [start, end] (0-based, inclusive)")
        a, b = int(v[0]), int(v[1])
        if a < 0:
            a = n + a
        if b < 0:
            b = n + b
        if not (0 <= a <= b < n):
            raise PptxToolError(f"{label} {v} out of range; table has {n} {label} (0-based).")
        return a, b

    r1, r2 = norm(rows, nr, "rows")
    c1, c2 = norm(cols, nc, "cols")
    return r1, r2, c1, c2


def _set_tcpr_child(tcPr, tag, new_el):
    for old in tcPr.findall(qn(tag)):
        tcPr.remove(old)
    order = {qn(t): i for i, t in enumerate(_TCPR_ORDER)}
    my = order[qn(tag)]
    for i, child in enumerate(tcPr):
        if order.get(child.tag, 99) > my:
            child.addprevious(new_el)
            return
    tcPr.append(new_el)


def _ln_element(tag, color, width_pt, dash, none):
    ln = etree.Element(qn(tag))
    if none:
        ln.set("w", "0")
        etree.SubElement(ln, qn("a:noFill"))
        return ln
    ln.set("w", str(int(width_pt * 12700)))
    ln.set("cap", "flat")
    ln.set("cmpd", "sng")
    ln.set("algn", "ctr")
    sf = etree.SubElement(ln, qn("a:solidFill"))
    etree.SubElement(sf, qn("a:srgbClr")).set("val", str(to_rgb(color)))
    etree.SubElement(ln, qn("a:prstDash")).set("val", {
        "solid": "solid", "dash": "dash", "dash_dot": "dashDot", "long_dash": "lgDash",
        "round_dot": "sysDot", "square_dot": "sysDash"}[dash or "solid"])
    etree.SubElement(ln, qn("a:round"))
    for t in ("a:headEnd", "a:tailEnd"):
        e = etree.SubElement(ln, qn(t))
        e.set("type", "none"); e.set("w", "med"); e.set("len", "med")
    return ln


def _set_border(cell, side, color, width_pt, dash, none):
    tcPr = cell._tc.get_or_add_tcPr()
    tag = _SIDE_TAG[side]
    _set_tcpr_child(tcPr, tag, _ln_element(tag, color, width_pt, dash, none))


def _fill_cell(cell, color):
    cell.fill.solid()
    cell.fill.fore_color.rgb = to_rgb(color)


def _format_cell(cell, fill_color=None, no_fill=None, font_name=None, font_size=None, size_delta=None, bold=None,
                 italic=None, font_color=None, align=None, vertical_anchor=None, margin_left=None,
                 margin_right=None, margin_top=None, margin_bottom=None):
    if no_fill:
        cell.fill.background()
    elif fill_color is not None:
        _fill_cell(cell, fill_color)
    for p in cell.text_frame.paragraphs:
        if align is not None:
            apply_paragraph(p, align=align)
        runs = list(p.runs) or []
        targets = runs if runs else [p]
        for r in targets:
            apply_font(r if runs else r.font, font_name=font_name, font_size=font_size, size_delta=size_delta,
                       bold=bold, italic=italic, color=font_color)
        if not runs:  # also endParaRPr-ish defaults so typed text later inherits
            pass
    if vertical_anchor is not None:
        cell.vertical_anchor = ANCHOR_MAP[vertical_anchor]
    for attr, v in (("margin_left", margin_left), ("margin_right", margin_right),
                    ("margin_top", margin_top), ("margin_bottom", margin_bottom)):
        if v is not None:
            setattr(cell, attr, to_emu(v))


def _write_cell(cell, value, keep_format=True):
    tf = cell.text_frame
    txt = "" if value is None else str(value)
    p0 = tf.paragraphs[0]
    rpr = None
    if keep_format and p0.runs:
        rpr = copy.deepcopy(p0.runs[0]._r.find(qn("a:rPr")))
    for p in list(tf.paragraphs)[1:]:
        p._p.getparent().remove(p._p)
    for r in list(p0._p.iterchildren(qn("a:r"), qn("a:br"), qn("a:fld"))):
        p0._p.remove(r)
    for i, line in enumerate(txt.split("\n")):
        p = p0 if i == 0 else tf.add_paragraph()
        r = p.add_run()
        r.text = line
        if rpr is not None:
            old = r._r.find(qn("a:rPr"))
            if old is not None:
                r._r.remove(old)
            r._r.insert(0, copy.deepcopy(rpr))


def _set_style(table, style: str):
    sid = TABLE_STYLES.get(style, style)
    tblPr = table._tbl.tblPr
    sel = tblPr.find(qn("a:tableStyleId"))
    if sel is None:
        sel = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sel.text = sid


# --------------------------------------------------------------------------- #
# Tools
# --------------------------------------------------------------------------- #
@tool()
def add_table(slide_number: int, data: list[list] | None = None, rows: int | None = None, cols: int | None = None,
              left: float | str = 1, top: float | str = 3, width: float | str = 20, height: float | str | None = None,
              col_widths: list[float] | None = None, row_height: float | str | None = 0.9,
              style: str = "none", header: bool = True, font_name: str | None = None, font_size: float = 12,
              font_color: str | None = "#222222", header_fill: str | None = "#1F3864",
              header_font_color: str | None = "#FFFFFF", header_bold: bool = True,
              band_fill: str | None = "#F2F2F2", border_color: str | None = "#BFBFBF", border_width: float = 0.75,
              align: Literal["left", "center", "right", "justify"] | None = None,
              vertical_anchor: Literal["top", "middle", "bottom"] = "middle",
              cell_margin: float | str | None = 0.15, name: str | None = None, pres_id: str | None = None) -> dict:
    """Create a fully styled table in one call. data: list of rows (first row = header if header=True).
    style: 'none' (clean, formatted by the params below — recommended), 'grid', 'medium2', 'light1', 'themed1'
    or a table-style GUID. col_widths in cm (must match column count). band_fill: zebra rows (null = off).
    border_color null = no borders. Returns shape_id; address cells 0-based."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    if data:
        rows, cols = len(data), max(len(r) for r in data)
    if not rows or not cols:
        raise PptxToolError("Provide data or rows+cols.")
    h = to_emu(height) if height is not None else to_emu(row_height) * rows
    gf = slide.shapes.add_table(rows, cols, to_emu(left), to_emu(top), to_emu(width), h)
    table = gf.table
    _set_style(table, style)
    table.first_row = header
    table.horz_banding = False
    if col_widths:
        if len(col_widths) != cols:
            raise PptxToolError(f"col_widths has {len(col_widths)} values but table has {cols} columns")
        for i, w in enumerate(col_widths):
            table.columns[i].width = to_emu(w)
    if row_height is not None and height is None:
        for r in table.rows:
            r.height = to_emu(row_height)
    for ri in range(rows):
        for ci in range(cols):
            cell = table.cell(ri, ci)
            val = data[ri][ci] if data and ci < len(data[ri]) else ""
            _write_cell(cell, val, keep_format=False)
            is_head = header and ri == 0
            fill = header_fill if is_head else (band_fill if band_fill and (ri - (1 if header else 0)) % 2 == 1 else None)
            _format_cell(cell, fill_color=fill, no_fill=(fill is None and style == "none"), font_name=font_name,
                         font_size=font_size, bold=header_bold if is_head else None,
                         font_color=header_font_color if is_head else font_color, align=align,
                         vertical_anchor=vertical_anchor, margin_left=cell_margin, margin_right=cell_margin,
                         margin_top=cell_margin and to_emu(cell_margin) / 2 / 360000,
                         margin_bottom=cell_margin and to_emu(cell_margin) / 2 / 360000)
            if border_color:
                for side in ("left", "right", "top", "bottom"):
                    _set_border(cell, side, border_color, border_width, "solid", False)
    if name:
        gf.name = name
    return {**shape_ref(gf), "rows": rows, "cols": cols}


@tool()
def set_table_data(slide_number: int, shape_id: int, data: list[list], start_row: int = 0, start_col: int = 0,
                   keep_format: bool = True, pres_id: str | None = None) -> dict:
    """Write values into a table starting at (start_row, start_col), 0-based. Keeps each cell's formatting.
    '\\n' inside a value creates a new line."""
    s = get_session(pres_id)
    _, table = _get_table(s, slide_number, shape_id)
    nr, nc = len(table.rows), len(table.columns)
    if start_row + len(data) > nr or start_col + max(len(r) for r in data) > nc:
        raise PptxToolError(f"Data does not fit: table is {nr}x{nc}. Use insert_table_row/insert_table_column first.")
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            _write_cell(table.cell(start_row + i, start_col + j), val, keep_format)
    return {"written_rows": len(data)}


@tool()
def format_table_cells(slide_number: int, shape_id: int, rows: list[int] | int | None = None,
                       cols: list[int] | int | None = None, fill_color: str | None = None,
                       no_fill: bool | None = None, font_name: str | None = None, font_size: float | None = None,
                       size_delta: float | None = None, bold: bool | None = None, italic: bool | None = None,
                       font_color: str | None = None, align: Literal["left", "center", "right", "justify"] | None = None,
                       vertical_anchor: Literal["top", "middle", "bottom"] | None = None,
                       margin_left: float | str | None = None, margin_right: float | str | None = None,
                       margin_top: float | str | None = None, margin_bottom: float | str | None = None,
                       pres_id: str | None = None) -> dict:
    """Format a cell range. rows/cols: [start, end] inclusive, 0-based (negative end allowed, -1 = last), a single
    index, or omitted for all. E.g. rows=[0,0] → header row; cols=[2,-1] → from column 2 to the last."""
    s = get_session(pres_id)
    _, table = _get_table(s, slide_number, shape_id)
    r1, r2, c1, c2 = _range(table, rows, cols)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            _format_cell(table.cell(r, c), fill_color, no_fill, font_name, font_size, size_delta, bold, italic,
                         font_color, align, vertical_anchor, margin_left, margin_right, margin_top, margin_bottom)
    return {"cells_formatted": (r2 - r1 + 1) * (c2 - c1 + 1)}


@tool()
def set_table_borders(slide_number: int, shape_id: int,
                      sides: list[Literal["all", "outer", "inner", "inner_horizontal", "inner_vertical",
                                          "top", "bottom", "left", "right"]] = ["all"],
                      rows: list[int] | int | None = None, cols: list[int] | int | None = None,
                      color: str = "#000000", width: float = 1.0, dash: Dash | None = "solid",
                      remove: bool = False, pres_id: str | None = None) -> dict:
    """Set or remove table borders on a cell range (default: whole table).
    sides: 'all' every cell edge; 'outer' the range perimeter; 'inner' / 'inner_horizontal' / 'inner_vertical'
    lines between cells; 'top'/'bottom'/'left'/'right' = that edge of the range. width in pt.
    remove=true deletes those borders. Example: header underline → rows=[0,0], sides=['bottom'], width=2."""
    s = get_session(pres_id)
    _, table = _get_table(s, slide_number, shape_id)
    r1, r2, c1, c2 = _range(table, rows, cols)
    nr, nc = len(table.rows), len(table.columns)
    targets: set[tuple[int, int, str]] = set()
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            for sd in sides:
                if sd == "all":
                    targets.update((r, c, x) for x in ("left", "right", "top", "bottom"))
                if sd in ("outer", "top") and r == r1: targets.add((r, c, "top"))
                if sd in ("outer", "bottom") and r == r2: targets.add((r, c, "bottom"))
                if sd in ("outer", "left") and c == c1: targets.add((r, c, "left"))
                if sd in ("outer", "right") and c == c2: targets.add((r, c, "right"))
                if sd in ("inner", "inner_horizontal"):
                    if r < r2: targets.add((r, c, "bottom"))
                    if r > r1: targets.add((r, c, "top"))
                if sd in ("inner", "inner_vertical"):
                    if c < c2: targets.add((r, c, "right"))
                    if c > c1: targets.add((r, c, "left"))
    # keep the neighbour's shared edge consistent so PowerPoint doesn't draw a conflicting line
    extra = set()
    for r, c, sd in targets:
        opp, dr, dc = _OPPOSITE[sd]
        rr, cc = r + dr, c + dc
        if 0 <= rr < nr and 0 <= cc < nc:
            extra.add((rr, cc, opp))
    for r, c, sd in targets | extra:
        _set_border(table.cell(r, c), sd, color, to_pt(width), dash, remove)
    return {"edges_set": len(targets)}


@tool()
def set_table_dimensions(slide_number: int, shape_id: int, col_widths: list[float] | None = None,
                         row_heights: list[float] | None = None, col_index: int | None = None,
                         col_width: float | str | None = None, row_index: int | None = None,
                         row_height: float | str | None = None, pres_id: str | None = None) -> dict:
    """Set column widths / row heights in cm: all at once (lists) or a single column/row by index (0-based).
    Note: rows grow automatically when text needs more space."""
    s = get_session(pres_id)
    shape, table = _get_table(s, slide_number, shape_id)
    if col_widths:
        if len(col_widths) != len(table.columns):
            raise PptxToolError(f"col_widths needs {len(table.columns)} values")
        for i, w in enumerate(col_widths):
            table.columns[i].width = to_emu(w)
    if row_heights:
        if len(row_heights) != len(table.rows):
            raise PptxToolError(f"row_heights needs {len(table.rows)} values")
        for i, h in enumerate(row_heights):
            table.rows[i].height = to_emu(h)
    if col_index is not None and col_width is not None:
        table.columns[col_index].width = to_emu(col_width)
    if row_index is not None and row_height is not None:
        table.rows[row_index].height = to_emu(row_height)
    shape.width = sum(c.width for c in table.columns)
    shape.height = sum(r.height for r in table.rows)
    return {"col_widths_cm": [emu_to_cm(c.width) for c in table.columns],
            "row_heights_cm": [emu_to_cm(r.height) for r in table.rows]}


@tool()
def merge_table_cells(slide_number: int, shape_id: int, first_row: int, first_col: int, last_row: int,
                      last_col: int, unmerge: bool = False, pres_id: str | None = None) -> dict:
    """Merge a rectangular cell range (0-based, inclusive), or unmerge it (unmerge=true, give its top-left cell)."""
    s = get_session(pres_id)
    _, table = _get_table(s, slide_number, shape_id)
    a = table.cell(first_row, first_col)
    if unmerge:
        if not a.is_merge_origin:
            raise PptxToolError("That cell is not the origin of a merged range.")
        a.split()
        return {"unmerged": [first_row, first_col]}
    a.merge(table.cell(last_row, last_col))
    return {"merged": [first_row, first_col, last_row, last_col]}


@tool()
def insert_table_row(slide_number: int, shape_id: int, index: int | None = None, copy_from: int | None = None,
                     values: list | None = None, pres_id: str | None = None) -> dict:
    """Insert a row at 0-based index (default: end), copying formatting from row copy_from (default: neighbour)."""
    s = get_session(pres_id)
    shape, table = _get_table(s, slide_number, shape_id)
    tbl = table._tbl
    trs = tbl.tr_lst
    n = len(trs)
    index = n if index is None else index
    src = trs[copy_from if copy_from is not None else min(max(index - 1, 0), n - 1)]
    new_tr = copy.deepcopy(src)
    for tc in new_tr.tc_lst:
        for attr in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
            tc.attrib.pop(attr, None)
        txBody = tc.txBody
        ps = txBody.findall(qn("a:p"))
        for p in ps[1:]:
            txBody.remove(p)
        for r in ps[0].findall(qn("a:r"))[1:]:
            ps[0].remove(r)
        t = ps[0].find(".//" + qn("a:t"))
        if t is not None:
            t.text = ""
    if index >= n:
        trs[-1].addnext(new_tr)
    else:
        trs[index].addprevious(new_tr)
    if values:
        for j, v in enumerate(values):
            _write_cell(table.cell(index, j), v, True)
    shape.height = sum(r.height for r in table.rows)
    return {"rows": len(table.rows), "inserted_at": index}


@tool()
def delete_table_row(slide_number: int, shape_id: int, index: int, pres_id: str | None = None) -> dict:
    """Delete a row (0-based)."""
    s = get_session(pres_id)
    shape, table = _get_table(s, slide_number, shape_id)
    trs = table._tbl.tr_lst
    if len(trs) <= 1:
        raise PptxToolError("Cannot delete the last row; delete the table instead.")
    trs[index].getparent().remove(trs[index])
    shape.height = sum(r.height for r in table.rows)
    return {"rows": len(table.rows)}


@tool()
def insert_table_column(slide_number: int, shape_id: int, index: int | None = None, width: float | str = 3,
                        values: list | None = None, pres_id: str | None = None) -> dict:
    """Insert a column at 0-based index (default: end), copying formatting from the neighbouring column."""
    s = get_session(pres_id)
    shape, table = _get_table(s, slide_number, shape_id)
    tbl = table._tbl
    grid = tbl.tblGrid
    cols = grid.findall(qn("a:gridCol"))
    n = len(cols)
    index = n if index is None else index
    src_i = min(max(index - 1, 0), n - 1)
    gc = copy.deepcopy(cols[src_i])
    gc.set("w", str(int(to_emu(width))))
    (cols[-1].addnext(gc) if index >= n else cols[index].addprevious(gc))
    for tr in tbl.tr_lst:
        tcs = tr.tc_lst
        new_tc = copy.deepcopy(tcs[src_i])
        for attr in ("gridSpan", "rowSpan", "hMerge", "vMerge"):
            new_tc.attrib.pop(attr, None)
        for t in new_tc.iter(qn("a:t")):
            t.text = ""
        (tcs[-1].addnext(new_tc) if index >= n else tcs[index].addprevious(new_tc))
    if values:
        for i, v in enumerate(values):
            _write_cell(table.cell(i, index), v, True)
    shape.width = sum(c.width for c in table.columns)
    return {"cols": len(table.columns), "inserted_at": index}


@tool()
def delete_table_column(slide_number: int, shape_id: int, index: int, pres_id: str | None = None) -> dict:
    """Delete a column (0-based)."""
    s = get_session(pres_id)
    shape, table = _get_table(s, slide_number, shape_id)
    tbl = table._tbl
    cols = tbl.tblGrid.findall(qn("a:gridCol"))
    if len(cols) <= 1:
        raise PptxToolError("Cannot delete the last column.")
    tbl.tblGrid.remove(cols[index])
    for tr in tbl.tr_lst:
        tc = tr.tc_lst[index]
        tr.remove(tc)
    shape.width = sum(c.width for c in table.columns)
    return {"cols": len(table.columns)}


@tool()
def set_table_style(slide_number: int, shape_id: int, style: str | None = None, first_row: bool | None = None,
                    last_row: bool | None = None, first_col: bool | None = None, last_col: bool | None = None,
                    banded_rows: bool | None = None, banded_cols: bool | None = None,
                    pres_id: str | None = None) -> dict:
    """Change the built-in table style ('none','grid','medium2','light1','themed1' or GUID) and its
    special-row/column flags. Explicit cell formatting always wins over the style."""
    s = get_session(pres_id)
    _, table = _get_table(s, slide_number, shape_id)
    if style:
        _set_style(table, style)
    for attr, v in (("first_row", first_row), ("last_row", last_row), ("first_col", first_col),
                    ("last_col", last_col), ("horz_banding", banded_rows), ("vert_banding", banded_cols)):
        if v is not None:
            setattr(table, attr, v)
    return {"ok": True}
