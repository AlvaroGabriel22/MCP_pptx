"""Drawing primitives bound to a theme. Everything is placed in cm on a fixed grid; text is auto-fitted with
real font metrics and content that cannot fit raises a ContentError telling the agent how much to cut."""
from __future__ import annotations

from typing import NamedTuple

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from ..core import PptxToolError, to_rgb
from . import fit
from .theme import SLIDE_H, SLIDE_W, TYPE, Theme, mix


class ContentError(PptxToolError):
    """Content does not fit the layout. The message says what to shorten."""


_NB_RE = __import__("re").compile(r"(R\$|US\$|€|£|nº|N°) ")


def _nbsp(text: str) -> str:
    """Keep currency symbols glued to their number (no 'R$' alone at the end of a line)."""
    return _NB_RE.sub(lambda m: m.group(1) + "\u00a0", text)


def cm(v: float) -> Emu:
    return Emu(int(round(v * 360000)))


_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCHOR = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}


class TextResult(NamedTuple):
    shape: object
    size: float
    h: float       # measured ink height (cm) at the final size
    lines: int


def _lum(hexc: str) -> float:
    hexc = hexc.lstrip("#")
    def ch(c):
        c = c / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexc[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a: str, b: str) -> float:
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def readable(color: str, bg: str, large: bool) -> str:
    """Return `color`, darkened/lightened just enough to reach WCAG AA against `bg`."""
    need = 3.0 if large else 4.5
    if contrast(color, bg) >= need:
        return color
    target = "#000000" if _lum(bg) > 0.18 else "#FFFFFF"
    for i in range(1, 21):
        c = mix(color, target, i * 0.05)
        if contrast(c, bg) >= need:
            return c
    return target


class Canvas:
    def __init__(self, slide, theme: Theme, slide_label: str = "slide"):
        self.slide, self.t, self.label = slide, theme, slide_label
        self.warnings: list[str] = []
        self.bg = theme.background
        self.fills: list[tuple] = []  # (x, y, w, h, hex) of opaque-ish filled shapes, in z-order
        self.ct = theme.content_top
        self.cb = theme.content_bottom

    @property
    def ch(self) -> float:
        return self.cb - self.ct

    def bg_at(self, x, y) -> str:
        under = self.bg
        for fx, fy, fw, fh, col in self.fills:
            if fx <= x <= fx + fw and fy <= y <= fy + fh:
                under = col
        return under

    # ------------------------------------------------------------------ shapes
    def rect(self, x, y, w, h, fill=None, line=None, line_w=0.75, radius=None, transparency=None, name=None,
             shape="rectangle"):
        st = {"rectangle": MSO_AUTO_SHAPE_TYPE.RECTANGLE, "rounded": MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
              "oval": MSO_AUTO_SHAPE_TYPE.OVAL, "chevron": MSO_AUTO_SHAPE_TYPE.CHEVRON,
              "pentagon": MSO_AUTO_SHAPE_TYPE.PENTAGON}[shape if radius is None else "rounded"]
        sp = self.slide.shapes.add_shape(st, cm(x), cm(y), cm(w), cm(h))
        style = sp._element.find(qn("p:style"))
        if style is not None:
            sp._element.remove(style)  # no theme shadow / default outline
        if fill:
            sp.fill.solid()
            sp.fill.fore_color.rgb = to_rgb(fill)
            if transparency:
                clr = sp._element.spPr.find(qn("a:solidFill"))[0]
                etree.SubElement(clr, qn("a:alpha")).set("val", str(int((100 - transparency) * 1000)))
            col = mix(fill, self.bg_at(x + w / 2, y + h / 2), (transparency or 0) / 100)
            if w * h > 0.5:  # tiny markers don't count as text background
                self.fills.append((x, y, w, h, col))
        else:
            sp.fill.background()
        if line:
            sp.line.color.rgb = to_rgb(line)
            sp.line.width = Pt(line_w)
        else:
            sp.line.fill.background()
        if radius is not None:
            sp.adjustments[0] = radius
        if shape in ("chevron", "pentagon"):
            sp.adjustments[0] = 0.28
        sp.name = name or "tpl_shape"
        return sp

    def oval(self, x, y, d, fill=None, line=None, line_w=1.5, transparency=None, name=None):
        return self.rect(x, y, d, d, fill, line, line_w, transparency=transparency, name=name, shape="oval")

    def line(self, x1, y1, x2, y2, color, width=0.75, name=None):
        ln = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, cm(x1), cm(y1), cm(x2), cm(y2))
        style = ln._element.find(qn("p:style"))
        if style is not None:
            ln._element.remove(style)
        ln.line.color.rgb = to_rgb(color)
        ln.line.width = Pt(width)
        ln.name = name or "tpl_line"
        return ln

    def on(self, fill: str) -> str:
        """Text color for a fill: white when it reads well (≥4.5:1), else the dark primary, else black."""
        for c in ("#FFFFFF", self.t.primary):
            if contrast(c, fill) >= 4.5:
                return c
        return "#FFFFFF" if contrast("#FFFFFF", fill) >= contrast("#000000", fill) else "#000000"

    # ------------------------------------------------------------------ text
    def text(self, x, y, w, h, text, size, color=None, bold=False, font="body", align="left", anchor="top",
             min_size=None, italic=False, spacing=None, caps=False, line_spacing=1.0, field="text",
             max_lines=None, name=None, runs=None, keep_color=False) -> TextResult:
        """Fit text in the box (shrinking down to min_size). Raises ContentError if it can't fit.
        runs: optional [(text, bold, color)] for mixed formatting in ONE paragraph."""
        family = self.t.heading_font if font == "heading" else self.t.body_font
        text = _nbsp("" if text is None else str(text))
        if runs:
            runs = [(_nbsp(r[0]), r[1], r[2]) for r in runs]
        if caps:
            text = text.upper()
        joined = "".join(r[0] for r in runs) if runs else text
        mbold = bold or bool(runs and any(r[1] for r in runs))
        sp_pt = (spacing or 0) / 100
        lines = 0
        if joined.strip():
            fitted = fit.fit_size(joined, w, h, family, mbold, size, min_size if min_size is not None else size,
                                  line_spacing, max_lines, sp_pt)
            if fitted is None:
                ms = min_size if min_size is not None else size
                need = fit.text_height_pt(joined, ms, w * 28.3465, family, mbold, line_spacing, sp_pt)
                ratio = (h * 28.3465) / max(need, 1)
                max_chars = max(5, int(len(joined) * min(ratio, 1.0) * 0.85))
                lim = f" (max {max_lines} line{'s' if max_lines != 1 else ''})" if max_lines else ""
                raise ContentError(f"[{self.label}] '{field}' is too long for this layout{lim} ({len(joined)} chars). "
                                   f"Shorten it to about {max_chars} characters: \"{joined[:60]}\"")
            if fitted < size - 0.01:
                self.warnings.append(f"[{self.label}] '{field}' auto-reduced {size}→{fitted}pt")
            size = fitted
            lines = len(fit.wrap(joined, size, w * 28.3465, family, mbold, sp_pt))
        ink_h = lines * size * fit.line_height(family, mbold) * line_spacing / 28.3465
        tb = self.slide.shapes.add_textbox(cm(x), cm(y), cm(w), cm(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = _ANCHOR[anchor]
        large = size >= 18 or (mbold and size >= 14)
        under = self.bg_at(x + min(w, 1.0) / 2, y + min(h, ink_h or h) / 2)
        paras = [None] if runs else text.split("\n")
        for i, ptxt in enumerate(paras):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = _ALIGN[align]
            if line_spacing != 1.0:
                p.line_spacing = line_spacing
            for rtext, rbold, rcolor in (runs or [(ptxt, bold, color)]):
                r = p.add_run()
                r.text = rtext
                f = r.font
                f.name = family
                f.size = Pt(size)
                f.bold = bool(rbold)
                f.italic = italic
                c = rcolor or color or self.t.text
                f.color.rgb = to_rgb(c if keep_color else readable(c, under, large))
                if spacing:
                    r._r.get_or_add_rPr().set("spc", str(int(spacing)))
        tb.name = name or "tpl_text"
        return TextResult(tb, size, ink_h, lines)

    def common_size(self, texts, w, h, size, min_size, bold=False, font="body", max_lines=None, field="items"):
        """One font size that fits ALL texts (consistent look across cards/columns)."""
        family = self.t.heading_font if font == "heading" else self.t.body_font
        best = size
        for i, tx in enumerate(texts):
            tx = _nbsp(str(tx or ""))
            if not tx.strip():
                continue
            f = fit.fit_size(tx, w, h, family, bold, size, min_size, 1.0, max_lines)
            if f is None:
                lim = f" (max {max_lines} line{'s' if max_lines != 1 else ''})" if max_lines else ""
                raise ContentError(f"[{self.label}] '{field}[{i}]' is too long for this layout{lim}: "
                                   f"\"{tx[:50]}\". Shorten it.")
            best = min(best, f)
        return best

    def measure_h(self, text, size, w, bold=False, font="body", line_spacing=1.0) -> float:
        family = self.t.heading_font if font == "heading" else self.t.body_font
        return fit.text_height_pt(_nbsp(str(text)), size, w * 28.3465, family, bold, line_spacing) / 28.3465

    # ------------------------------------------------------------------ images
    def image_contain(self, path, x, y, w, h):
        from PIL import Image as PILImage
        with PILImage.open(path) as im:
            iw, ih = im.size
        scale = min(w / iw, h / ih)
        dw, dh = iw * scale, ih * scale
        pic = self.slide.shapes.add_picture(str(path), cm(x + (w - dw) / 2), cm(y + (h - dh) / 2), cm(dw), cm(dh))
        pic.name = "tpl_image"
        return pic

    # ------------------------------------------------------------------ chart
    def chart(self, x, y, w, h, chart_type, categories, series, number_format=None, highlight=None,
              data_labels=True, legend=None):
        t = self.t
        types = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
                 "bar": XL_CHART_TYPE.BAR_CLUSTERED, "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
                 "line": XL_CHART_TYPE.LINE_MARKERS, "area": XL_CHART_TYPE.AREA,
                 "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT}
        if chart_type not in types:
            raise PptxToolError(f"chart_type must be one of {list(types)}")
        if not categories or not series:
            raise PptxToolError("chart needs categories and series")
        if len(series) > 5:
            raise ContentError(f"[{self.label}] max 5 series per chart (got {len(series)}). Split or aggregate.")
        cd = CategoryChartData(number_format=number_format) if number_format else CategoryChartData()
        cd.categories = categories
        for s in series:
            if len(s["values"]) != len(categories):
                raise PptxToolError(f"series '{s['name']}' has {len(s['values'])} values, expected {len(categories)}")
            cd.add_series(s["name"], s["values"])
        gf = self.slide.shapes.add_chart(types[chart_type], cm(x), cm(y), cm(w), cm(h), cd)
        gf.name = "tpl_chart"
        ch = gf.chart
        ch.font.name = t.body_font
        ch.font.size = Pt(11)
        ch.font.color.rgb = to_rgb(t.muted)
        ch.has_title = False
        pie = chart_type in ("pie", "doughnut")
        multi = len(series) > 1
        show_legend = legend if legend is not None else (multi or pie)
        ch.has_legend = bool(show_legend)
        if ch.has_legend:
            ch.legend.position = XL_LEGEND_POSITION.BOTTOM if not pie else XL_LEGEND_POSITION.RIGHT
            ch.legend.include_in_layout = False
            ch.legend.font.size = Pt(11)
            ch.legend.font.color.rgb = to_rgb(t.text)
        plot = ch.plots[0]
        pal = t.palette()
        if pie:
            pts = plot.series[0].points
            for i in range(len(categories)):
                pts[i].format.fill.solid()
                pts[i].format.fill.fore_color.rgb = to_rgb(pal[i % len(pal)])
                pts[i].format.line.color.rgb = to_rgb("#FFFFFF")
                pts[i].format.line.width = Pt(1.5)
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.number_format, dl.number_format_is_linked = "0%", False
            dl.show_percentage, dl.show_value = True, False
            dl.font.size = Pt(12); dl.font.bold = True
            dl.font.color.rgb = to_rgb("#FFFFFF")
            if chart_type == "doughnut":
                hole = ch._chartSpace.find(".//" + qn("c:holeSize"))
                if hole is not None:
                    hole.set("val", "62")
            return gf
        for i, s in enumerate(plot.series):
            color = pal[i % len(pal)]
            if chart_type == "line":
                s.format.line.color.rgb = to_rgb(color)
                s.format.line.width = Pt(2.75)
                s.smooth = False
                from pptx.enum.chart import XL_MARKER_STYLE
                s.marker.style = XL_MARKER_STYLE.CIRCLE
                s.marker.size = 7
                s.marker.format.fill.solid(); s.marker.format.fill.fore_color.rgb = to_rgb(color)
                s.marker.format.line.color.rgb = to_rgb("#FFFFFF")
            else:
                s.format.fill.solid()
                s.format.fill.fore_color.rgb = to_rgb(color if multi else (t.secondary if highlight is not None else t.primary))
        if highlight is not None and not multi and chart_type in ("column", "bar"):
            idx = highlight if highlight >= 0 else len(categories) + highlight
            pt = plot.series[0].points[idx]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = to_rgb(t.accent)
        if hasattr(plot, "gap_width"):
            plot.gap_width = 55 if not multi else 80
        if chart_type in ("column_stacked", "bar_stacked") and hasattr(plot, "overlap"):
            plot.overlap = 100
        if data_labels and chart_type != "area":
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.font.size = Pt(11); dl.font.bold = True
            dl.font.color.rgb = to_rgb(t.text if chart_type not in ("column_stacked", "bar_stacked") else "#FFFFFF")
            if number_format:
                dl.number_format, dl.number_format_is_linked = number_format, False
            dl.position = (XL_LABEL_POSITION.CENTER if "stacked" in chart_type else
                           XL_LABEL_POSITION.ABOVE if chart_type == "line" else XL_LABEL_POSITION.OUTSIDE_END)
        va, ca = ch.value_axis, ch.category_axis
        va.has_major_gridlines = not data_labels
        if va.has_major_gridlines:
            va.major_gridlines.format.line.color.rgb = to_rgb(t.border)
            va.major_gridlines.format.line.width = Pt(0.5)
        va.visible = not data_labels
        va.format.line.fill.background()
        va.tick_labels.font.size = Pt(10)
        if number_format:
            va.tick_labels.number_format, va.tick_labels.number_format_is_linked = number_format, False
        ca.format.line.color.rgb = to_rgb(t.border)
        ca.tick_labels.font.size = Pt(11)
        ca.tick_labels.font.color.rgb = to_rgb(t.text)
        ca.has_major_gridlines = False
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        from pptx.enum.chart import XL_TICK_MARK
        ca.major_tick_mark = XL_TICK_MARK.NONE
        if chart_type in ("bar", "bar_stacked"):
            ca.reverse_order = True  # first category on top, like a table
        va.major_tick_mark = XL_TICK_MARK.NONE
        return gf

    # ------------------------------------------------------------------ table
    def table(self, x, y, w, rows: list[list], col_widths: list[float], font_size: float, row_hs: list[float],
              align: list[str], highlight_rows=(), total_row=False):
        from ..ops_tables import _set_border, _set_style
        t = self.t
        nr, nc = len(rows), len(rows[0])
        gf = self.slide.shapes.add_table(nr, nc, cm(x), cm(y), cm(w), cm(sum(row_hs)))
        gf.name = "tpl_table"
        tbl = gf.table
        _set_style(tbl, "none")
        tbl.first_row, tbl.horz_banding = True, False
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = cm(cw)
        for r in range(nr):
            tbl.rows[r].height = cm(row_hs[r])
            is_head, is_total = r == 0, total_row and r == nr - 1
            is_hl = (r - 1) in highlight_rows if r > 0 else False
            for c in range(nc):
                cell = tbl.cell(r, c)
                cell.margin_left = cell.margin_right = cm(0.25)
                cell.margin_top = cell.margin_bottom = cm(0.05)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.alignment = _ALIGN[align[c]]
                run = p.add_run()
                run.text = "" if rows[r][c] is None else str(rows[r][c])
                f = run.font
                f.name = t.body_font
                f.size = Pt(font_size if not is_head else max(font_size - 1, 9.5))
                f.bold = is_head or is_total or (c == 0 and is_hl)
                if is_head:
                    f.color.rgb = to_rgb(t.on_primary)
                    cell.fill.solid(); cell.fill.fore_color.rgb = to_rgb(t.primary)
                    if True:
                        run.text = run.text.upper()
                        run._r.get_or_add_rPr().set("spc", "60")
                elif is_hl:
                    f.color.rgb = to_rgb(t.text)
                    cell.fill.solid(); cell.fill.fore_color.rgb = to_rgb(mix(t.accent, "#FFFFFF", 0.82))
                elif is_total:
                    f.color.rgb = to_rgb(t.primary)
                    cell.fill.solid(); cell.fill.fore_color.rgb = to_rgb(t.surface)
                else:
                    f.color.rgb = to_rgb(t.text)
                    cell.fill.background()
                for side in ("left", "right", "top"):
                    _set_border(cell, side, "#FFFFFF", 0, None, True)
                if is_total:
                    _set_border(cell, "top", t.primary, 1.5, "solid", False)
                    _set_border(cell, "bottom", t.primary, 1.5, "solid", False)
                elif not is_head:
                    _set_border(cell, "bottom", t.border, 0.75, "solid", False)
                else:
                    _set_border(cell, "bottom", t.primary, 0.75, "solid", False)
        return gf


def tint(theme: Theme, color: str, amount: float = 0.85) -> str:
    return mix(color, "#FFFFFF", amount)
