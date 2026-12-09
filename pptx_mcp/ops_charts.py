"""Native (editable) PowerPoint charts."""
from __future__ import annotations

from typing import Literal

from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.util import Pt

from .core import PptxToolError, get_session, get_shape, get_slide, require_chart, shape_ref, to_emu, to_rgb, tool

CHART_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "column_stacked_100": XL_CHART_TYPE.COLUMN_STACKED_100, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_stacked": XL_CHART_TYPE.BAR_STACKED, "bar_stacked_100": XL_CHART_TYPE.BAR_STACKED_100,
    "line": XL_CHART_TYPE.LINE, "line_markers": XL_CHART_TYPE.LINE_MARKERS,
    "line_stacked": XL_CHART_TYPE.LINE_STACKED, "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "area": XL_CHART_TYPE.AREA, "area_stacked": XL_CHART_TYPE.AREA_STACKED, "radar": XL_CHART_TYPE.RADAR,
    "scatter": XL_CHART_TYPE.XY_SCATTER, "scatter_lines": XL_CHART_TYPE.XY_SCATTER_LINES,
}
LEGEND_POS = {"right": XL_LEGEND_POSITION.RIGHT, "left": XL_LEGEND_POSITION.LEFT, "top": XL_LEGEND_POSITION.TOP,
              "bottom": XL_LEGEND_POSITION.BOTTOM, "corner": XL_LEGEND_POSITION.CORNER}
LABEL_POS = {"outside_end": XL_LABEL_POSITION.OUTSIDE_END, "inside_end": XL_LABEL_POSITION.INSIDE_END,
             "center": XL_LABEL_POSITION.CENTER, "inside_base": XL_LABEL_POSITION.INSIDE_BASE,
             "above": XL_LABEL_POSITION.ABOVE, "below": XL_LABEL_POSITION.BELOW, "best_fit": XL_LABEL_POSITION.BEST_FIT}

ChartType = Literal[tuple(CHART_TYPES)]  # type: ignore[valid-type]


def _chart_data(chart_type: str, categories, series, number_format):
    if chart_type.startswith("scatter"):
        cd = XyChartData()
        for s in series:
            ser = cd.add_series(s["name"])
            for x, y in s["values"]:
                ser.add_data_point(x, y)
        return cd
    if not categories:
        raise PptxToolError("categories is required for this chart type")
    cd = CategoryChartData(number_format=number_format) if number_format else CategoryChartData()
    cd.categories = categories
    for s in series:
        if len(s["values"]) != len(categories):
            raise PptxToolError(f"Series '{s['name']}' has {len(s['values'])} values; expected {len(categories)}")
        cd.add_series(s["name"], s["values"])
    return cd


def _has_dl(plot) -> bool:
    try:
        return plot.has_data_labels
    except AttributeError:  # scatter plots in python-pptx
        return False


def _is_pie(chart):
    return chart.chart_type in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT, XL_CHART_TYPE.PIE_EXPLODED)


def _apply_chart_format(chart, title=None, title_size=None, legend=None, legend_font_size=None,
                        data_labels=None, label_position=None, label_number_format=None, label_font_size=None,
                        colors=None, font_name=None, font_size=None, axis_min=None, axis_max=None,
                        major_gridlines=None, value_axis_visible=None, value_number_format=None, gap_width=None,
                        smooth=None, point_colors=None):
    if font_name or font_size:
        f = chart.font
        if font_name: f.name = font_name
        if font_size: f.size = Pt(font_size)
    if title is not None:
        if title == "":
            chart.has_title = False
        else:
            chart.has_title = True
            chart.chart_title.text_frame.text = title
            if title_size:
                for p in chart.chart_title.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(title_size)
    if legend is not None:
        if legend == "none":
            chart.has_legend = False
        else:
            chart.has_legend = True
            chart.legend.position = LEGEND_POS[legend]
            chart.legend.include_in_layout = False
    if legend_font_size and chart.has_legend:
        chart.legend.font.size = Pt(legend_font_size)
    plot = chart.plots[0]
    if data_labels is not None and (data_labels or _has_dl(plot)):
        try:
            plot.has_data_labels = data_labels
        except AttributeError:  # python-pptx bug on some plot types (e.g. scatter)
            if data_labels:
                raise PptxToolError("Data labels are not supported for this chart type.")
    if _has_dl(plot):
        dl = plot.data_labels
        if label_number_format:
            dl.number_format = label_number_format
            dl.number_format_is_linked = False
        if label_position:
            dl.position = LABEL_POS[label_position]
        if label_font_size:
            dl.font.size = Pt(label_font_size)
    if gap_width is not None and hasattr(plot, "gap_width"):
        plot.gap_width = gap_width
    if colors:
        if _is_pie(chart):
            for i, pt in enumerate(plot.series[0].points):
                if i < len(colors):
                    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = to_rgb(colors[i])
        else:
            for ser, c in zip(plot.series, colors):
                fmt = ser.format
                if chart.chart_type in (XL_CHART_TYPE.LINE, XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.LINE_STACKED,
                                        XL_CHART_TYPE.XY_SCATTER_LINES):
                    fmt.line.color.rgb = to_rgb(c)
                    fmt.line.width = Pt(2.25)
                    try:
                        ser.marker.format.fill.solid(); ser.marker.format.fill.fore_color.rgb = to_rgb(c)
                    except Exception:
                        pass
                else:
                    fmt.fill.solid(); fmt.fill.fore_color.rgb = to_rgb(c)
    if point_colors:  # {"series": 0, "point": 2, "color": "#C00000"} highlight single bars
        for pc in point_colors:
            pt = plot.series[pc.get("series", 0)].points[pc["point"]]
            pt.format.fill.solid(); pt.format.fill.fore_color.rgb = to_rgb(pc["color"])
    if smooth is not None:
        for ser in plot.series:
            if hasattr(ser, "smooth"):
                ser.smooth = smooth
    if not _is_pie(chart):
        try:
            va = chart.value_axis
        except (ValueError, AttributeError):
            va = None
        if va is not None:
            if axis_min is not None: va.minimum_scale = axis_min
            if axis_max is not None: va.maximum_scale = axis_max
            if major_gridlines is not None: va.has_major_gridlines = major_gridlines
            if value_axis_visible is not None: va.visible = value_axis_visible
            if value_number_format:
                va.tick_labels.number_format = value_number_format
                va.tick_labels.number_format_is_linked = False
            if va.has_major_gridlines:
                va.major_gridlines.format.line.color.rgb = to_rgb("#D9D9D9")


@tool()
def add_chart(slide_number: int, chart_type: ChartType, series: list[dict], categories: list | None = None,
              left: float | str = 1, top: float | str = 3, width: float | str = 18, height: float | str = 10,
              title: str | None = None, legend: Literal["right", "left", "top", "bottom", "corner", "none"] = "bottom",
              data_labels: bool = False, label_number_format: str | None = None,
              label_position: Literal["outside_end", "inside_end", "center", "inside_base", "above", "below",
                                      "best_fit"] | None = None,
              number_format: str | None = None, colors: list[str] | None = None, font_name: str | None = None,
              font_size: float | None = 12, major_gridlines: bool | None = True, axis_min: float | None = None,
              axis_max: float | None = None, gap_width: int | None = None, name: str | None = None,
              pres_id: str | None = None) -> dict:
    """Add a native, editable chart.
    series: [{"name": "2025", "values": [10, 20, 30]}]; for scatter: {"name": "S1", "values": [[x, y], ...]}.
    categories: x labels (not used for scatter). colors: one hex per series (per slice for pie/doughnut).
    number formats use Excel syntax: '0', '0.0%', '#,##0', '"R$" #,##0.00'."""
    s = get_session(pres_id)
    slide = get_slide(s, slide_number)
    if chart_type not in CHART_TYPES:
        raise PptxToolError(f"chart_type must be one of {list(CHART_TYPES)}")
    cd = _chart_data(chart_type, categories, series, number_format)
    gf = slide.shapes.add_chart(CHART_TYPES[chart_type], to_emu(left), to_emu(top), to_emu(width), to_emu(height), cd)
    chart = gf.chart
    _apply_chart_format(chart, title=title if title is not None else "", legend=legend, data_labels=data_labels,
                        label_number_format=label_number_format, label_position=label_position, colors=colors,
                        font_name=font_name, font_size=font_size, major_gridlines=major_gridlines,
                        axis_min=axis_min, axis_max=axis_max, gap_width=gap_width)
    if name:
        gf.name = name
    return shape_ref(gf)


@tool()
def update_chart_data(slide_number: int, shape_id: int, series: list[dict], categories: list | None = None,
                      number_format: str | None = None, pres_id: str | None = None) -> dict:
    """Replace the data of an existing chart (same shapes as add_chart). Formatting is mostly kept."""
    s = get_session(pres_id)
    chart = require_chart(get_shape(get_slide(s, slide_number), shape_id))
    kind = "scatter" if chart.chart_type in (XL_CHART_TYPE.XY_SCATTER, XL_CHART_TYPE.XY_SCATTER_LINES) else "cat"
    chart.replace_data(_chart_data(kind, categories, series, number_format))
    return {"shape_id": shape_id, "series": len(series)}


@tool()
def format_chart(slide_number: int, shape_id: int, title: str | None = None, title_size: float | None = None,
                 legend: Literal["right", "left", "top", "bottom", "corner", "none"] | None = None,
                 legend_font_size: float | None = None, data_labels: bool | None = None,
                 label_position: Literal["outside_end", "inside_end", "center", "inside_base", "above", "below",
                                         "best_fit"] | None = None,
                 label_number_format: str | None = None, label_font_size: float | None = None,
                 colors: list[str] | None = None, point_colors: list[dict] | None = None,
                 font_name: str | None = None, font_size: float | None = None, axis_min: float | None = None,
                 axis_max: float | None = None, major_gridlines: bool | None = None,
                 value_axis_visible: bool | None = None, value_number_format: str | None = None,
                 gap_width: int | None = None, smooth: bool | None = None, pres_id: str | None = None) -> dict:
    """Format an existing chart. title='' removes the title. point_colors highlights single points:
    [{"series": 0, "point": 3, "color": "#C00000"}]. gap_width 0..500 (bar spacing)."""
    s = get_session(pres_id)
    chart = require_chart(get_shape(get_slide(s, slide_number), shape_id))
    _apply_chart_format(chart, title, title_size, legend, legend_font_size, data_labels, label_position,
                        label_number_format, label_font_size, colors, font_name, font_size, axis_min, axis_max,
                        major_gridlines, value_axis_visible, value_number_format, gap_width, smooth, point_colors)
    return {"shape_id": shape_id, "ok": True}
