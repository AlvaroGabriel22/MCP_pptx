"""Run: python -m pytest -q   (or: python tests/test_tools.py)"""
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from pptx import Presentation  # noqa: E402

from pptx_mcp import server  # noqa: E402,F401
from pptx_mcp.core import TOOLS as T, PptxToolError  # noqa: E402


def _new():
    T["create_presentation"]()
    T["add_slide"](layout="Blank")


def test_text_formatting_and_units():
    _new()
    sid = T["add_textbox"](1, "Linha 1\nLinha 2", left="2cm", top="36pt", width=10, height=3)["shape_id"]
    T["format_text"](1, sid, paragraph_indices=[1], font_size=24, color="#FF0000", bold=True)
    T["format_text"](1, sid, size_delta=-4)
    T["format_text"](1, sid, match="Linha 1", italic=True)
    T["set_text_frame"](1, sid, margin_all=0.5, vertical_anchor="middle")
    d = T["get_shape_details"](1, sid)
    assert d["left_cm"] == 2.0 and abs(d["top_cm"] - 1.27) < 0.01
    runs = d["paragraphs"][1]["runs"]
    assert runs[0]["size_pt"] == 20 and runs[0]["color"] == "#FF0000" and runs[0]["bold"] is True
    assert d["paragraphs"][0]["runs"][0]["italic"] is True
    assert d["text_frame"]["margins_cm"] == [0.5, 0.5, 0.5, 0.5]


def test_table_full_cycle():
    _new()
    tid = T["add_table"](1, data=[["A", "B"], ["1", "2"], ["3", "4"]], col_widths=[4, 4])["shape_id"]
    T["set_table_borders"](1, tid, sides=["outer"], color="#000000", width=2)
    T["set_table_borders"](1, tid, sides=["inner_vertical"], remove=True)
    T["format_table_cells"](1, tid, rows=[-1, -1], fill_color="#FFFF00", bold=True, margin_left=0.3)
    T["insert_table_row"](1, tid, values=["5", "6"])
    T["insert_table_column"](1, tid, index=1, values=["X", "x1", "x2", "x3"])
    T["merge_table_cells"](1, tid, 0, 0, 0, 1)
    T["delete_table_row"](1, tid, 1)
    T["set_table_dimensions"](1, tid, col_widths=[3, 3, 3])
    d = T["get_shape_details"](1, tid)
    assert d["rows"] == 3 and d["cols"] == 3
    assert d["cells"][-1] == ["5", "x3", "6"]
    # tcPr children must respect schema order (ln* before fills)
    slide = __import__("pptx_mcp.core", fromlist=["x"]).get_session(None).prs.slides[0]
    order = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill"]
    for tcPr in slide.shapes[0]._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}tcPr"):
        tags = [c.tag.split("}")[1] for c in tcPr]
        idx = [order.index(t) for t in tags if t in order]
        assert idx == sorted(idx), tags


def test_chart_and_batch_and_save():
    _new()
    res = T["apply_operations"]([
        {"op": "add_chart", "args": {"slide_number": 1, "chart_type": "pie", "categories": ["a", "b"],
                                     "series": [{"name": "s", "values": [1, 2]}], "colors": ["#111111", "#222222"]}},
        {"op": "add_chart", "args": {"slide_number": 1, "chart_type": "scatter",
                                     "series": [{"name": "s", "values": [[1, 2], [3, 4]]}]}},
        {"op": "add_shape", "args": {"slide_number": 1, "shape_type": "chevron", "fill_color": "#00FF00"}},
        {"op": "save_presentation", "args": {}},
    ], stop_on_error=False)
    assert [("error" in r) for r in res["results"]] == [False, False, False, True]
    cid = res["results"][0]["result"]["shape_id"]
    T["update_chart_data"](1, cid, categories=["x", "y", "z"], series=[{"name": "s", "values": [3, 2, 1]}])
    T["format_chart"](1, cid, title="Pizza", legend="right", data_labels=True, label_number_format="0%")
    T["duplicate_slide"](1)
    out = Path(tempfile.mkdtemp()) / "t.pptx"
    T["save_presentation"](str(out))
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    with zipfile.ZipFile(out) as z:
        charts = [n for n in z.namelist() if n.startswith("ppt/charts/chart")]
        assert len(charts) == 4  # duplicated slide got its own chart parts


def test_slides_ops_and_errors():
    T["create_presentation"]()
    for t in ("A", "B", "C"):
        T["add_slide"](layout="Title Only", title=t)
    T["move_slide"](3, 1)
    T["delete_slide"](2)
    titles = [s["title"] for s in T["get_presentation_outline"]()["slides"]]
    assert titles == ["C", "B"]
    try:
        T["inspect_slide"](9)
        raise AssertionError("expected error")
    except PptxToolError as e:
        assert "2 slide" in str(e)


def test_check_layout_flags_problems():
    _new()
    T["add_textbox"](1, "texto " * 300, left=30, top=1, width=8, height=2, font_size=8)
    kinds = {i["issue"] for i in T["check_layout"](1)["issues"]}
    assert {"outside_slide", "text_may_overflow", "small_font"} <= kinds


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn(); print("ok", name)
