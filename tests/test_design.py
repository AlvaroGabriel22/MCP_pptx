"""Design-system tests. Run: python tests/test_design.py"""
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from pptx import Presentation  # noqa: E402

from pptx_mcp import server  # noqa: E402,F401
from pptx_mcp.core import TOOLS as T  # noqa: E402
from pptx_mcp.design import fit  # noqa: E402

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "examples"))


def test_full_demo_deck_builds_all_layouts():
    import design_deck
    out = Path(tempfile.mkdtemp()) / "d.pptx"
    res = T["build_deck"](design_deck.slides, str(out), theme="executivo", footer_text="X")
    assert res.get("saved"), res
    prs = Presentation(str(out))
    assert len(prs.slides) == len(design_deck.slides)
    # page numbers filled in order
    nums = [sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.name == "tpl_page_number"]
    assert nums[0] == "02" and nums[-1] == f"{len(prs.slides) - 1:02d}"


def test_all_themes():
    import design_deck
    for th in ("executivo", "moderno", "vibrante", "verde", {"base": "moderno", "accent": "#FF6600"}):
        res = T["build_deck"](design_deck.slides[:6], str(Path(tempfile.mkdtemp()) / "t.pptx"), theme=th)
        assert res.get("saved"), (th, res)


def test_content_errors_are_actionable_and_nothing_saved():
    out = Path(tempfile.mkdtemp()) / "bad.pptx"
    res = T["build_deck"]([
        {"layout": "bullets", "title": "ok", "points": ["a"] * 9},
        {"layout": "cards", "title": "t", "cards": [{"title": "a", "text": "palavra " * 200}, {"title": "b", "text": "c"}]},
        {"layout": "kpis", "title": "ok", "kpis": [{"value": "1", "label": "a"}, {"value": "2", "label": "b"}]},
    ], str(out))
    assert res["saved"] is False and not out.exists()
    assert len(res["errors"]) == 2
    assert "slide 1" in res["errors"][0] and "Split" in res["errors"][0]
    assert "slide 2" in res["errors"][1] and "Shorten" in res["errors"][1]


def test_incremental_slide_tools_and_failed_slide_is_rolled_back():
    T["create_presentation"](theme="verde")
    T["slide_cover"](title="Título")
    try:
        T["slide_table"](title="t", columns=["a"] * 8, rows=[["1"] * 8])
    except Exception as e:
        assert "max 7 columns" in str(e)
    T["slide_chart"](title="c", chart_type="line", categories=["a", "b"], series=[{"name": "s", "values": [1, 2]}])
    out = Path(tempfile.mkdtemp()) / "i.pptx"
    T["save_presentation"](str(out))
    assert len(Presentation(str(out)).slides) == 2


def test_text_metrics_wrap():
    lines = fit.wrap("uma frase relativamente longa para quebrar", 20, 100, "Calibri")
    assert len(lines) >= 2


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn(); print("ok", name)
