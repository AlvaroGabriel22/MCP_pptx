"""The auditor must catch real defects (negative tests) and pass clean decks. Run: python tests/test_audit.py"""
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "examples"))

from pptx import Presentation  # noqa: E402

from pptx_mcp import server  # noqa: E402,F401
from pptx_mcp.audit import audit_presentation  # noqa: E402
from pptx_mcp.core import TOOLS as T, get_session  # noqa: E402


def _blank():
    T["create_presentation"]()
    T["add_slide"](layout="Blank")


def _issues(kind):
    return [i for i in audit_presentation(get_session(None).prs) if i["issue"] == kind]


def test_detects_text_overflow():
    _blank()
    T["add_textbox"](1, "texto muito longo " * 30, left=2, top=5, width=6, height=1.5, font_size=18)
    assert _issues("text_overflow")


def test_detects_text_over_text():
    _blank()
    T["add_textbox"](1, "Primeiro bloco", left=2, top=5, width=10, height=1.2, font_size=20)
    T["add_textbox"](1, "Segundo bloco", left=3, top=5.3, width=10, height=1.2, font_size=20)
    assert _issues("overlap")


def test_detects_text_crossing_panel_edge():
    _blank()
    T["add_shape"](1, "rectangle", left=2, top=5, width=6, height=3, fill_color="#0B1F3A", no_line=True)
    T["add_textbox"](1, "Texto que cruza a borda do card", left=6, top=6, width=10, height=1, font_size=16)
    assert _issues("overlap")


def test_text_inside_card_is_fine():
    _blank()
    T["add_shape"](1, "rectangle", left=2, top=5, width=12, height=4, fill_color="#F3F5F8", no_line=True)
    T["add_textbox"](1, "Label dentro do card", left=2.5, top=5.5, width=10, height=1, font_size=16, color="#1E2630")
    assert not audit_presentation(get_session(None).prs)


def test_detects_out_of_margin():
    _blank()
    T["add_textbox"](1, "Encostado na borda", left=0.2, top=5, width=10, height=1, font_size=16)
    assert _issues("out_of_safe_area")


def test_detects_low_contrast():
    _blank()
    T["add_textbox"](1, "Cinza claro no branco", left=2, top=5, width=12, height=1, font_size=14, color="#CCCCCC")
    assert _issues("low_contrast")


def test_detects_table_growth():
    _blank()
    tid = T["add_table"](1, data=[["A", "B"], ["texto bem longo que vai quebrar em várias linhas " * 3, "x"]],
                         left=2, top=4, width=10, row_height=0.8)["shape_id"]
    assert _issues("table_growth")


def test_design_demo_is_clean_and_file_is_valid():
    import design_deck
    out = Path(tempfile.mkdtemp()) / "demo.pptx"
    res = T["build_deck"](design_deck.slides, str(out), theme="executivo", footer_text="Empresa · Uso interno")
    assert res.get("saved"), res
    prs = Presentation(str(out))
    assert audit_presentation(prs) == []
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        names = set(z.namelist())
        assert "[Content_Types].xml" in names and "ppt/presentation.xml" in names
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:  # independent renderer must open it and produce one page per slide
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out.parent), str(out)],
                       capture_output=True, timeout=240)
        pdf = out.with_suffix(".pdf")
        assert pdf.exists()
        pdfinfo = shutil.which("pdfinfo")
        if pdfinfo:
            info = subprocess.run([pdfinfo, str(pdf)], capture_output=True, text=True).stdout
            pages = int(next(l.split()[-1] for l in info.splitlines() if l.startswith("Pages:")))
            assert pages == len(design_deck.slides)


def test_build_deck_refuses_to_save_when_audit_fails(monkeypatch=None):
    # simulate a layout bug by forcing the auditor to report something
    from pptx_mcp import ops_templates
    orig = ops_templates.audit_presentation
    ops_templates.audit_presentation = lambda prs, **k: [{"slide": 1, "issue": "overlap", "detail": "x"}]
    try:
        out = Path(tempfile.mkdtemp()) / "x.pptx"
        res = T["build_deck"]([{"layout": "cover", "title": "t"}], str(out))
        assert res["saved"] is False and not out.exists()
    finally:
        ops_templates.audit_presentation = orig


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn(); print("ok", name)
