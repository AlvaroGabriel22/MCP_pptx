"""Optional slide preview (PNG). Fully local:
  1) Microsoft PowerPoint via COM (Windows + pywin32) — exact rendering
  2) LibreOffice (soffice) → PDF → PNG (pdftoppm or PyMuPDF)
Choose with env PPTX_MCP_RENDERER = auto | powerpoint | libreoffice | none (default auto)."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from .core import PptxToolError, get_session, get_slide, resolve_path, tool

_WIN_SOFFICE = [r"C:\Program Files\LibreOffice\program\soffice.exe",
                r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]


def _render_powerpoint(pptx: Path, slide_number: int, out_png: Path, width_px: int) -> None:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore
    pythoncom.CoInitialize()
    try:
        app = win32com.client.Dispatch("PowerPoint.Application")
        pres = app.Presentations.Open(str(pptx), ReadOnly=True, Untitled=False, WithWindow=False)
        try:
            ratio = pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth
            pres.Slides(slide_number).Export(str(out_png), "PNG", width_px, int(width_px * ratio))
        finally:
            pres.Close()
            if app.Presentations.Count == 0:  # never close the user's own open decks
                app.Quit()
    finally:
        pythoncom.CoUninitialize()


def _find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    return next((p for p in _WIN_SOFFICE if Path(p).exists()), None)


def _render_libreoffice(pptx: Path, slide_number: int, out_png: Path, width_px: int) -> None:
    soffice = _find_soffice()
    if not soffice:
        raise PptxToolError("LibreOffice not found")
    tmp = Path(tempfile.mkdtemp(prefix="pptxmcp_lo_"))
    profile = (tmp / "profile").as_uri()
    subprocess.run([soffice, f"-env:UserInstallation={profile}", "--headless", "--convert-to", "pdf",
                    "--outdir", str(tmp), str(pptx)], check=True, capture_output=True, timeout=180)
    pdf = tmp / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise PptxToolError("LibreOffice did not produce a PDF")
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = tmp / "page"
        subprocess.run([pdftoppm, "-png", "-f", str(slide_number), "-l", str(slide_number), "-scale-to-x",
                        str(width_px), "-scale-to-y", "-1", "-singlefile", str(pdf), str(prefix)],
                       check=True, capture_output=True, timeout=120)
        shutil.move(str(prefix) + ".png", out_png)
        return
    try:
        import fitz  # type: ignore  (PyMuPDF)
    except ImportError:
        raise PptxToolError("Install poppler (pdftoppm) or PyMuPDF to rasterize the PDF.")
    doc = fitz.open(str(pdf))
    page = doc[slide_number - 1]
    zoom = width_px / page.rect.width
    page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(str(out_png))


@tool(batchable=False)
def render_slide_preview(slide_number: int, width_px: int = 1280, save_png_to: str | None = None,
                         pres_id: str | None = None):
    """Render one slide to a PNG image and return it so you can SEE the result and fix layout issues.
    Needs PowerPoint (Windows) or LibreOffice installed locally; nothing is sent over the network."""
    from .compat import Image

    mode = os.environ.get("PPTX_MCP_RENDERER", "auto").lower()
    if mode == "none":
        raise PptxToolError("Preview disabled (PPTX_MCP_RENDERER=none). Use inspect_slide and check_layout.")
    s = get_session(pres_id)
    get_slide(s, slide_number)
    tmp = Path(tempfile.mkdtemp(prefix="pptxmcp_"))
    pptx = tmp / "preview.pptx"
    s.prs.save(str(pptx))
    out = tmp / f"slide{slide_number}.png"
    errors = []
    renderers = []
    if mode in ("auto", "powerpoint") and sys.platform == "win32":
        renderers.append(("powerpoint", _render_powerpoint))
    if mode in ("auto", "libreoffice"):
        renderers.append(("libreoffice", _render_libreoffice))
    for label, fn in renderers:
        try:
            fn(pptx, slide_number, out, width_px)
            if out.exists():
                break
        except Exception as e:  # noqa: BLE001
            errors.append(f"{label}: {type(e).__name__}: {e}")
    if not out.exists():
        raise PptxToolError("No local renderer available. Install PowerPoint (+pywin32) or LibreOffice, or rely on "
                            f"inspect_slide/check_layout. Details: {errors or 'no renderer for this OS/mode'}")
    if save_png_to:
        dst = resolve_path(save_png_to)
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(out, dst)
    return Image(path=str(out))
