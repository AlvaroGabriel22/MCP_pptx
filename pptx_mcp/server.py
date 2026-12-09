"""MCP server entry point (stdio by default — no network ports, no internet)."""
from __future__ import annotations

import argparse
import functools
import os

from . import (ops_charts, ops_inspect, ops_presentation, ops_preview, ops_shapes, ops_tables,  # noqa: F401
               ops_templates, ops_text)
from .compat import Server, ToolError
from .core import TOOLS

# Tools exposed in "design" mode (default): content-only, the design system decides the look.
DESIGN_MODE_TOOLS = {
    "build_deck", "list_themes", "set_theme", "create_presentation", "open_presentation", "save_presentation",
    "close_presentation", "get_presentation_outline", "inspect_slide", "render_slide_preview", "delete_slide",
    "move_slide", "duplicate_slide", "set_notes", "replace_text", "audit_deck",
} | {name for name in TOOLS if name.startswith("slide_")}

DESIGN_INSTRUCTIONS = """PowerPoint builder with a built-in design system (100% local).
You provide CONTENT; layout, colors, typography and spacing are fixed by the theme. Do not try to style slides.
Best path: build_deck(slides=[{"layout": "cover", ...}, {"layout": "kpis", ...}, ...], output_path=...).
Layouts: cover, section, agenda, kpis, bullets, cards, comparison, chart, table, timeline, process, matrix,
quote, big_number, image, closing (fields = parameters of the matching slide_<layout> tool).
Writing rules for a premium deck:
- Titles are conclusions ('Meta Ads gerou 52% da receita com o menor CPL'), not topics ('Canais'). ≤ 90 chars.
- One idea per slide; short items (≤ 12 words); numbers with units; always add 'source' for data.
- Vary layouts (don't repeat bullets); use kpis/chart/table for numbers, cards/process/timeline for plans.
- Typical deck: cover → agenda → section → content slides → closing.
If a slide doesn't fit you get an error telling exactly what to shorten: fix it and call again.
Optionally check slides with render_slide_preview."""

INSTRUCTIONS = """PowerPoint builder (python-pptx, 100% local).
Workflow: create_presentation/open_presentation -> add_slide -> add_* -> format_* -> check_layout
(-> render_slide_preview if available) -> save_presentation.
Units: positions/sizes in cm (or strings '36pt', '1in'); font sizes and line widths in pt; colors '#RRGGBB'.
Slides are 1-based (slide_number); table rows/cols and paragraphs are 0-based. Shapes are addressed by shape_id
(get them from the add_* results or inspect_slide). Prefer apply_operations to run many steps in one call.
Default 16:9 slide is 33.87 x 19.05 cm; keep ~1.2 cm margins."""


def _expose_errors(fn):
    """Return every failure to the agent as a readable tool error (so it can fix and retry)."""

    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except ToolError:
            raise
        except Exception as e:  # noqa: BLE001
            raise ToolError(f"{type(e).__name__}: {e}") from e

    return wrapper


def build_server(mode: str | None = None):
    """mode: 'design' (default; content-only tools, consistent premium look) or 'full' (also low-level tools)."""
    mode = (mode or os.environ.get("PPTX_MCP_MODE", "design")).lower()
    if mode not in ("design", "full"):
        raise ValueError("PPTX_MCP_MODE must be 'design' or 'full'")
    names = DESIGN_MODE_TOOLS if mode == "design" else set(TOOLS)
    instructions = DESIGN_INSTRUCTIONS if mode == "design" else DESIGN_INSTRUCTIONS + "\n\nLOW-LEVEL TOOLS:\n" + INSTRUCTIONS
    server = Server(name="pptx-local", instructions=instructions)
    for name, fn in TOOLS.items():
        if name in names:
            server.add_tool(_expose_errors(fn), name=name, description=fn.__doc__)
    return server


def main() -> None:
    ap = argparse.ArgumentParser(description="Local PowerPoint MCP server (python-pptx)")
    ap.add_argument("--transport", default="stdio", choices=["stdio", "streamable-http"],
                    help="stdio (default) or streamable-http (binds to localhost)")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--mode", choices=["design", "full"], default=None,
                    help="design (default): content-only designed slides; full: also low-level tools")
    args = ap.parse_args()
    server = build_server(args.mode)
    if args.transport == "stdio":
        server.run("stdio")
    else:
        try:
            server.run("streamable-http", host="127.0.0.1", port=args.port)
        except TypeError:  # SDK 1.x: host/port live in settings
            server.settings.host, server.settings.port = "127.0.0.1", args.port
            server.run("streamable-http")


if __name__ == "__main__":
    main()
