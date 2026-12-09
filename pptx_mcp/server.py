"""MCP server entry point (stdio by default — no network ports, no internet)."""
from __future__ import annotations

import argparse
import functools

from . import ops_charts, ops_inspect, ops_presentation, ops_preview, ops_shapes, ops_tables, ops_text  # noqa: F401
from .compat import Server, ToolError
from .core import TOOLS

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


def build_server():
    server = Server(name="pptx-local", instructions=INSTRUCTIONS)
    for name, fn in TOOLS.items():
        server.add_tool(_expose_errors(fn), name=name, description=fn.__doc__)
    return server


def main() -> None:
    ap = argparse.ArgumentParser(description="Local PowerPoint MCP server (python-pptx)")
    ap.add_argument("--transport", default="stdio", choices=["stdio", "streamable-http"],
                    help="stdio (default) or streamable-http (binds to localhost)")
    ap.add_argument("--port", type=int, default=8765)
    args = ap.parse_args()
    server = build_server()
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
