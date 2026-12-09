"""End-to-end through the real MCP protocol (stdio): the server is started as a subprocess exactly like an
agent/client would. Run: python tests/test_mcp_e2e.py"""
import asyncio
import json
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


async def _session(mode, fn):
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client
    params = StdioServerParameters(command=sys.executable, args=["-m", "pptx_mcp", "--mode", mode], cwd=str(ROOT))
    async with stdio_client(params) as (r, w):
        async with ClientSession(r, w) as s:
            await s.initialize()
            return await fn(s)


def _text(res):
    return res.content[0].text


def test_design_mode_tools_and_build_deck():
    out = Path(tempfile.mkdtemp()) / "e2e.pptx"

    async def run(s):
        names = {t.name for t in (await s.list_tools()).tools}
        assert "build_deck" in names and "audit_deck" in names and "add_textbox" not in names
        res = await s.call_tool("build_deck", {"output_path": str(out), "theme": "moderno", "slides": [
            {"layout": "cover", "title": "Teste E2E"},
            {"layout": "kpis", "title": "KPIs", "kpis": [{"value": "10", "label": "a"}, {"value": "20", "label": "b"}]},
            {"layout": "table", "title": "Tabela", "columns": ["A", "B"], "rows": [["x", "1"], ["y", "2"]]}]})
        body = json.loads(_text(res))
        assert body["saved"], body
        audit = json.loads(_text(await s.call_tool("audit_deck", {})))
        assert audit["ok"], audit
        bad = await s.call_tool("slide_bullets", {"title": "x", "points": ["a"] * 9})
        assert bad.is_error and "Split" in _text(bad)
        return True

    assert asyncio.run(_session("design", run))
    assert out.exists()


def test_full_mode_exposes_low_level_tools():
    async def run(s):
        names = {t.name for t in (await s.list_tools()).tools}
        assert {"add_textbox", "set_table_borders", "build_deck"} <= names
        return len(names)

    assert asyncio.run(_session("full", run)) > 60


if __name__ == "__main__":
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn(); print("ok", name)
