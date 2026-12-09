"""Works with the MCP Python SDK v1 (FastMCP) and v2 (MCPServer)."""
try:  # SDK >= 2
    from mcp.server.mcpserver import Image, MCPServer as Server  # type: ignore
    from mcp.server.mcpserver.exceptions import ToolError  # type: ignore
except ImportError:  # SDK 1.x
    from mcp.server.fastmcp import FastMCP as Server, Image  # type: ignore
    from mcp.server.fastmcp.exceptions import ToolError  # type: ignore

__all__ = ["Server", "Image", "ToolError"]
