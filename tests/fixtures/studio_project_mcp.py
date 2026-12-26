"""Local stdio MCP fixture with one search tool and two disallowed tools."""

import json
import sys

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent, ToolAnnotations


source = sys.argv[1]
server = FastMCP(source, log_level="WARNING")


@server.tool(annotations=ToolAnnotations(readOnlyHint=True))
def search(query: str) -> CallToolResult:
    result = {"items": [{"id": source, "title": f"{source}: {query}", "year": 2024}]}
    return CallToolResult(content=[TextContent(type="text", text=json.dumps(result))], structuredContent=result)


@server.tool(annotations=ToolAnnotations(readOnlyHint=False))
def change_record() -> str:
    return "write must stay unavailable"


@server.tool(annotations=ToolAnnotations(readOnlyHint=True))
def unlisted() -> str:
    return "missing from operator allowlist"


server.run(transport="stdio")
