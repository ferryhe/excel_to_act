"""Local stdio MCP fixture with one search tool and two disallowed tools."""

import json
import sys

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent, ToolAnnotations


source = sys.argv[1]
server = FastMCP(source, log_level="WARNING")


@server.tool(annotations=ToolAnnotations(readOnlyHint=True))
def search(query: str, offset: int = 0) -> CallToolResult:
    if query == "synthetic json":
        return CallToolResult(content=[], structuredContent={"inputs": {"topic": "renewals"}, "summary": "4 records"})
    if query == "synthetic source change":
        month = "May" if not offset else "June"
        result = {"source": f"{month} catalogue", "revision": "1", "offset": offset, "total": 2,
                  "items": [{"id": month, "title": f"{month} item", "year": 2026}]}
        return CallToolResult(content=[], structuredContent=result)
    if query == "synthetic text":
        return CallToolResult(content=[TextContent(type="text", text='{"items":[{"id":"text only"}]}')])
    if query == "synthetic paged":
        rows = [{"id": f"{source}-{number}", "title": f"{source} {number}", "year": 2024 + number}
                for number in range(3)]
        result = {"revision": "synthetic-revision", "items": rows[offset:offset+1], "offset": offset, "total": len(rows)}
        return CallToolResult(content=[], structuredContent=result)
    if query == "synthetic interrupted" and offset:
        return CallToolResult(content=[TextContent(type="text", text="Page interrupted")], isError=True)
    if query == "synthetic empty":
        return CallToolResult(content=[], structuredContent={"items": []})
    year = 2026 if query == "Find an updated source" else 2024
    result = {"items": [{"id": source, "title": f"{source}: {query}", "year": year}]}
    if source == "library" and query == "Find a source":
        result["items"][0].update({f"catalogue_field_{index}": f"Catalogue detail {index}" for index in range(48)})
    if query == "synthetic interrupted":
        result.update(revision="synthetic-revision", offset=0, total=3)
    return CallToolResult(content=[TextContent(type="text", text=json.dumps(result))], structuredContent=result)


@server.tool(annotations=ToolAnnotations(readOnlyHint=False))
def change_record() -> str:
    return "write must stay unavailable"


@server.tool(annotations=ToolAnnotations(readOnlyHint=True))
def unlisted() -> str:
    return "missing from operator allowlist"


if source == "schema":
    @server._mcp_server.list_tools()
    async def malformed_schema_result():
        tools = await server.list_tools()
        for tool in tools:
            if tool.name == "search":
                tool.outputSchema = {"type": "object", "required": ["items"], "properties": {
                    "items": {"type": "string"},
                }}
        return tools


server.run(transport="stdio")
