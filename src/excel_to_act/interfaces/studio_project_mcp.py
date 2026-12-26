"""Trusted local MCP registrations and the Studio Agent's scoped stdio bridge."""

import argparse
import asyncio
from contextlib import asynccontextmanager
import json
from pathlib import Path
from urllib.error import HTTPError
from urllib.request import ProxyHandler, Request, build_opener

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from mcp.client.streamable_http import streamable_http_client
from mcp.server.fastmcp import Context, FastMCP
from mcp.types import CallToolRequest, CallToolRequestParams, CallToolResult, ClientRequest, ToolAnnotations

from excel_to_act.views.studio_analysis import tool_error, validate_result


@asynccontextmanager
async def _connection(definition):
    transport = (streamable_http_client(definition["url"]) if "url" in definition else
                 stdio_client(StdioServerParameters(command=definition["command"], args=definition.get("args", []))))
    async with transport as streams, ClientSession(*streams[:2]) as session:
        await session.initialize()
        yield session


async def _read_only_tools(session, permitted):
    cursor = None
    while True:
        page = await session.list_tools(cursor=cursor)
        for tool in page.tools:
            if tool.name in permitted and tool.annotations and tool.annotations.readOnlyHint is True:
                yield tool
        cursor = page.nextCursor
        if cursor is None:
            break


async def discover(definitions):
    async def listing(definition):
        try:
            async with asyncio.timeout(5), _connection(definition) as session:
                return {tool.name: {"description": tool.description, "inputSchema": tool.inputSchema}
                        async for tool in _read_only_tools(session, definition["readOnlyTools"])}
        except Exception:
            return None

    return dict(zip(definitions, await asyncio.gather(*(listing(d) for d in definitions.values())), strict=True))


async def call(definition, name, arguments, authorize):
    result = None
    try:
        async with asyncio.timeout(45), _connection(definition) as session:
            async for tool in _read_only_tools(session, definition["readOnlyTools"]):
                if tool.name == name:
                    authorize()
                    # Keep the listed schema and the original error response from this connection.
                    reply = await session.send_request(ClientRequest(CallToolRequest(
                        params=CallToolRequestParams(name=name, arguments=arguments))), CallToolResult)
                    result = validate_result(reply.model_dump(mode="json", by_alias=True, exclude_none=True),
                                             tool.outputSchema)
                    break
    except Exception as exc:
        if isinstance(exc, PermissionError):
            raise
        return tool_error("项目查询未完成。请确认授权和 MCP 服务状态后重试。")
    if result is None:
        raise PermissionError("MCP 服务没有当前获准的只读工具。")
    return result


def make_bridge(port, context, grant, capture=None):
    bridge = FastMCP("studio-project", log_level="WARNING")
    loopback = build_opener(ProxyHandler({}))

    @bridge.tool(annotations=ToolAnnotations(readOnlyHint=True))
    def query_project_tool(tool: str, arguments: dict, ctx: Context) -> CallToolResult:
        """Call one listed read-only tool for the current project using service-id/tool-name."""
        body = {"context": context, "tool": tool, "arguments": arguments}
        if capture:
            body.update(capture=capture, callId=ctx.request_id)
        request = Request(f"http://127.0.0.1:{port}/api/project-query",
                          data=json.dumps(body).encode(),
                          headers={"Authorization": f"Bearer {grant}", "Content-Type": "application/json"})
        try:
            with loopback.open(request, timeout=50) as response:
                return CallToolResult.model_validate(json.load(response))
        except HTTPError as exc:
            raise ValueError(json.load(exc)["error"]) from exc

    return bridge


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("binding", type=Path)
    binding = json.loads(parser.parse_args().binding.read_bytes())
    make_bridge(*binding).run(transport="stdio")
