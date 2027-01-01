"""Standalone Studio manifests and project-scoped read-only tools."""

import asyncio
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
from pathlib import Path
import sys
from threading import Thread

import pytest

from excel_to_act.views import studio_codex
from excel_to_act.views.studio_live import Studio
from excel_to_act.views.studio_server import make_server
from test_studio_approvals import _project


def write_config(tmp_path, name="research", **changes):
    root = tmp_path / name
    root.mkdir(exist_ok=True)
    path = root / "studio.json"
    path.write_text(json.dumps({
        "version": 1, "mcpServers": ["library", "notes"],
        "categories": [{"id": "sources", "title": "Sources"}, {"id": "review", "title": "Review"}],
        "steps": [{"id": "find", "title": "Find", "category": "sources", "tools": ["library/search"]},
                  {"id": "compare", "title": "Compare", "category": "review", "after": ["find"],
                   "tools": ["notes/search"], "artifacts": ["summary.md"]}],
        "views": {"library/search": {"component": "table", "rows": "items", "key": "id", "columns": ["title"]}},
    } | changes), encoding="utf-8")
    return path


def test_discovery_is_standalone_and_navigation_does_not_supply_progress(tmp_path):
    config = write_config(tmp_path)
    (config.parent / "summary.md").write_text("Evidence", encoding="utf-8")
    studio = Studio(tmp_path, "research")
    assert studio.list_projects() == ["research"]
    project = studio.page()["projectContext"]
    assert project["project"] == "research"
    assert [x["id"] for x in project["categories"]] == ["sources", "review"]
    assert [x["id"] for x in project["steps"]] == ["find", "compare"]
    assert project["steps"][1]["after"] == ["find"]
    assert project["steps"][1]["artifacts"] == [{"path": "summary.md", "available": True}]
    assert project["steps"][1]["status"] == "navigation"
    assert project["tools"]["notes/search"]["available"] is False
    assert project["views"]["library/search"]["columns"] == ["title"]


@pytest.mark.parametrize(("mutate", "location"), [
    (lambda rows: rows[1].update(id="find"), "steps[1].id"),
    (lambda rows: rows[1].update(after=["absent"]), "steps[1].after[0]"),
    (lambda rows: rows[0].update(after=["compare"]), "steps[1].after[0]"),
    (lambda rows: rows[0].update(artifacts=["../summary.md"]), "steps[0].artifacts[0]"),
])
def test_invalid_config_remains_the_selected_project(tmp_path, mutate, location):
    config = write_config(tmp_path)
    content = json.loads(config.read_text(encoding="utf-8"))
    mutate(content["steps"])
    config.write_text(json.dumps(content), encoding="utf-8")
    studio = Studio(tmp_path)
    page = studio.page("research")
    assert page["live"]["project"] == "research"
    assert not page["stages"]
    assert location in page["projectContext"]["error"]


@pytest.fixture
def registry(tmp_path):
    pytest.importorskip("mcp")
    fixture = Path(__file__).parent / "fixtures" / "studio_project_mcp.py"
    path = tmp_path / "registry.json"
    path.write_text(json.dumps({"version": 1, "servers": {name: {
        "command": sys.executable, "args": [str(fixture), name], "readOnlyTools": ["search", "change_record"],
    } for name in ("library", "notes")}}), encoding="utf-8")
    return path


@contextmanager
def loopback(projects, registry, **options):
    with make_server(projects, "research", chat_mcp=True, mcp_registry=registry, **options) as server:
        thread = Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            yield server
        finally:
            server.shutdown()
            thread.join()


def bridge_query(tmp_path, binding, ref, arguments):
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    config = tmp_path / "agent-binding.json"
    config.write_text(json.dumps(binding), encoding="utf-8")

    async def run():
        params = StdioServerParameters(command=sys.executable,
            args=["-m", "excel_to_act.interfaces.studio_project_mcp", str(config)],
            env={"PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src")})
        async with stdio_client(params) as pair, ClientSession(*pair) as session:
            await session.initialize()
            tools = (await session.list_tools()).tools
            assert [tool.name for tool in tools] == ["query_project_tool"]
            assert tools[0].annotations.readOnlyHint is True
            return await session.call_tool("query_project_tool", {"tool": ref, "arguments": arguments})

    return asyncio.run(run())


def test_standalone_tools_require_project_grant_and_current_registry(tmp_path, registry, monkeypatch):
    services = json.loads(registry.read_text(encoding="utf-8"))
    config = write_config(tmp_path)
    spec = json.loads(config.read_text(encoding="utf-8"))
    spec["steps"][0]["tools"] += ["library/change_record", "library/unlisted"]
    config.write_text(json.dumps(spec), encoding="utf-8")
    studio = Studio(tmp_path, mcp_registry=registry)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *args, **kwargs: studio)

    with loopback(tmp_path, registry) as server:
        context = studio.page("research")["projectContext"]
        assert context["tools"]["library/search"]["available"] is True
        assert context["tools"]["library/change_record"]["available"] is False
        assert context["tools"]["library/unlisted"]["available"] is False
        body = {"project": "research", "context": context["id"]}
        assert bridge_query(tmp_path, (server.server_port, context["id"], "invalid-grant"),
                            "library/search", {"query": "sample"}).isError

        bindings = []

        def model(task, *, response_schema, project_tools):
            assert task["projectContext"] == context
            assert task["step"] == "find"
            bindings.append(project_tools)
            return {"answer": "Sample"}

        monkeypatch.setattr(studio_codex, "_invoke", model)
        studio.post("project-chat", {**body, "step": "find", "message": "Find sample"})
        assert bindings[-1] is None
        studio.post("project-access", {**body, "enabled": True})
        studio.post("project-chat", {**body, "step": "find", "message": "Now query"})
        old = bindings[-1]
        for service in ("library", "notes"):
            reply = bridge_query(tmp_path, old, f"{service}/search", {"query": "sample"})
            assert not reply.isError, reply.content
            assert reply.structuredContent["items"][0]["id"] == service
        assert bridge_query(tmp_path, old, "library/change_record", {}).isError
        assert bridge_query(tmp_path, old, "library/unlisted", {}).isError
        assert bridge_query(tmp_path, old, "other/search", {}).isError
        studio.post("project-access", {**body, "enabled": False})
        assert bridge_query(tmp_path, old, "library/search", {"query": "sample"}).isError
        studio.post("project-access", {**body, "enabled": True})
        studio.post("project-chat", {**body, "step": "find", "message": "Use new grant"})
        assert bindings[-1] != old
        services["servers"].pop("notes")
        registry.write_text(json.dumps(services), encoding="utf-8")
        assert bridge_query(tmp_path, bindings[-1], "notes/search", {"query": "sample"}).isError


def test_internal_mcp_callbacks_bypass_ambient_http_proxy(tmp_path, registry, monkeypatch):
    from mcp.server.fastmcp.exceptions import ToolError

    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.interfaces.studio_project_mcp import discover, make_bridge

    class RejectingProxy(BaseHTTPRequestHandler):
        def do_POST(self):
            forwarded.append(self.path)
            self.send_error(502)

    _project(tmp_path)
    write_config(tmp_path)
    studio = Studio(tmp_path, mcp_registry=registry)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *args, **kwargs: studio)
    bindings = []

    def model(task, *, response_schema, project_tools):
        bindings.append(project_tools)
        return {"answer": "Sample"}

    monkeypatch.setattr(studio_codex, "_invoke", model)
    forwarded = []
    with loopback(tmp_path, registry) as server, ThreadingHTTPServer(("127.0.0.1", 0), RejectingProxy) as proxy:
        thread = Thread(target=proxy.serve_forever, daemon=True)
        thread.start()
        try:
            manifest = studio.page("demo")["live"]["manifest"]
            grant = studio.post("chat-mcp", {"project": "demo", "manifest": manifest, "enabled": True})["grant"]
            excel = make_mcp(tmp_path, "demo", port=server.server_port, expected_manifest=manifest, studio_grant=grant)
            context = studio.page("research")["projectContext"]
            body = {"project": "research", "context": context["id"]}
            studio.post("project-access", {**body, "enabled": True})
            studio.post("project-chat", {**body, "step": "find", "message": "Find sample"})
            bridge = make_bridge(*bindings[-1])

            monkeypatch.delenv("no_proxy", raising=False)
            monkeypatch.delenv("NO_PROXY", raising=False)
            monkeypatch.delenv("http_proxy", raising=False)
            monkeypatch.setenv("HTTP_PROXY", f"http://127.0.0.1:{proxy.server_port}")
            results = []
            for mcp, tool, args in ((excel, "inspect_workbook", {"sheet": "Model", "columns": 2, "rows": 1}),
                                    (bridge, "query_project_tool", {"tool": "notes/search", "arguments": {"query": "sample"}})):
                try:
                    results.append(asyncio.run(mcp.call_tool(tool, args)))
                except ToolError as exc:
                    results.append(str(exc))
            assert not forwarded, (forwarded, results)
            assert results[0][1]["cells"][1]["formula"] == "=A1*2"
            assert results[1].structuredContent["items"][0]["title"] == "notes: sample"
            _, order = asyncio.run(excel.call_tool("recommend_batch_order", {}))
            assert order["reason_code"] == "missing"
            studio.post("chat-mcp", {"project": "demo", "manifest": manifest, "enabled": False, "grant": grant})
            with pytest.raises(ToolError, match="未授权"):
                asyncio.run(excel.call_tool("recommend_batch_order", {}))
            assert not forwarded
            upstream = f"http://127.0.0.1:{server.server_port}/fixture-upstream"
            assert asyncio.run(discover({"configured": {"url": upstream, "readOnlyTools": ["search"]}})) == {
                "configured": None}
            assert forwarded == [upstream]
        finally:
            proxy.shutdown()
            thread.join()


def test_studio_projects_switch_reopen_restart_in_browser(tmp_path, registry, monkeypatch):
    engine = pytest.importorskip("playwright.sync_api")
    from mcp.server.fastmcp.exceptions import ToolError

    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.views.studio_conversation import Conversations
    from excel_to_act.views.studio_drafts import record_display
    from test_studio_conversation import SimulatedApp

    workflow_root = _project(tmp_path)
    config = write_config(tmp_path)
    (config.parent / "summary.md").write_text("Research artifact", encoding="utf-8")
    (config.parent / "source.md").write_text("Source before the comparison", encoding="utf-8")
    stored = json.loads(config.read_text(encoding="utf-8"))
    stored["steps"][0]["artifacts"] = ["source.md"]
    config.write_text(json.dumps(stored), encoding="utf-8")
    grants = []
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda _: app)

    post = Studio.post

    def post_with_translation_fixture(studio, operation, body):
        # The research fixture has no workflow for the translation endpoint to open.
        if operation == "translate" and body["project"] == "research":
            body = {**body, "project": "demo"}
        return post(studio, operation, body)

    monkeypatch.setattr(Studio, "post", post_with_translation_fixture)

    def model(task, *, response_schema, **kwargs):
        if "translations" in response_schema["properties"]:
            return {"translations": task["texts"]}
        assert task["task"] == "studio-project-question"
        assert task["projectContext"]["project"] == "research"
        project_tools = kwargs["project_tools"]
        grants.append(project_tools)
        if not project_tools:
            return {"answer": "Query permission is off"}
        ref = task["message"] + "/search"
        reply = bridge_query(tmp_path, project_tools, ref, {"query": "real query"})
        assert not reply.isError, reply.content
        return {"answer": reply.structuredContent["items"][0]["title"]}

    monkeypatch.setattr(studio_codex, "_invoke", model)
    password = "a local Studio test password"
    with ThreadPoolExecutor(max_workers=1) as checks, engine.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": password},
                                viewport={"width": 1440, "height": 900})
        page.set_default_timeout(20_000)
        errors = []
        page.on("pageerror", lambda exc: errors.append(str(exc)))

        def ask(ref, result):
            page.fill("#codex-input", ref)
            if not page.locator("#chat-options").evaluate("menu => menu.open"):
                page.click("#chat-options summary")
            with page.expect_request(lambda req: req.url.endswith("/api/conversation") and req.method == "POST"
                                     and req.post_data_json["action"] == "start") as sent:
                page.click("#conversation-cli")
            request_id = sent.value.post_data_json["request"]
            answer = page.locator(f'[data-conversation-request="{request_id}"] .assistant')
            answer.locator(f'[data-feedback="{result}"]').scroll_into_view_if_needed()
            engine.expect(answer).to_contain_text(result, timeout=20_000)
            page.click("#chat-options summary")

        def denied(binding, ref):
            reply = checks.submit(bridge_query, tmp_path, binding, ref, {"query": "old"}).result()
            assert reply.isError

        with loopback(tmp_path, registry, password=password) as server:
            port = server.server_port
            base = f"http://127.0.0.1:{port}/"
            locator_service = make_mcp(tmp_path, "demo", port=port)
            _, display = checks.submit(asyncio.run, locator_service.call_tool("display_artifact", {"view": "excel"})).result()
            record_display(workflow_root, "Open the workbook", f"[Workbook from Agent]({display['url']})")
            page.goto(base)
            assert not errors
            engine.expect(page.locator("#steps button")).to_have_count(2)
            assert [button.inner_text() for button in page.locator("#steps button").all()] == ["Find", "Compare"]
            page.click('[data-project-step="compare"]')
            engine.expect(page.locator("#project-step")).to_contain_text("Find")
            engine.expect(page.locator("#project-step-category")).to_contain_text("Review")
            stored["steps"][1]["category"] = "sources"
            config.write_text(json.dumps(stored), encoding="utf-8")
            page.click("#reopen-project")
            engine.expect(page.locator("#project-step-category")).to_contain_text("Sources")
            engine.expect(page.locator("#steps button")).to_have_text(["Find", "Compare"])
            page.click('[data-project-artifact="summary.md"]')
            result = page.locator('[data-workspace-view="file"]')
            engine.expect(result).to_contain_text("Research artifact")
            page.click("#chat-options summary")
            engine.expect(page.locator("#chat-mcp")).not_to_be_checked()
            ask("library", "Query permission is off")
            engine.expect(result).to_contain_text("Research artifact")
            page.check("#chat-mcp")
            ask("library", "library: real query")
            with page.expect_response(lambda reply: reply.url.endswith("/api/translate")
                                      and "notes: real query" in reply.request.post_data_json["texts"]) as translation:
                ask("notes", "notes: real query")
            reply = translation.value
            assert reply.ok, reply.json()
            assert reply.json()["translations"] == reply.request.post_data_json["texts"]
            assert "仅供导航" in page.locator("#project-step").inner_text()
            first = grants[-1]
            page.fill("#codex-input", "Find source from the comparison step")
            page.click('#codex-form button[value="chat"]')
            thread, turn, _ = app.started.get(timeout=5)
            name = next(row["name"] for row in app.threads[thread]["tools"]
                        if row["description"].startswith("library/search:"))
            app.event(thread, turn, "item/tool/call", rpc_id=29, callId="29", tool=name,
                      arguments={"query": "fixture"})
            assert app.tool_replies.get(timeout=8)["result"]["success"]
            app.finish(thread, turn, "Found a source")
            page.locator("#codex-messages").get_by_role("link", name="Sources · Find").last.click()
            engine.expect(page.locator("#browse-step h3")).to_have_text("Find")
            engine.expect(page.locator("#browse-step")).to_contain_text("Sources")
            engine.expect(result).to_contain_text("Research artifact")
            page.locator('[data-browse-mode="directory"]').click()
            sources = page.locator('[data-directory-category="sources"]')
            engine.expect(sources).to_have_attribute("open", "")
            sources.get_by_role("button", name="source.md").click()
            engine.expect(result.filter(has_text="Source before the comparison")).to_be_visible()
            page.locator('[data-workspace-action="close"]').last.click()
            page.locator('[data-browse-mode="steps"]').click()

            (workflow_root.parent / "studio.json").write_text("{broken", encoding="utf-8")
            page.select_option("#project-select", "demo")
            engine.expect(page.locator("#steps button")).to_have_count(8)
            assert page.locator("[data-project-step]").count() == 0
            assert result.count() == 0
            page.locator('[data-browse-mode="directory"]').click()
            files = page.locator('[data-directory-category="workbook"]')
            files.locator("summary").click()
            files.get_by_role("button", name="工作簿与提取 · Excel").click()
            workbook = page.locator('[data-workspace-view="excel"]')
            engine.expect(workbook.locator("[data-workspace-version]")).to_contain_text(display["artifact"]["path"])
            engine.expect(workbook.get_by_role("table", name="工作表单元格")).to_contain_text("10")
            excel_reads = []
            page.on("request", lambda req: excel_reads.append(req.url) if req.url.endswith("/api/excel") else None)
            page.locator("#studio-language").click()
            engine.expect(workbook.get_by_role("table", name="Worksheet cells")).to_contain_text("10")
            engine.expect(workbook.get_by_role("button", name="Open Excel selection tools")).to_be_visible()
            page.locator("#studio-language").click()
            engine.expect(workbook.get_by_role("table", name="工作表单元格")).to_contain_text("10")
            assert not excel_reads
            agent_link = page.get_by_role("button", name="Workbook from Agent", exact=True)
            if not agent_link.is_visible():
                page.locator("#chat-history").click()
            agent_link.click()
            engine.expect(workbook).to_have_count(1)
            page.locator('[data-workspace-action="close"]').click()
            page.locator('[data-browse-mode="steps"]').click()
            denied(first, "library/search")
            page.click("#chat-options summary")
            page.check("#chat-mcp")
            engine.expect(page.locator("#chat-mcp")).to_be_enabled()
            grant = page.evaluate("sessionStorage.getItem(mcpKey)")
            manifest = page.evaluate("live.manifest")
            page.reload()
            page.click("#chat-options summary")
            engine.expect(page.locator("#chat-mcp")).to_be_checked()
            excel_mcp = make_mcp(tmp_path, "demo", port=port, studio_grant=grant, expected_manifest=manifest)
            checks.submit(asyncio.run, excel_mcp.call_tool("inspect_workbook", {})).result()
            page.go_back()
            engine.expect(page.locator("#main h1")).to_have_text("Compare")
            engine.expect(page.locator("#project-select")).to_have_value("research")
            with pytest.raises(ToolError, match="未授权"):
                checks.submit(asyncio.run, excel_mcp.call_tool("inspect_workbook", {})).result()
            page.go_forward()
            engine.expect(page.locator("#project-select")).to_have_value("demo")
            if not page.locator("#chat-options").evaluate("menu => menu.open"):
                page.click("#chat-options summary")
            engine.expect(page.locator("#chat-mcp")).not_to_be_checked()
            page.check("#chat-mcp")
            engine.expect(page.locator("#chat-mcp")).to_be_enabled()
            direct_grant = page.evaluate("sessionStorage.getItem(mcpKey)")
            direct_mcp = make_mcp(tmp_path, "demo", port=port, studio_grant=direct_grant, expected_manifest=manifest)
            checks.submit(asyncio.run, direct_mcp.call_tool("inspect_workbook", {})).result()
            page.goto(base + "?project=research")
            engine.expect(page.locator("#main h1")).to_have_text("Compare")
            with pytest.raises(ToolError, match="未授权"):
                checks.submit(asyncio.run, direct_mcp.call_tool("inspect_workbook", {})).result()
            engine.expect(result).to_contain_text("Research artifact")
            page.locator('[data-workspace-action="home"]').click()
            page.click("#chat-options summary")
            engine.expect(page.locator("#chat-mcp")).not_to_be_checked()
            page.check("#chat-mcp")
            ask("notes", "notes: real query")
            previous = grants[-1]

            stored["steps"][1]["title"] = "Check sources"
            stored["categories"][1]["title"] = "Analysis"
            stored["steps"][1]["tools"] = ["library/search"]
            stored["steps"].append({"id": "archive", "title": "Archive", "category": "sources"})
            stored["mcpServers"] = ["library"]
            config.write_text(json.dumps(stored), encoding="utf-8")
            page.click("#reopen-project")
            engine.expect(page.locator("#main h1")).to_have_text("Check sources")
            engine.expect(page.locator("[data-category=review] h3")).to_have_text("Analysis")
            engine.expect(page.locator("#origin h3")).to_have_text(["Sources", "Analysis"])
            engine.expect(page.locator("#steps button")).to_have_text(["Find", "Check sources", "Archive"])
            engine.expect(page.locator("#project-step")).to_contain_text("library/search")
            assert "notes/search" not in page.locator("#project-step").inner_text()
            denied(previous, "notes/search")

        with loopback(tmp_path, registry, password=password, port=port):
            page.reload()
            engine.expect(page.locator("#main h1")).to_have_text("Check sources")
            engine.expect(result).to_be_hidden()
            page.click("#chat-options summary")
            engine.expect(page.locator("#chat-mcp")).not_to_be_checked()
            denied(previous, "library/search")

            services = json.loads(registry.read_text(encoding="utf-8"))
            services["servers"]["library"]["command"] = str(tmp_path / "offline-program")
            registry.write_text(json.dumps(services), encoding="utf-8")
            stored["steps"][1]["tools"] = ["notes/search"]
            stored["mcpServers"].append("notes")
            config.write_text(json.dumps(stored), encoding="utf-8")
            page.click("#reopen-project")
            page.click('[data-project-step="find"]')
            engine.expect(page.locator("#project-step")).to_contain_text("服务离线")
            page.click('[data-project-step="compare"]')
            engine.expect(page.locator("#project-step")).to_contain_text("notes/search · 可用")
            for width in (1024, 800):
                page.set_viewport_size({"width": width, "height": 900})
                engine.expect(page.locator("#model-caption")).to_be_visible()
                engine.expect(page.locator('#origin [data-category="sources"] h3')).to_be_visible()
                engine.expect(page.locator('#origin [data-category="review"] h3')).to_be_visible()
                engine.expect(page.locator('#steps [data-project-step="find"] small')).to_be_visible()
            page.set_viewport_size({"width": 1440, "height": 900})
            page.click('[data-project-artifact="summary.md"]')
            engine.expect(result).to_contain_text("Research artifact")
            page.locator('[data-workspace-action="home"]').click()

            services["servers"]["library"] = {"url": "http://[::1:8801/mcp", "readOnlyTools": ["search"]}
            registry.write_text(json.dumps(services), encoding="utf-8")
            page.click("#reopen-project")
            engine.expect(page.locator("#main [role=alert]")).to_contain_text("registry.json.servers.library.url")
            page.click('[data-project-step="find"]')
            engine.expect(page.locator("#project-step")).to_contain_text("library/search · 服务配置有误")
            page.click('[data-project-step="compare"]')
            engine.expect(page.locator("#project-step")).to_contain_text("notes/search · 可用")
            page.click("#chat-options summary")
            page.check("#chat-mcp")
            ask("notes", "notes: real query")

            stored["steps"][1]["id"] = "find"
            config.write_text(json.dumps(stored), encoding="utf-8")
            page.click("#reopen-project")
            engine.expect(page.locator("#main [role=alert]")).to_contain_text("steps[1].id")
            assert page.locator("#steps button").count() == 0
            assert page.locator("#project-select").input_value() == "research"
        assert not errors
        browser.close()
