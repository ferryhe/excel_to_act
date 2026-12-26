import asyncio
import json
from pathlib import Path
from queue import Queue
import re
import sys
from threading import Event
from time import monotonic, sleep
from uuid import uuid4

import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_codex, studio_inputs
from excel_to_act.views.studio_analysis import page_group, plan_views, result_view, same_pages, validate_result
from excel_to_act.views.studio_conversation import Conversations
from test_studio import studio_workflow  # noqa: F401
from test_studio_approvals import _project
from test_studio_conversation import SimulatedApp, _bind, _start, _wait
from test_studio_live import reconciliation_client, reconciliation_server
from test_studio_matrix_native import scalar_model  # noqa: F401
from test_studio_projects import registry, write_config  # noqa: F401


def test_analysis_uses_only_exact_mapped_structured_values():
    views = {"library/search": {"component": "table", "rows": "items", "key": "id", "columns": ["year"]}}
    data = {"items": [{"id": "first", "title": "Shared title", "year": 2026},
                      {"id": "second", "title": "Shared title", "year": 2025}]}
    result = {"structuredContent": data, "content": [{"type": "text", "text": "old answer"}]}
    first = result_view("library/search", result, views)
    assert first["component"] == "table" and first["columns"] == ["year"] and first["key"] == "id"
    assert first["data"] == data
    assert result_view("notes/search", result, views)["columns"] == ["id", "title", "year"]
    assert result_view("library/search", {"content": [{"type": "text", "text": '{"items":[]}'}]},
                       views)["component"] == "text"
    data["items"][1]["id"] = "first"
    assert result_view("library/search", result, views)["reason"] == "invalidFields"
    raw = {"inputs": {"topic": "renewals"}, "summary": "4 records"}
    evidence = {"resultId": "evidence", "view": {"component": "json"}, "result": {"structuredContent": raw}}
    assert plan_views([{"result": "evidence", "component": "json", "key": "renewals"}], [evidence]) == [
        {"result": "evidence"}]


def test_failures_and_empty_results_are_distinct():
    schema = {"type": "object", "required": ["items"], "properties": {"items": {"type": "array"}}}
    error = validate_result({"structuredContent": {"items": False}}, schema)
    assert error["isError"] and error["reason"] == "invalidOutput" and "structuredContent" not in error
    error = validate_result({"structuredContent": {"items": []}}, {"type": "missing-type"})
    assert error["isError"] and error["reason"] == "invalidSchema"
    original = {"isError": True, "structuredContent": {"items": []}, "content": [{"type": "text", "text": "offline"}]}
    assert result_view("notes/search", original, {}) == {"component": "error", "reason": "toolError", "text": "offline"}
    assert result_view("notes/search", {"structuredContent": {"items": []}}, {})["component"] == "table"
    assert result_view("library/search", {"structuredContent": {"items": []}},
                       {"library/search": {"component": "missing"}})["reason"] == "unknownComponent"


def test_paging_refuses_changed_revision_total_or_record_position():
    def page(offset=0, total=4, key=7, version="r1", source="May catalogue"):
        return {"view": {"component": "table", "key": "id", "rows": "items", "version": version},
                "result": {"structuredContent": {"items": [{"id": key}], "offset": offset, "total": total,
                                                 "source": source}}}

    assert same_pages(page(), page(offset=1, key=8))
    assert not same_pages(page(), page(offset=1, key=8, version="r2"))
    assert not same_pages(page(), page(offset=1, key=8, total=5))
    assert not same_pages(page(), page(offset=1))
    assert not same_pages(page(), page(offset=1, key=8, source="June catalogue"))


def test_versionless_table_rejects_an_impossible_range_and_retains_rows():
    raw = {"items": [{"id": "document", "title": "Source", "year": 2026}], "offset": 0, "total": 0}
    rule = {"library/search": {"component": "table", "rows": "items", "columns": ["title", "year"], "key": "id"}}
    view = result_view("library/search", {"structuredContent": raw}, rule)
    assert view == {"component": "json", "reason": "invalidRange", "data": raw}


def test_current_and_exact_scenarios_use_the_same_verified_source_group():
    current = {"component": "scenarios", "version": "a1", "data": {
        "source": "submitted", "offset": 0, "total": 2, "inputs": [{"address": "Model!A1", "base": 4, "name": "X"}],
        "cases": [{"id": "base", "values": {}}]}}
    exact = {**current, "data": {**current["data"], "inputs": [
        {**current["data"]["inputs"][0], "enabled": True, "options": []}]}}
    ref, explicit = "excel_to_act/read_scenarios", {"source": "submitted", "revision": 2, "expected_sha": "a1"}
    assert page_group(ref, {"source": "submitted"}, current) == page_group(ref, explicit, exact)
    assert same_pages({"view": current, "result": {"structuredContent": current["data"]}},
                      {"view": exact, "result": {"structuredContent": exact["data"]}})


def test_real_project_mcp_schema_and_page_failures_preserve_other_results(tmp_path, registry, monkeypatch):  # noqa: F811
    pytest.importorskip("mcp")
    from excel_to_act.views.studio_live import Studio

    config = write_config(tmp_path)
    operator = json.loads(registry.read_text(encoding="utf-8"))
    operator["servers"]["notes"]["args"][-1] = "schema"
    registry.write_text(json.dumps(operator), encoding="utf-8")
    spec = json.loads(config.read_text(encoding="utf-8"))
    spec["views"]["notes/search"] = {"component": "unavailable"}
    config.write_text(json.dumps(spec), encoding="utf-8")
    studio = Studio(tmp_path, mcp_registry=registry)
    studio.project_sessions.port = 1
    binding = _bind(studio, "research")
    studio.post("project-access", {**binding, "enabled": True})
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    question = _start(studio, binding, "Read all evidence")
    thread, turn, _ = app.started.get(timeout=6)
    names = {spec["description"].split(":", 1)[0]: spec["name"] for spec in app.threads[thread]["tools"]}
    for number, (ref, search) in enumerate((("library/search", "synthetic paged"), ("notes/search", "bad schema"),
                                        ("library/search", "synthetic interrupted"), ("library/search", "synthetic text"),
                                        ("library/search", "synthetic empty"), ("library/search", "synthetic source change"))):
        app.event(thread, turn, "item/tool/call", rpc_id=number, callId=str(number), tool=names[ref],
                  arguments={"query": search})
        reply = app.tool_replies.get(timeout=8)["result"]
        assert reply["success"] is (ref != "notes/search")
    body = {**binding, "request": question["request"], "action": "analysis"}
    data = studio.post("conversation", body)
    assert data["status"] == "running"
    page, error, interrupted, plain, empty, source = data["results"]
    assert page["data"]["items"][0]["id"] == "library-0"
    assert (error["component"], error["reason"]) == ("error", "invalidOutput") and "data" not in error
    assert plain["component"] == "text" and "text only" in plain["text"]
    assert empty["component"] == "table" and not empty["data"]["items"]
    app.finish(thread, turn, "Interpretation")
    _wait(studio, question, lambda row: row["status"] == "completed")
    more = {**body, "action": "analysis-more", "known": [item["resultId"] for item in data["results"]]}
    second = studio.post("conversation", {**more, "result": page["resultId"]})["results"][0]
    assert second["data"]["items"][0]["id"] == "library-1"
    problem = studio.post("conversation", {**more, "result": interrupted["resultId"]})
    assert problem["reason"] == "pageInterrupted"
    mismatch = studio.post("conversation", {**more, "result": source["resultId"]})
    assert mismatch["reason"] == "versionMismatch"
    results = studio.post("conversation", body)["results"]
    assert not any(result.get("data", {}).get("source") == "June catalogue" for result in results)
    assert studio.post("conversation", body)["results"][0] == page
    studio.post("project-access", {**binding, "enabled": False})
    with pytest.raises(PermissionError):
        studio.post("conversation", body)
    old_context = body["context"]
    studio.post("project-close", {**body, "context": old_context})
    opened = _bind(studio, "research")
    assert opened["context"] != old_context
    studio.post("project-access", {**opened, "enabled": True})
    assert studio.post("conversation", {**body, **opened})["expired"]
    studio.conversations.close()


def _stdio(args, calls):
    pytest.importorskip("mcp")
    from mcp import ClientSession, StdioServerParameters
    from mcp.client.stdio import stdio_client

    async def run():
        params = StdioServerParameters(command=sys.executable, args=args,
                                       env={"PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src")})
        async with stdio_client(params) as pair, ClientSession(*pair) as session:
            await session.initialize()
            for name, arguments in calls:
                yield await session.call_tool(name, arguments)

    async def results():
        return [result async for result in run()]

    return asyncio.run(results())


def test_cli_analysis_records_real_authorized_excel_stdio_and_skips_native_run(tmp_path, monkeypatch):
    root = _project(tmp_path)
    before = (root / workflow.MANIFEST_NAME).read_bytes()
    calls = Queue()

    def model(task, *, response_schema, excel_tools=None, project_tools=None, capture=None):
        assert "analysis" in response_schema["properties"] and project_tools is None
        workbook, port, manifest, grant = excel_tools
        grant_file = tmp_path / "grant"
        grant_file.write_text(grant, encoding="utf-8")
        capture_file = tmp_path / "capture"
        capture_file.write_text(capture, encoding="utf-8")
        config = studio_codex._mcp_config(workbook, port, manifest, grant_file, capture_file)
        import tomllib

        args = tomllib.loads(config)["mcp_servers"]["excel_to_act"]["args"]
        raw, missing = _stdio(args, [("inspect_workbook", {"sheet": "Model", "rows": 1, "columns": 2}),
                                     ("read_reconciliation", {"target": "GP"})])
        calls.put((raw, missing))
        result = raw.content[-1].text.removeprefix("Studio evidence reference: ")
        return {"action": "answer", "answer": "只读说明", "inputs": [], "outputs": [], "instruction": "",
                "analysis": [{"result": result, "component": "cells", "key": ""}]}

    def unexpected(*args, **kwargs):
        pytest.fail("A read-only dependency question cannot run input recommendation.")

    monkeypatch.setattr(studio_codex, "_invoke", model)
    monkeypatch.setattr(studio_inputs, "recommendation_intent", unexpected)
    monkeypatch.setattr(studio_inputs, "recommend", unexpected)
    with reconciliation_server(tmp_path, "demo", chat_mcp=True) as server:
        fetch, data = reconciliation_client(server, "demo")
        binding = {key: data["live"][key] for key in ("project", "manifest", "version")}
        status, _, body = fetch("/api/chat-mcp", {**binding, "enabled": True})
        assert status == 200
        grant = json.loads(body)["grant"]
        request = str(uuid4())
        payload = {**binding, "stage": 3, "fingerprint": data["fingerprint"], "request": request, "useMcp": True,
                   "mcpGrant": grant, "action": "start", "transport": "cli", "conversation": True,
                   "message": "哪些输入影响 GP？依据在哪？"}
        assert fetch("/api/conversation", payload)[0] == 200
        raw, missing = calls.get(timeout=15)
        assert not raw.isError and raw.structuredContent["cells"][1]["formula"] == "=A1*2"
        assert "Studio evidence reference:" in raw.content[-1].text
        assert missing.isError
        analysis = {**payload, "action": "analysis"}
        deadline = monotonic() + 10
        while True:
            status, _, body = fetch("/api/conversation", analysis)
            assert status == 200, body
            reply = json.loads(body)
            if reply.get("status") == "completed":
                break
            assert monotonic() < deadline, reply
            sleep(0.04)
        cells, error = reply["results"]
        assert cells["component"] == "cells" and error["reason"] == "toolError"
        assert cells["links"] and cells["data"] == raw.structuredContent
        assert reply["choices"] == [{"result": cells["resultId"]}]
        analysis["known"] = [row["resultId"] for row in reply["results"]]
        assert json.loads(fetch("/api/conversation", analysis)[2])["results"] == []
        assert fetch("/api/chat-mcp", {**binding, "enabled": False, "grant": grant})[0] == 200
        assert fetch("/api/conversation", analysis)[0] == 403
        rotated = json.loads(fetch("/api/chat-mcp", {**binding, "enabled": True})[2])["grant"]
        expired = json.loads(fetch("/api/conversation", {**analysis, "known": [], "mcpGrant": rotated})[2])
        assert expired["expired"] and expired["results"] == []
    assert (root / workflow.MANIFEST_NAME).read_bytes() == before


def test_real_stdio_reads_only_verified_saved_reconciliation(tmp_path):
    from studio_reconciliation_fixture import create_fixture

    root, revision, _, _ = create_fixture(tmp_path / "project")
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    args = ["-m", "excel_to_act.interfaces.cli", "mcp", "--projects", str(tmp_path), "--project", "project"]
    choices, result = _stdio(args, [("read_reconciliation", {}),
                                    ("read_reconciliation", {"target": "CurrentCharge", "case_id": "increased"})])
    assert not choices.isError and choices.structuredContent["caseIds"] == ["saved", "increased", "combined"]
    assert not result.isError, result.content
    data = result.structuredContent
    assert data["report_sha"] == revision["artifact"]["json_sha256"]
    assert data["rows"][0]["target"] == "CurrentCharge"
    assert data["rows"][0]["excel"] == data["rows"][0]["python"]
    assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest


def test_select_upstream_links_its_sealed_cells_and_saved_run_in_chromium(tmp_path, monkeypatch):
    pytest.importorskip("mcp")
    playwright = pytest.importorskip("playwright.sync_api")
    from studio_reconciliation_fixture import create_fixture

    root, revision, cases, _ = create_fixture(tmp_path / "project", with_ontology=True)
    missing_case = next(row for row in cases if row["case_id"] == "combined")
    Path(missing_case["report"]["path"]).unlink()
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    with (reconciliation_server(tmp_path, "project", chat_mcp=True) as server,
          playwright.sync_playwright() as pw):
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": server.password},
                                viewport={"width": 1440, "height": 900})
        errors = []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
        page.goto(f"http://127.0.0.1:{server.server_port}/?project=project&stage=3")
        page.click("#chat-options summary")
        page.check("#chat-mcp")
        page.fill("#codex-input", "Which inputs affect CurrentCharge, and what is the evidence?")
        page.locator('#codex-form button[value="chat"]').click()
        thread, turn, _ = app.started.get(timeout=12)
        assert not app.threads[thread]["ephemeral"]
        tools = {row["description"].split(":", 1)[0]: row["name"] for row in app.threads[thread]["tools"]}

        def call(name, number, **arguments):
            app.event(thread, turn, "item/tool/call", rpc_id=number, callId=str(number),
                      tool=tools[f"excel_to_act/{name}"], arguments=arguments)
            reply = app.tool_replies.get(timeout=10)["result"]
            assert reply["success"], reply

        app.event(thread, turn, "item/agentMessage/delta", itemId="analysis", delta='{"presentation":"analysis",')
        call("trace_dependencies", 1, key="output:charge")
        panel = page.locator(".studio-analysis")
        shared = panel.locator('[data-analysis-object="input:shared"]').first
        shared.click()
        expect = playwright.expect
        expect(shared).to_have_attribute("aria-pressed", "true")
        call("read_stage_report", 2, stage=3)
        segment = panel.locator('[data-analysis-component="report"] [data-analysis-offset]')
        expect(segment).to_be_visible()
        segment.evaluate("el=>el.scrollTop=300")
        scroll = segment.evaluate("el=>el.scrollTop")
        assert scroll > 0
        call("trace_dependencies", 3, key="output:benefit")
        expect(panel.locator('[data-analysis-object="input:shared"]')).to_have_count(2)
        assert segment.evaluate("el=>el.scrollTop") == scroll
        call("inspect_workbook", 4, sheet="Model", rows=2, columns=5)
        call("read_reconciliation", 5, case_id="increased", target="CurrentCharge")
        call("read_reconciliation", 6, case_id="increased", target="Benefit")
        call("read_reconciliation", 7, case_id="combined", target="Benefit")
        app.finish_json(thread, turn, {"answer": "The confirmed run read the source input.", "action": "answer",
                                       "instruction": "", "inputs": [], "outputs": [], "analysis": []})
        cells = panel.locator('[data-analysis-component="cells"]')
        evidence = panel.locator('[data-analysis-component="reconciliation"]').first
        expect(cells.get_by_text("=A1+B1+1", exact=True)).to_be_visible()
        expect(cells.get_by_text("Model!A1", exact=True)).to_be_visible()
        expect(cells.get_by_text("Model!B1", exact=True)).to_have_count(0)
        expect(evidence).to_contain_text("This run observed a read of the selected input.")
        expect(evidence).to_contain_text("Model!D2")
        expect(evidence.locator("a")).to_have_attribute("href", re.compile(revision["artifact"]["json_sha256"]))
        expect(shared).to_have_attribute("aria-pressed", "true")
        benefit = panel.locator('[data-analysis-object="input:shared"]').last
        expect(benefit).to_have_attribute("aria-pressed", "false")
        assert segment.evaluate("el=>el.scrollTop") == scroll
        benefit.click()
        expect(shared).to_have_attribute("aria-pressed", "false")
        expect(cells.get_by_text("=A1+C1", exact=True)).to_be_visible()
        expect(panel.locator('[data-analysis-component="reconciliation"]').nth(1)).to_contain_text("Model!E1")
        missing = panel.locator('[data-analysis-component="reconciliation"]').last
        expect(missing).to_contain_text("No case receipt is available.")
        expect(missing).not_to_contain_text("Loaded 0 / 0")
        expect(missing.locator("a")).to_have_attribute("href", re.compile(revision["artifact"]["json_sha256"]))
        assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest and not errors
        browser.close()


def test_project_components_stream_original_values_and_preserve_selected_record(tmp_path, registry, monkeypatch):  # noqa: F811
    pytest.importorskip("mcp")
    playwright = pytest.importorskip("playwright.sync_api")
    config = write_config(tmp_path)
    spec = json.loads(config.read_text(encoding="utf-8"))
    spec["views"]["library/search"]["columns"] += [f"catalogue_field_{index}" for index in range(48)]
    config.write_text(json.dumps(spec), encoding="utf-8")
    write_config(tmp_path, "other", title="Other project")
    script = tmp_path / "model-binding.json"
    release, turn_ready = Event(), Event()
    calls = Queue()

    def model(task, *, response_schema, project_tools, capture, **_kwargs):
        assert "analysis" in response_schema["properties"]
        script.write_text(json.dumps([*project_tools, capture]), encoding="utf-8")
        args = ["-m", "excel_to_act.interfaces.studio_project_mcp", str(script)]
        simple = task["message"] == "Which year was the second source?"
        for ref in (("notes/search",) if simple else ("library/search", "notes/search")):
            if ref == "notes/search":
                assert release.wait(12)
            result, = _stdio(args, [("query_project_tool", {"tool": ref, "arguments": {"query": task["message"]}})])
            assert not result.isError, result.content
            calls.put((ref, result.structuredContent))
            turn_ready.set()
        return {"answer": "The second source was published in 2024." if simple else "An unchanged interpretation",
                "analysis": [], "presentation": "answer" if simple else "analysis"}

    monkeypatch.setattr(studio_codex, "_invoke", model)
    with (reconciliation_server(tmp_path, "research", chat_mcp=True, mcp_registry=registry) as server,
          playwright.sync_playwright() as pw):
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": server.password},
                                viewport={"width": 1440, "height": 900})
        page.set_default_timeout(12_000)
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
        page.goto(f"http://127.0.0.1:{server.server_port}/")
        page.click("#chat-options summary")
        page.check("#chat-mcp")
        panel = page.locator(".studio-analysis")
        expect = playwright.expect
        release.set()
        page.fill("#codex-input", "Which year was the second source?")
        page.click("#conversation-cli")
        reply = page.locator("#conversation-messages").get_by_text("The second source was published in 2024.", exact=True)
        expect(reply).to_have_count(1, timeout=12_000)
        expect(panel).to_have_count(0)
        expect(page.locator("#main")).to_be_visible()
        expect(page.locator("[data-conversation-analysis]")).to_be_visible()
        assert calls.get(timeout=2)[0] == "notes/search"
        release.clear()
        turn_ready.clear()
        page.click("#chat-options summary")
        page.fill("#codex-input", "Find a source")
        page.click("#conversation-cli")
        assert turn_ready.wait(8)
        open_source = page.locator("[data-conversation-request]").filter(has_text="Find a source").locator(
            "[data-conversation-analysis]")
        try:
            open_source.click()
            expect(panel.get_by_text('"library: Find a source"', exact=True)).to_be_visible()
            expect(panel.get_by_role("columnheader", name="title")).to_be_visible()
            panel.locator("[data-analysis-record]").click()
            page.fill("#codex-input", "Unsaved follow-up")
            expect(panel.locator("[data-analysis-record-detail]")).to_contain_text('"id": "library"')
            table = panel.locator(".analysis-table").first
            table.evaluate("el=>el.scrollLeft=200")
            assert table.evaluate("el=>el.scrollLeft") == 200
        finally:
            release.set()
        expect(panel.get_by_text('"notes: Find a source"', exact=True)).to_be_visible(timeout=12_000)
        assert table.evaluate("el=>el.scrollLeft") == 200
        expect(panel.locator("[data-analysis-record]")).to_have_attribute("aria-pressed", "true")
        expect(page.locator("#codex-input")).to_have_value("Unsaved follow-up")
        expect(page.locator("#conversation-messages")).to_contain_text("An unchanged interpretation")
        assert calls.get(timeout=2)[0] == "library/search" and calls.get(timeout=2)[0] == "notes/search"
        panel.locator("[data-analysis-close]").click()
        assert panel.count() == 0
        open_source.click()
        expect(panel.locator("[data-analysis-record]")).to_have_attribute("aria-pressed", "true")
        original = panel.get_attribute("data-analysis-turn")
        page.fill("#codex-input", "Which year was the second source?")
        page.click("#chat-options summary")
        page.click("#conversation-cli")
        expect(reply).to_have_count(2, timeout=12_000)
        expect(panel).to_have_attribute("data-analysis-turn", original)
        page.select_option("#project-select","other")
        expect(panel).to_have_count(0)
        assert "Find a source" not in page.locator("#conversation-messages").inner_text()
        spec = json.loads(config.read_text(encoding="utf-8"))
        spec["views"]["library/search"]["columns"] = ["year"]
        config.write_text(json.dumps(spec), encoding="utf-8")
        page.select_option("#project-select","research")
        page.click("#chat-options summary")
        page.check("#chat-mcp")
        page.fill("#codex-input", "Find an updated source")
        page.click("#conversation-cli")
        expect(panel.get_by_role("columnheader", name="year")).to_have_count(2,timeout=12_000)
        library = panel.locator("[data-analysis-component=table]").filter(has_text="library/search")
        expect(library.get_by_role("columnheader", name="title")).to_have_count(0)
        expect(library.get_by_text("2026", exact=True)).to_be_visible()
        expect(page.locator("#conversation-messages").get_by_text("An unchanged interpretation", exact=True)).to_have_count(2)
        browser.close()


def test_saved_stage3_verification_roundtrips_stdio_and_chromium(scalar_model, studio_workflow, monkeypatch):  # noqa: F811
    pytest.importorskip("mcp")
    playwright = pytest.importorskip("playwright.sync_api")
    from excel_to_act.views.studio_actions import _evidence_dir
    from test_studio_matrix import _capture_scalar

    root = scalar_model
    _, _, design, ontology = studio_workflow
    source = workflow.load_workflow(root)[1]["source"]
    model_sha = source["workbook_sha256"]
    design["source"] = source
    ontology["source_sha256"] = model_sha
    ontology["outputs"]["premium"].update(selector="Result", refs=["volume", "rate"], start_cells=["Model!B1"])
    ontology["review"] = []
    for key, address in (("volume", "A1"), ("rate", "A2")):
        ontology["inputs"][key] = {
            "module": "", "boundary_id": key, "binding": "request", "required": True, "allow_blank": False,
            "default_policy": None, "allowed_range": None, "external_policy": None, "variation_axes": {},
            "value": {"name": key, "kind": "scalar", "shape": [], "axes": [], "unit": None,
                      "sources": ["Model!" + address], "value_type": "number"},
        }
    design["design"]["targets"][0]["selector"] = "Result"
    workflow.append_stage_artifact(root, 3, "design.json", {**design, "ontology": ontology}, "Saved design")
    assert not workflow.current_revision(workflow.load_workflow(root)[1], 5)
    receipt = _evidence_dir(root, "recommend-")
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    studio_inputs.verify_and_save(Path(source["step1_source_copy_path"]), model_sha,
                                  {"targets": {"Result": "Model!B1"}, "trace": "static"},
                                  [{"address": "Model!A1", "name": "volume", "role": "model_point",
                                    "base": 10, "options": [15]}], "en", lambda _: None, out=receipt, origin="chat")
    digest = workflow.hash_file(receipt / "recommendation.json")
    assert "probe_1" in studio_inputs.read_evidence(root, receipt.name, digest)
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()

    def no_recalculation(*_args, **_kwargs):
        pytest.fail("Reading a stored receipt must not run Excel")

    monkeypatch.setattr(studio_inputs, "capture_scenarios", no_recalculation)
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    args = ["-m", "excel_to_act.interfaces.cli", "mcp", "--projects", str(root.parent.parent),
            "--project", root.parent.name]
    by_name, by_address, missing = _stdio(args, [
        ("read_reconciliation", {"target": "Result"}), ("read_reconciliation", {"target": "Model!B1"}),
        ("read_reconciliation", {"target": "Wrong output"}),
    ])
    assert not by_name.isError and not by_address.isError and missing.isError
    result = by_name.structuredContent
    assert result == by_address.structuredContent and result["scope"] == "input_verification"
    assert result["baseline"] == result["restored"] == 12
    assert result["rows"] == [{"address": "Model!A1", "case": "probe_1", "base": 10,
                               "value": 15, "excel": 30, "valid": True, "changed": True}]
    with (reconciliation_server(root.parent.parent, root.parent.name, chat_mcp=True) as server,
          playwright.sync_playwright() as pw):
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": server.password},
                                viewport={"width": 1440, "height": 900})
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
        page.goto(f"http://127.0.0.1:{server.server_port}/?project={root.parent.name}&stage=3")
        page.click("#chat-options summary")
        page.check("#chat-mcp")
        page.fill("#codex-input", "Which inputs affect Result, and where is the evidence?")
        page.locator('#codex-form button[value="chat"]').click()
        thread, turn, _ = app.started.get(timeout=12)
        tools = {row["description"].split(":", 1)[0]: row["name"] for row in app.threads[thread]["tools"]}
        for number, name, arguments in ((1, "trace_dependencies", {"key": "output:premium"}),
                                        (2, "read_reconciliation", {"target": "Result"})):
            app.event(thread, turn, "item/tool/call", rpc_id=number, callId=str(number),
                      tool=tools[f"excel_to_act/{name}"], arguments=arguments)
            assert app.tool_replies.get(timeout=10)["result"]["success"]
        app.finish_json(thread, turn, {"answer": "Recorded input test", "action": "answer", "instruction": "",
                                       "inputs": [], "outputs": [], "presentation": "analysis", "analysis": []})
        panel = page.locator(".studio-analysis")
        evidence = panel.locator('[data-analysis-component="reconciliation"]')
        expect = playwright.expect
        expect(evidence).to_contain_text("Saved Excel input verification")
        panel.locator('[data-analysis-object="input:volume"]').click()
        expect(evidence.get_by_role("cell", name="probe_1")).to_be_visible()
        expect(evidence.get_by_role("cell", name="30", exact=True)).to_be_visible()
        panel.locator('[data-analysis-object="input:rate"]').click()
        expect(evidence.get_by_role("cell", name="probe_1")).to_have_count(0)
        with page.expect_popup() as popup:
            evidence.get_by_role("link", name="View Excel calculation records").click()
        expect(popup.value.locator("pre")).to_contain_text("probe_1")
        assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest
        browser.close()
    (receipt / "native" / "probe_1.json").write_text("{}", encoding="utf-8")
    corrupt, = _stdio(args, [("read_reconciliation", {"target": "Result"})])
    assert corrupt.isError


@pytest.mark.parametrize("choice", ["later-page", "json-key"])
def test_authentic_project_results_survive_ordering_and_optional_selection(
        tmp_path, registry, monkeypatch, choice):  # noqa: F811
    pytest.importorskip("mcp")
    playwright = pytest.importorskip("playwright.sync_api")
    write_config(tmp_path)
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    with (reconciliation_server(tmp_path, "research", chat_mcp=True, mcp_registry=registry) as server,
          playwright.sync_playwright() as pw):
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": server.password},
                                viewport={"width": 1440, "height": 900})
        errors = []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
        page.goto(f"http://127.0.0.1:{server.server_port}/")
        page.click("#chat-options summary")
        page.check("#chat-mcp")
        page.fill("#codex-input", "Compare sources in this analysis")
        page.locator('#codex-form button[value="chat"]').click()
        thread, turn, _ = app.started.get(timeout=12)
        tools = {row["description"].split(":", 1)[0]: row["name"] for row in app.threads[thread]["tools"]}

        def call(ref, number, **arguments):
            app.event(thread, turn, "item/tool/call", rpc_id=number, callId=str(number),
                      tool=tools[ref], arguments=arguments)
            reply = app.tool_replies.get(timeout=12)["result"]
            assert reply["success"], reply
            return reply["contentItems"][-1]["text"].removeprefix("Studio evidence reference: ")

        call("library/search", 1, query="synthetic paged")
        panel = page.locator(".studio-analysis")
        expect = playwright.expect
        if choice == "later-page":
            page.locator("[data-conversation-analysis]").click()
            first = panel.get_by_role("button", name='"library-0"', exact=True)
            first.click()
            expect(first).to_have_attribute("aria-pressed", "true")
            result = call("library/search", 2, query="synthetic paged", offset=1)
            view = {"result": result, "component": "table", "key": "library-1"}
        else:
            result = call("notes/search", 2, query="synthetic json")
            view = {"result": result, "component": "json", "key": "renewals"}
        app.finish_json(thread, turn, {"answer": "Evidence captured", "presentation": "analysis", "analysis": [view]})
        expect(page.locator('[data-conversation-state="completed"]')).to_be_visible(timeout=12_000)
        if choice == "later-page":
            expect(panel.get_by_role("button", name='"library-1"', exact=True)).to_be_visible(timeout=12_000)
            expect(first).to_have_attribute("aria-pressed", "true")
            expect(panel.locator("[data-analysis-record-detail]")).to_contain_text('"id": "library-0"')
        else:
            expect(panel.get_by_text('"library 0"', exact=True)).to_be_visible(timeout=12_000)
            expect(panel.locator('[data-analysis-component="json"]')).to_contain_text('"topic": "renewals"')
            assert not errors, errors
        browser.close()
