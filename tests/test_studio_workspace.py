"""Shared Studio directory and exact evidence, using isolated workflows."""

import asyncio
from base64 import b64encode
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import sys
from shutil import copytree
from urllib.parse import urlencode

import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views.studio_live import Studio
from test_studio import studio_workflow  # noqa: F401


def test_exact_saved_report_survives_a_new_revision(studio_workflow, monkeypatch):  # noqa: F811
    from mcp.server.fastmcp.exceptions import ToolError

    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.workbench.evidence import saved_report

    root, boundary, design, _ = studio_workflow
    original = workflow.append_stage_artifact(root, 3, "design.json", design, "# Earlier design")
    latest = workflow.append_stage_artifact(root, 3, "design.json", design, "# Current design")
    studio = Studio(root.parent.parent, root.parent.name)
    catalog = studio.page()["workspace"]
    assert [category["id"] for category in catalog["categories"]] == [
        "workbook", "sources", "inputs", "design", "model", "validation", "delivery",
    ]
    assert [step["stage"] for step in catalog["steps"]] == [1, 2, 3, 0, 4, 5, 6, 7]
    reports = [row for row in catalog["artifacts"] if row["step"] == "step-3" and row["view"] == "report"]
    old = next(row for row in reports if row["revision"] == original["revision"])
    assert old["category"] == "design" and old["state"] == "history"
    assert any(row["revision"] == latest["revision"] and row["state"] == "current" for row in reports)

    mcp = make_mcp(studio.projects, studio.default)
    boundary_args = {"view": "boundary", "revision": boundary["revision"],
                     "expected_sha": boundary["artifact"]["md_sha256"]}
    _, link = asyncio.run(mcp.call_tool("display_artifact", boundary_args))
    assert "stage=3" in link["url"] and link["artifact"]["step"] == "step-3"
    with pytest.raises(ToolError, match="第 3 步"):
        asyncio.run(mcp.call_tool("display_artifact", {**boundary_args, "stage": 2}))

    def unrelated_snapshot(*_args, **_kwargs):
        raise AssertionError("An exact report read must not load the full project snapshot")

    monkeypatch.setattr(Studio, "snapshot", unrelated_snapshot)
    args = {"stage": 3, "revision": old["revision"], "expected_sha": old["digest"]}
    _, result = asyncio.run(mcp.call_tool("read_stage_report", args))
    assert result["text"] == "# Earlier design"
    assert result["artifact"] == old
    with pytest.raises(ValueError, match="摘要"):
        saved_report(root, 3, "md", old["revision"], "0" * 64)
    evidence = root / original["artifact"]["md"]
    evidence.write_text("modified", encoding="utf-8")
    with pytest.raises(ValueError, match="校验"):
        saved_report(root, 3, "md", old["revision"], old["digest"])
    evidence.unlink()
    with pytest.raises(ValueError, match="缺失"):
        saved_report(root, 3, "md", old["revision"], old["digest"])


def _scenario_revision(root, design, name, rows):
    source = workflow.load_workflow(root)[1]["source"]
    directory = root / "case-evidence" / name
    directory.mkdir(parents=True)

    def save(filename, payload):
        path = directory / filename
        path.write_bytes(workflow.json_bytes(payload))
        return {"path": str(path), "sha256": workflow.hash_file(path)}

    cases = []
    for index in range(rows):
        case = f"{name}-{index:02d}"
        public = save(f"{case}-public.json", {"inputs": {"volume": {"values": index + 1}}, "external_data": {}})
        cases.append({"public_request": public, "raw_request": save(f"{case}-raw.json", {"scenario_id": case})})
    boundary = workflow.append_stage_artifact(root, 3, "input_boundary.json", {
        "schema_version": "step3.input_boundary.v1", "phase": "input_boundary", "source": source,
        "target_selection": {"targets": [{"selector": "GP"}]},
        "sample_boundary": {"request_case_count": rows, "request_fields": [{"name": "volume", "source_cells": ["Model!A1"]}],
                            "external_vectors": [], "request_cases": [row["public_request"] for row in cases],
                            "matrix_cases": [{"id": f"{name}-{i:02d}", "kind": "single" if i else "baseline"}
                                             for i in range(rows)]},
    }, "# Saved inputs")
    domain = {"status": "exact_cases", "cases": cases}
    return workflow.append_stage_artifact(root, 3, "design.json",
        {**design, "design": {**design["design"], "tool_interface": {"support_domain": domain}},
         "input_boundary_reference": {"revision": boundary["revision"], "artifact": boundary["artifact"]}},
        f"# {name}\n" + "\n".join(f"## Evidence {i}\n" + "detail " * 120 for i in range(350)))


def test_workspace_restores_exact_scenarios_and_drafts_in_chromium(studio_workflow):  # noqa: F811
    from excel_to_act.interfaces.mcp_server import make_mcp
    from test_studio_live import reconciliation_server

    playwright = pytest.importorskip("playwright.sync_api")
    root, _, report, ontology = studio_workflow
    ontology["outputs"]["premium"]["start_cells"] = ["Model!B1"]
    ontology["outputs"]["reserve"] = {**ontology["outputs"]["premium"], "selector": "Reserve",
                                      "result_order": 1, "start_cells": ["Model!C1"]}
    ontology["review"].append("Unmapped output reserve")
    report["design"]["targets"].append({**report["design"]["targets"][0], "target_id": "reserve",
                                         "selector": "Reserve", "result_order": 1,
                                         "label": "Saved reserve", "definition": "Saved reserve definition"})
    report["ontology"] = ontology
    project = root.parent.name
    other, _ = workflow.create_workflow(root.parent.parent / "other" / "workflow", workflow.load_workflow(root)[1]["source"])
    workflow.append_stage_artifact(other, 1, "source.json", {"title": "Unrelated project"}, "Unrelated project")
    old = _scenario_revision(root, report, "earlier", 67)
    current = _scenario_revision(root, report, "current", 2)
    manifest = root / workflow.MANIFEST_NAME
    before = manifest.read_bytes()
    mcp = make_mcp(root.parent.parent, project)
    args = {"source": "submitted", "revision": old["revision"], "expected_sha": old["artifact"]["json_sha256"]}
    _, historical = asyncio.run(mcp.call_tool("read_scenarios", {**args, "offset": 65}))
    assert [case["id"] for case in historical["cases"]] == ["earlier-65", "earlier-66"]
    _, submitted = asyncio.run(mcp.call_tool("read_scenarios", {"source": "submitted"}))
    _, exact = asyncio.run(mcp.call_tool("read_scenarios", {"source": "submitted", "revision": current["revision"],
                    "expected_sha": current["artifact"]["json_sha256"]}))
    assert submitted["revision"] == submitted["boundaryRevision"] == current["revision"] - 1
    assert submitted["sourceRevision"] == exact["sourceRevision"] == current["revision"]
    assert submitted["sourceSha256"] == exact["sourceSha256"] == current["artifact"]["json_sha256"]
    records = workflow.load_workflow(root)[1]["stages"]["3"]["revisions"]
    earlier_boundary = next(row for row in records if row["revision"] == old["revision"] - 1)
    _, boundary = asyncio.run(mcp.call_tool("read_scenarios", {
        **args, "revision": old["revision"] - 1,
        "expected_sha": earlier_boundary["artifact"]["json_sha256"],
        "offset": 65,
    }))
    assert boundary["cases"] == historical["cases"]

    with reconciliation_server(root.parent.parent, project) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        page = browser.new_page(viewport={"width": 1450, "height": 900},
                                extra_http_headers={"Authorization": "Basic " + login})
        page.set_default_timeout(7000)
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', "
                             "JSON.stringify({locale:'en',theme:'dark'}));")
        errors, reads = [], []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.on("request", lambda request: reads.append(request.url) if "/api/report?" in request.url else None)
        base = f"http://127.0.0.1:{server.server_port}/"
        response = page.goto(base + "?" + urlencode({"project": project, "stage": 1}))
        assert response.ok, response.text()
        expect = playwright.expect
        expect(page.locator("html")).to_have_attribute("data-theme", "dark")
        page.locator('[data-browse-mode="directory"]').click()
        groups = page.locator("#browse-directory details")
        identifiers = groups.evaluate_all("groups=>groups.map(group=>group.dataset.directoryCategory)")
        assert identifiers == ["workbook", "sources", "inputs", "design", "model", "validation", "delivery"]
        page.locator('[data-directory-category="inputs"] summary').click()
        cases = page.locator('[data-directory-category="inputs"]')
        old_case = cases.get_by_role("button", name=f"Check saved scenarios · R{old['revision']}", exact=True)
        expect(cases.get_by_role("button", name=f"Submitted scenarios · R{current['revision']}", exact=True)).to_be_visible()
        assert not reads
        old_case.click()
        panel = page.locator('[data-workspace-view="submitted"]')
        expect(panel).to_contain_text("earlier-66")
        expect(panel).to_contain_text("Historical version")
        assert len(reads) == 1
        assert f"revision={old['revision']}" in reads[0]
        panel.get_by_role("searchbox").fill("earlier-")
        panel.get_by_role("button", name="earlier-04").click()
        panel.locator(".workspace-case-list").evaluate("(el) => el.scrollTop = 270")
        page.locator('[data-workspace-action="pin"]').click()
        page.locator('[data-workspace-action="step"]').click()
        expect(page.locator("#browse-step h3")).to_contain_text("3 ·")
        expect(panel.get_by_role("button", name="earlier-04")).to_have_attribute("aria-pressed", "true")
        page.locator('[data-workspace-action="directory"]').click()
        expect(cases).to_have_attribute("open", "")
        expect(panel.get_by_role("searchbox")).to_have_value("earlier-")
        scrolled = panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop")
        assert scrolled > 0
        old_case.click()
        expect(page.locator('[data-workspace-action="select"]')).to_have_count(1)
        assert len(reads) == 1
        page.locator('[data-directory-category="design"] summary').click()
        page.locator('[data-directory-category="design"]').get_by_role(
            "button", name=f"Ontology and design · Report · R{current['revision']}", exact=True).click()
        expect(page.locator('[data-workspace-view="report"]')).to_contain_text("current")
        page.locator('[data-workspace-action="split"]').click()
        expect(panel).to_be_visible()
        assert len(reads) == 2
        article = page.locator('[data-workspace-view="report"]')
        search = article.get_by_role("searchbox", name="Search report")
        search.fill("detail")
        expect(article.get_by_role("button", name="Next match")).to_be_enabled()
        panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop=40")
        scroll = panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop")
        page.locator("#studio-language").click()
        expect(article.get_by_role("searchbox", name="检索报告")).to_have_value("detail")
        expect(article.get_by_role("button", name="下一个匹配项")).to_be_enabled()
        expect(panel.get_by_text("筛选情景", exact=True)).to_be_visible()
        expect(panel.get_by_role("searchbox")).to_have_value("earlier-")
        expect(panel.get_by_role("button", name="earlier-04")).to_have_attribute("aria-pressed", "true")
        assert panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop") == scroll
        expect(article.locator(".report")).to_contain_text("detail")
        assert len(reads) == 2
        page.locator("#studio-language").click()
        expect(search).to_have_value("detail")
        page.set_viewport_size({"width": 390, "height": 820})
        expect(panel).to_be_hidden()
        page.locator('[data-workspace-action="select"]').first.click()
        expect(panel).to_be_visible()
        assert page.evaluate("document.documentElement.scrollWidth === innerWidth")
        scrolled = panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop")
        assert scrolled > 0
        page.select_option("#project-select", "other")
        expect(panel).to_have_count(0)
        expect(page.locator("#browse-directory details")).to_have_count(len(identifiers))
        assert groups.evaluate_all("groups=>groups.map(group=>group.dataset.directoryCategory)") == identifiers
        page.select_option("#project-select", project)
        expect(panel.get_by_role("searchbox")).to_have_value("earlier-")
        expect(panel.get_by_role("button", name="earlier-04")).to_have_attribute("aria-pressed", "true")
        assert panel.locator(".workspace-case-list").evaluate("el=>el.scrollTop") == scrolled
        expect(page.locator('[data-workspace-action="select"]')).to_have_count(2)
        page.set_viewport_size({"width": 1450, "height": 900})
        design_group = page.locator('[data-directory-category="design"]')
        if not design_group.evaluate("el => el.open"):
            design_group.locator("summary").click()
        design_group.get_by_role("button", name="Ontology and design · Ontology", exact=True).click()
        graph = page.locator('[data-workspace-view="graph"]')
        graph.locator('[data-output="output:reserve"]').click()
        expect(graph.locator(".workspace-content h3")).to_have_text("Saved reserve")
        expect(graph).to_contain_text("Saved reserve definition")
        digest = graph.locator("[data-workspace-version]").get_attribute("title")
        graph.locator('[data-action="workspace-editor"]').click()
        expect(page.locator("#detail")).to_contain_text("output:reserve")
        page.route("**/api/save", lambda route: route.fulfill(status=409, json={"error": "Synthetic save conflict"}))
        if not page.locator("#codex").is_visible():
            page.locator("#open-codex").click()
        page.locator("#codex-messages [data-action=edit]").click()
        page.fill("[name=definition]", "Unsubmitted definition")
        page.fill("[name=label]", "Unsubmitted reserve name")
        page.locator("#edit .primary").click()
        expect(page.locator("#retry-save")).to_be_visible()
        close = page.get_by_role("button", name="Close Ontology and design · Ontology", exact=True)
        seen = []

        def cancel_close(dialog):
            seen.append(dialog.message)
            dialog.dismiss()

        page.once("dialog", cancel_close)
        close.click()
        expect(close).to_be_visible()
        assert seen and "unsaved edits" in seen[0]
        page.once("dialog", lambda dialog: dialog.accept())
        close.click()
        expect(close).to_have_count(0)
        expect(page.locator("#detail")).to_contain_text("Unsubmitted definition")
        expect(page.locator("#detail h2")).to_have_text("Unsubmitted reserve name")
        page.unroute("**/api/save")
        with page.expect_response(lambda response: response.url.endswith("/api/save")) as saved:
            page.locator("#retry-save").click()
        assert saved.value.ok
        expect(page.locator("#retry-save")).to_be_hidden()
        design_group.get_by_role("button", name="Ontology and design · Ontology", exact=True).click()
        graph.locator('[data-output="output:reserve"]').click()
        expect(graph.locator("[data-workspace-version]")).to_have_attribute("title", digest)
        expect(graph.locator(".workspace-content h3")).to_have_text("Saved reserve")
        expect(graph).to_contain_text("Saved reserve definition")
        expect(graph).not_to_contain_text("Unsubmitted")
        design_group.get_by_role("button", name="Ontology and design · Calculation flow", exact=True).click()
        overview = page.locator('[data-workspace-view="overview"]')
        overview.locator('[data-output="output:reserve"]').click()
        expect(overview.locator(".focal button")).to_contain_text("Saved reserve")
        expect(overview).not_to_contain_text("Unsubmitted")
        assert manifest.read_bytes() == before
        assert not errors
        browser.close()


def test_workspace_exact_link_returns_to_workflow_and_baseline_has_no_scenarios(tmp_path):
    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.views import studio_actions
    from test_studio_approvals import _project
    from test_studio_live import reconciliation_server

    playwright = pytest.importorskip("playwright.sync_api")
    root = _project(tmp_path)
    studio = Studio(tmp_path, "demo")

    def approve(stage):
        for role in ("agent", "human"):
            workflow.record_decision(root, stage, role, "approve", "Synthetic test")

    def action(name, data=None, fields=None, design=None):
        result = studio_actions.run_action(root, data or {"origin": "native"}, name, fields or {}, design, lambda _: None)
        assert result["status"] == "pass", result
        return result

    approve(1)
    action("step2-index")
    approve(2)
    action("step3-prepare")
    boundary = action("step3-input", fields={"outputs": "Result"})
    assert not workflow.read_json(root / boundary["artifact"]["json"]).get("sample_boundary")
    approve(3)
    action("step3-semantics")
    draft = studio.snapshot("demo")
    design = action("step3-submit", draft, design=draft["designDraft"])
    assert not workflow.read_json(root / design["artifact"]["json"]).get("case_semantics")
    recorded = (root / workflow.MANIFEST_NAME).read_bytes()

    with (reconciliation_server(tmp_path, "demo") as server, playwright.sync_playwright() as pw,
          ThreadPoolExecutor(max_workers=1) as calls):
        mcp = make_mcp(tmp_path, "demo", port=server.server_port)
        _, link = calls.submit(asyncio.run, mcp.call_tool("display_artifact", {
            "view": "boundary", "revision": boundary["revision"], "expected_sha": boundary["artifact"]["md_sha256"],
        })).result()
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        page = browser.new_page(viewport={"width": 1450, "height": 900},
                                extra_http_headers={"Authorization": "Basic " + login})
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
        reads, writes = [], []
        page.on("request", lambda request: reads.append(request.url) if "/api/report?" in request.url else None)
        page.on("request", lambda request: writes.append(request.url) if request.method == "POST" else None)
        expect = playwright.expect
        assert page.goto(link["url"]).ok
        linked = page.locator('[data-workspace-view="report"]')
        expect(linked.locator(".report")).to_be_visible()
        assert all(f"revision={boundary['revision']}" in read for read in reads)
        page.locator('[data-workspace-action="home"]').click()
        expect(page.locator("#main h1")).to_be_visible()
        expect(linked).to_be_hidden()
        page.goto(f"http://127.0.0.1:{server.server_port}/?project=demo&stage=3")

        page.locator('[data-browse-mode="directory"]').click()
        inputs = page.locator('[data-directory-category="inputs"]')
        if not inputs.evaluate("el=>el.open"):
            inputs.locator("summary").click()
        for record in (boundary, design):
            expect(inputs.get_by_text(f"No submitted scenarios · R{record['revision']}", exact=True)).to_be_visible()
        expect(inputs.get_by_role("button", name="Submitted scenarios")).to_have_count(0)
        _, status = calls.submit(asyncio.run, mcp.call_tool("workflow_status", {})).result()
        submitted = [row for row in status["workspace"]["artifacts"] if row["view"] == "submitted"]
        assert {row["revision"]: row["state"] for row in submitted} == {
            boundary["revision"]: "missing", design["revision"]: "missing",
        }

        tab = page.locator('[data-workspace-action="select"]').first
        tab.click()
        expect(linked).to_be_visible()
        page.locator("#chat-options > summary").click()
        page.locator("#artifact-select").select_option("json")
        expect(page.locator('#main [data-pane="json"] details').first).to_be_visible()
        expect(linked).to_be_hidden()
        tab.click()
        expect(linked).to_be_visible()
        assert not writes
        assert (root / workflow.MANIFEST_NAME).read_bytes() == recorded
        browser.close()


def test_workspace_reopens_keyed_chat_links_and_shows_ontology_review(studio_workflow):  # noqa: F811
    from excel_to_act.views.studio_drafts import record_display
    from test_studio_live import reconciliation_server

    playwright = pytest.importorskip("playwright.sync_api")
    root, _, report, ontology = studio_workflow
    ontology["outputs"]["premium"]["start_cells"] = ["Model!B1"]
    ontology["outputs"]["reserve"] = {**ontology["outputs"]["premium"], "selector": "Reserve",
                                      "result_order": 1, "start_cells": ["Model!C1"]}
    ontology["review"].append("Unmapped output reserve")
    report["design"]["targets"][0]["label"] = "Saved premium"
    report["design"]["targets"].append({**report["design"]["targets"][0], "target_id": "reserve",
                                         "selector": "Reserve", "result_order": 1, "label": "Saved reserve"})
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "# Saved design")
    project = root.parent.name
    current = Studio(root.parent.parent, project).snapshot(project)
    other = "unrelated-ontology"
    workflow.create_workflow(root.parent.parent / other / "workflow", workflow.load_workflow(root)[1]["source"])
    scope = {"project": project, "stage": 3, "key": "output:premium", "fingerprint": current["fingerprint"],
             "manifest": current["live"]["manifest"], "version": current["live"]["version"]}
    with reconciliation_server(root.parent.parent, project) as server, playwright.sync_playwright() as pw:
        origin = f"http://127.0.0.1:{server.server_port}/"
        messages = [f"[Open premium {view}]({origin}?{urlencode({**scope, 'view': view})})"
                    for view in ("graph", "overview")]
        record_display(root, "Open premium evidence", "\n".join(messages))
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        page = browser.new_page(viewport={"width": 1450, "height": 900},
                                extra_http_headers={"Authorization": "Basic " + login})
        expect = playwright.expect
        assert page.goto(origin + "?" + urlencode({"project": project, "stage": 3})).ok
        graph_link = page.get_by_role("button", name="Open premium graph")
        if not graph_link.is_visible():
            page.locator("#chat-history").click()
        overview_link = page.get_by_role("button", name="Open premium overview")
        graph_link.click()
        graph = page.locator('[data-workspace-view="graph"]')
        heading = graph.locator(".workspace-content h3")
        expect(heading).to_have_text("Saved premium")
        graph.locator('[data-output="output:reserve"]').click()
        overview_link.click()
        overview = page.locator('[data-workspace-view="overview"]')
        focus = overview.locator(".focal button")
        expect(focus).to_contain_text("Saved premium")
        overview.locator('[data-output="output:reserve"]').click()
        tabs = page.locator('[data-workspace-action="select"]')
        tabs.first.click()
        expect(heading).to_have_text("Saved reserve")
        graph_link.click()
        expect(graph).to_have_count(1)
        expect(heading).to_have_text("Saved premium")
        tabs.last.click()
        expect(focus).to_contain_text("Saved reserve")
        overview_link.click()
        expect(overview).to_have_count(1)
        expect(focus).to_contain_text("Saved premium")

        overview.locator('[data-output="output:reserve"]').click()
        editor = overview.locator('[data-action="workspace-editor"]')
        expect(editor).to_have_text("打开本体编辑器")
        page.locator("#studio-language").click()
        expect(editor).to_have_text("Open ontology editor")
        expect(focus).to_contain_text("Saved reserve")
        editor.click()
        expect(page.locator("#main h1")).to_have_text("Ontology graph")
        tabs.last.click()
        page.locator("#chat-options summary").click()
        page.locator('#chat-options [data-action="codex-review"]').click()
        expect(page.locator("#main h1")).to_have_text("Refine ontology (optional)")
        expect(page.locator("#main h1")).to_be_visible()
        expect(overview).to_be_hidden()
        tabs.last.click()
        expect(overview).to_be_visible()
        expect(focus).to_contain_text("Saved reserve")
        page.select_option("#project-select", other)
        expect(overview).to_have_count(0)
        page.select_option("#project-select", project)
        expect(overview).to_be_visible()
        expect(focus).to_contain_text("Saved reserve")
        expect(tabs).to_have_count(2)
        browser.close()


def test_workspace_opens_changed_generic_file_without_losing_old_tab(tmp_path):
    from test_studio_live import reconciliation_server

    playwright = pytest.importorskip("playwright.sync_api")
    project = tmp_path / "research"
    copytree(Path(__file__).resolve().parents[1] / "examples/studio/research", project)
    with reconciliation_server(tmp_path, "research") as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        page = browser.new_page(extra_http_headers={"Authorization": "Basic " + login})
        page.goto(f"http://127.0.0.1:{server.server_port}/?project=research")
        expect = playwright.expect
        page.locator('[data-browse-mode="directory"]').click()
        source = page.locator('[data-directory-category="sources"]')
        source.locator("summary").click()
        open_file = source.get_by_role("button", name="sources.md")
        panels = page.locator('[data-workspace-view="file"]')
        open_file.click()
        expect(panels).to_contain_text("Research sources")
        with page.expect_response(lambda reply: reply.url.endswith("/api/project-artifact")) as repeat:
            open_file.click()
        assert "text" not in repeat.value.json()
        expect(panels).to_have_count(1)

        (project / "sources.md").write_text("# Updated source", encoding="utf-8")
        page.locator("#reopen-project").click()
        expect(panels.get_by_role("alert")).to_be_visible()
        open_file.click()
        expect(panels).to_have_count(2)
        expect(panels.last).to_contain_text("Updated source")
        page.locator('[data-workspace-action="select"]').first.click()
        expect(panels.first.get_by_role("alert")).to_be_visible()
        page.locator('[data-workspace-action="step"]').click()
        with page.expect_response(lambda reply: reply.url.endswith("/api/project-artifact")) as from_steps:
            page.locator("#browse-step").get_by_role("button", name="sources.md").click()
        assert "text" not in from_steps.value.json()
        expect(panels).to_have_count(2)
        expect(panels.last).to_be_visible()
        browser.close()
