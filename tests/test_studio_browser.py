"""Exercise the offline editor when Playwright and a browser are available."""

from base64 import b64encode
import json
from pathlib import Path
import sys
from threading import Event

import pytest

from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.step3.design import _design_markdown
from excel_to_act.views.studio import build_studio
from test_step3_ontology import example


def test_definitions_are_visible_in_the_review_pair():
    report = {"design": {"targets": [{"target_id": "fee", "selector": "Fee", "shape": [],
                                      "result_order": 0, "definition": "Reported amount"}],
                         "object_model": {"objects": {"charge": {"definition": "Cost per sale"}}}},
              "source": {"run_id": "test", "source_id": "model", "workbook_sha256": "a" * 64},
              "binding_sha256": "c" * 64, "ontology": example()}
    markdown = _design_markdown(report)
    assert "Cost per sale" in markdown
    assert "Reported amount" in markdown


def test_studio_round_trip(tmp_path):
    playwright = pytest.importorskip("playwright.sync_api")
    source = {"source_id": "model", "run_id": "run", "workbook_sha256": "a" * 64}
    root, _ = conversion.create_workflow(tmp_path / "workflow", source)
    design = {"targets": [{"target_id": "fee", "selector": "Fee"}],
              "object_model": {"profiles": {"rate_shock": {"amount": "P"}}}}
    report = {"schema_version": "step3.analysis_design.v1", "design": design, "ontology": example(),
              "binding_sha256": "c" * 64, "source": source,
              "analysis": {"artifacts": {"semantic_plan": {"sha256": "b" * 64}}}}
    report["ontology"]["inputs"]["amount"]["value"]["sources"] = ["Projection Detail!B2:B12"]
    conversion.append_stage_artifact(root, 3, "analysis_design.json", report, "Design evidence")
    snapshot = tmp_path / "studio.html"
    build_studio(root, snapshot)
    with playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        browser_path = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not browser_path.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=browser_path)
        context = browser.new_context()
        page = context.new_page()
        page.set_default_timeout(4000)
        page.goto(snapshot.as_uri())
        other = context.new_page()
        other.goto(snapshot.as_uri())
        assert page.locator("#steps button").count() == 8
        page.locator("#steps button").nth(3).click()
        assert page.locator("#main h1").inner_text() == "4 · 计算分类与优化建议"
        assert not page.locator("#main .approvals").count()
        assert not page.locator("#classification-browser").count()
        assert not page.locator("#calculation-batch").count()
        page.locator("#steps button").nth(4).click()
        assert page.locator("#main h1").inner_text() == "5 · 生成模型"
        assert not page.locator("#calculation-batch").count()
        requests = []
        page.on("request", lambda request: requests.append(request.url) if request.url.startswith("http") else None)
        page.locator('[data-browse-mode="directory"]').click()
        inputs = page.locator('[data-directory-category="inputs"]')
        inputs.locator("summary").click()
        playwright.expect(inputs.get_by_text("没有已提交情景 · R1", exact=True)).to_be_visible()
        directory = page.locator('[data-directory-category="design"]')
        directory.locator("summary").click()
        directory.get_by_role("button", name="本体与设计 · 报告 · R1").click()
        saved = page.locator('[data-workspace-view="report"]')
        playwright.expect(saved).to_contain_text("Design evidence")
        page.locator('[data-workspace-action="step"]').click()
        playwright.expect(page.locator("#browse-step h3")).to_contain_text("3 ·")
        playwright.expect(saved).to_be_visible()
        page.reload()
        playwright.expect(saved).to_contain_text("Design evidence")
        assert not requests
        page.locator('[data-workspace-action="home"]').click()
        page.click("[data-value=graph]")
        page.fill("#keyword", "'Projection Detail'!$B$5")
        assert page.locator(".record").count() == 1
        page.click("#records .record")
        page.click("#down .node")
        page.click(".bar [data-action=edit]")
        page.fill("[name=definition]", "Cost per sale")
        page.click("#edit .primary")
        other.click(".bar [data-action=edit]")
        other.fill("[name=definition]", "Conflicting draft")
        other.click("#edit .primary")
        assert other.is_visible("#toast")
        other.close()
        page.reload()
        assert "Cost per sale" in page.inner_text("#detail")
        page.click("#export")
        with page.expect_download() as event:
            page.click("[data-action=design]")
        updated = json.loads(event.value.path().read_bytes())
        assert updated["object_model"]["objects"] == {"charge": {"definition": "Cost per sale"}}
        assert updated["object_model"]["profiles"] == design["object_model"]["profiles"]
        assert updated["targets"] == design["targets"]
        packet = {"schema_version": "studio.suggestions.v1",
                  "fingerprint": json.loads(page.text_content("#studio-data"))["fingerprint"],
                  "suggestions": [{"key": "calc:charge", "changes": {"label": "Service charge"},
                                   "source": "S!B1", "reason": "Fee calculation"}]}
        suggestions = tmp_path / "suggestions.json"
        suggestions.write_bytes(conversion.json_bytes(packet))
        enriched = tmp_path / "with-suggestions.html"
        build_studio(root, enriched, suggestions=suggestions)
        page.goto(enriched.as_uri())
        assert "Cost per sale" in page.inner_text("#detail")
        page.click("[data-action=accept]")
        page.reload()
        assert page.locator("[data-action=accept]").count() == 0
        assert "Service charge" in page.inner_text("#detail")
        page.click("[data-value=history]")
        page.click("[data-action=undo]")
        page.click("[data-action=undo]")
        assert page.locator("[data-action=undo]").count() == 0
        page.click("[data-value=graph]")
        assert "Cost per sale" not in page.inner_text("#detail")
        assert "Service charge" not in page.inner_text("#detail")
        browser.close()


def test_live_reconciliation_is_lazy_read_only_and_drops_outdated_responses(tmp_path, monkeypatch):
    from excel_to_act.steps.step5 import workflow as step5
    from excel_to_act.views.studio_live import Studio
    from studio_reconciliation_fixture import create_fixture
    from test_studio_live import reconciliation_server

    playwright = pytest.importorskip("playwright.sync_api")
    root, _, cases, _ = create_fixture(tmp_path / "project")
    create_fixture(tmp_path / "other")

    def hashes():
        return {path: conversion.hash_file(path) for path in root.parent.rglob("*") if path.is_file()}

    before = hashes()
    calls = []

    def unexpected(*args, **kwargs):
        calls.append("calculation")
        raise AssertionError("Viewing evidence triggered a model or Excel run")

    for operation in ("validate_generated", "capture_oracle", "reconcile", "run_variations"):
        monkeypatch.setattr(step5, operation, unexpected)
    slow_started, release_slow, slow_finished = Event(), Event(), Event()
    original_detail = Studio.reconciliation_detail

    def delay_first_case(self, project, **query):
        reply = original_detail(self, project, **query)
        if query.get("case_id") == "increased":
            slow_started.set()
            assert release_slow.wait(10)
            slow_finished.set()
        return reply

    monkeypatch.setattr(Studio, "reconciliation_detail", delay_first_case)
    with reconciliation_server(tmp_path, chat_mcp=True) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        browser_path = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not browser_path.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=browser_path)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        context = browser.new_context(viewport={"width": 390, "height": 820},
                                      extra_http_headers={"Authorization": "Basic " + login})
        context.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', "
                                "JSON.stringify({locale: 'en', theme: 'dark'}));")
        page = context.new_page()
        page.set_default_timeout(5000)
        detail_requests = []
        page.on("request", lambda req: detail_requests.append(req.url) if "/api/reconciliation-detail?" in req.url else None)
        origin = f"http://127.0.0.1:{server.server_port}"
        url = origin + "/?project=project&stage=5&view=report"
        page.goto(url)
        expect = playwright.expect
        expect(page.locator("html")).to_have_attribute("data-theme", "dark")
        summary = page.locator("#reconciliation-detail > summary")
        expect(summary).to_have_text("Formal reconciliation details")
        assert not detail_requests
        summary.click()
        panel = page.locator("[data-reconciliation-result]")
        expect(panel).to_contain_text("2026-Q4")
        expect(panel.locator("tbody")).to_contain_text("15")
        assert len(detail_requests) == 1
        summary.click()
        with page.expect_response(lambda response: "/api/reconciliation-detail?" in response.url) as reply:
            summary.click()
        assert reply.value.status == 304
        expect(panel).to_contain_text("2026-Q4")
        page.select_option("#reconciliation-target", "Benefit")
        expect(panel.locator("tbody")).to_contain_text("Model!E1")
        expect(panel.locator("tbody")).to_contain_text("18")

        page.select_option("#reconciliation-case", "increased")
        assert slow_started.wait(5)
        page.wait_for_function("document.querySelector('[data-reconciliation-result]').textContent.includes('Loading')")
        page.select_option("#reconciliation-case", "combined")
        expect(panel.locator("tbody")).to_contain_text("20")
        release_slow.set()
        assert slow_finished.wait(5)
        expect(panel.locator("tbody")).not_to_contain_text("19")
        expect(page.locator("#reconciliation-case")).to_have_value("combined")
        panel.locator("tbody [data-reconciliation-cell]").click()
        expect(page.locator("[data-excel-cell='Model!E1']")).to_have_attribute("aria-pressed", "true")
        assert not calls and hashes() == before

        page.goto(url)
        page.locator("#chat-mcp").evaluate("checkbox => { checkbox.checked = true; checkbox.dispatchEvent(new Event('change')); }")
        expect(page.locator("#chat-mcp")).to_be_enabled()
        summary.click()
        expect(panel).to_contain_text("2026-Q4")
        summary.click()
        status = page.evaluate("""async () => {
            const {live} = JSON.parse(document.querySelector('#studio-data').textContent);
            const grant = sessionStorage.getItem(`excel-to-act.live.view.${live.project}.mcp.${live.manifest}.${live.token}`);
            return (await fetch('/api/chat-mcp', {method:'POST', headers: {'X-Studio-Token':live.token},
                body: JSON.stringify({project:live.project, enabled:false, grant})})).status;
        }""")
        assert status == 200
        with page.expect_response(lambda response: "/api/reconciliation-detail?" in response.url) as reply:
            summary.click()
        assert reply.value.status == 403
        expect(panel.locator("tbody")).to_have_count(0)
        expect(panel).to_have_text("Project access is off or has expired. Enable it again in Options.")
        page.evaluate("sessionStorage.clear()")
        page.goto(url)
        selected = Path(cases[0]["report"]["path"])
        original = selected.read_bytes()
        selected.write_bytes(original + b"\n")
        with page.expect_response(lambda response: "/api/reconciliation-detail?" in response.url) as reply:
            summary.click()
        assert reply.value.status == 400
        expect(panel).to_have_text("Reconciliation evidence is missing or has changed. Refresh Studio.")
        selected.write_bytes(original)
        page.evaluate("sessionStorage.clear()")
        page.evaluate("sessionStorage.setItem('excel-to-act.live.view.project.reconciliationFailure', 'expired-job')")
        page.goto(url)
        with page.expect_response(lambda response: "/api/reconciliation-detail?" in response.url) as reply:
            summary.click()
        assert reply.value.status == 400 and "job_id=expired-job" in reply.value.url
        expect(panel.locator("tbody")).to_have_count(0)
        expect(panel).to_have_text("This reconciliation job has expired. Run it again or select the saved report.")
        page.select_option("#reconciliation-record", "saved")
        expect(panel).to_contain_text("2026-Q4")
        page.evaluate("sessionStorage.clear()")
        page.goto(url)
        summary.click()
        expect(panel).to_contain_text("2026-Q4")
        summary.click()
        _, manifest = conversion.load_workflow(root)
        conversion._write_manifest(root, {**manifest, "fixture_revision": "new workflow revision"})
        with page.expect_response(lambda response: "/api/reconciliation-detail?" in response.url) as reply:
            summary.click()
        assert reply.value.status == 400
        expect(panel.locator("tbody")).to_have_count(0)
        page.select_option("#project-select", "other")
        page.wait_for_url("**/?project=other")
        assert "project=other" in page.url
        assert not calls
        browser.close()


@pytest.mark.parametrize("record", ["baseline", "failed"])
def test_live_reconciliation_receipts_keep_status_and_scope(tmp_path, monkeypatch, record):
    from excel_to_act.steps.step5 import workflow as step5
    from excel_to_act.views import studio_probes
    from studio_reconciliation_fixture import create_fixture, put
    from test_studio_live import reconciliation_client, reconciliation_server, run_reconciliation_job

    playwright = pytest.importorskip("playwright.sync_api")
    root, revision, _, receipts = create_fixture(tmp_path / "project", formal=record == "failed")
    if record == "baseline":
        previous = conversion.read_json(root / revision["artifact"]["json"])
        mismatch = {**previous, "status": "not_ready", "mismatch_count": 1, "target_results": {
            **previous["target_results"], "CurrentCharge": {"model": 16, "excel": 14, "matched": False},
        }}
        conversion.append_stage_artifact(root, 5, "validation_report.json", mismatch, "Saved baseline mismatch",
                                         input_stages={4: previous["stage4_artifact_sha256"]})
    else:
        mismatch = {**receipts["increased"], "status": "not_ready", "mismatch_count": 1}
        case = put(root / "stage5" / "cases" / "failed" / "case_report.json", mismatch)
        monkeypatch.setattr(studio_probes, "prepare_exception_reports", lambda *_: [])
        monkeypatch.setattr(step5, "run_variations", lambda *_args, **_kwargs: {
            "tool": "step5.run-variations", "status": "fail", "reason": "Failed case fixture", "stage": "reconcile",
            "case_id": "increased", "completed_case_count": 1, "evidence": {"case_report": case["path"]},
            "result": {"artifact": case["path"], "artifact_sha256": case["sha256"]},
        })
    with reconciliation_server(tmp_path) as server, playwright.sync_playwright() as pw:
        if record == "failed":
            fetch, snapshot = reconciliation_client(server)
            _, state = run_reconciliation_job(fetch, snapshot, "step5-variations")
            assert state["status"] == "error"
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        browser_path = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not browser_path.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=browser_path)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        context = browser.new_context(extra_http_headers={"Authorization": "Basic " + login})
        context.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale: 'en'}));")
        page = context.new_page()
        page.set_default_timeout(5000)
        requests = []
        page.on("request", lambda req: requests.append(req.url) if "/api/reconciliation-detail?" in req.url else None)
        page.goto(f"http://127.0.0.1:{server.server_port}/?project=project&stage=5&view=report")
        page.locator("#reconciliation-detail > summary").click()
        result = page.locator("[data-reconciliation-result]")
        expect = playwright.expect
        expect(result).to_contain_text("Reconciliation failed", timeout=5000)
        if record == "baseline":
            expect(result).to_contain_text("Baseline only")
            expect(result).to_contain_text("Mismatch")
        else:
            target = page.locator("#reconciliation-target")
            expect(result.locator("tbody tr")).to_have_count(2)
            expect(target).to_have_value("")
            expect(target.locator("option:checked")).to_have_text("All outputs")
            assert len(requests) == 1 and "target=" not in requests[0]
            target.select_option("CurrentCharge")
            expect(result.locator("tbody tr")).to_have_count(1)
            expect(result.locator("tbody")).to_contain_text("Current charge")
        browser.close()
