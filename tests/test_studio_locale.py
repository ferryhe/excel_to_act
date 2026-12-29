"""Exercise Studio language and color preferences in Chromium."""

from pathlib import Path
import sys
from threading import Thread

import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views.studio import build_studio
from excel_to_act.views.studio_server import make_server
from test_batch_order import save_basis
from test_studio import studio_reconciliation, studio_workflow  # noqa: F401


def test_studio_locale_and_theme(studio_workflow, studio_reconciliation, tmp_path):  # noqa: F811
    playwright = pytest.importorskip("playwright.sync_api")
    root, _, report, ontology = studio_workflow
    # The live Studio discovers project/workflow directories.
    projects = tmp_path / "projects"
    project = projects / "locale"
    project.mkdir(parents=True)
    root = root.rename(project / "workflow")
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    workflow.append_stage_artifact(root, 1, "source.json", {"status": "pass"}, "# 原始源报告")
    workflow.record_decision(root, 1, "agent", "approve", "独立复核原文")
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "# 原始设计报告")
    workflow.append_stage_artifact(root, 5, "validation_report.json", studio_reconciliation, "# Validation evidence")
    plan = save_basis(root, ["P", "PT", "S"])
    snapshot = tmp_path / "studio.html"
    build_studio(root, snapshot, reports_only=True)
    with make_server(projects, project.name) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            browser = pw.chromium.launch(executable_path=binary)
            context = browser.new_context(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 390, "height": 844}, color_scheme="light")
            page = context.new_page()
            page.set_default_timeout(5000)
            errors = []
            page.on("pageerror", lambda error: errors.append(str(error)))
            page.goto(f"http://127.0.0.1:{server.server_port}")
            second = context.new_page()
            second.goto(page.url)
            page.locator("#steps [data-value='7']").click()
            order = page.locator("#batch-order")
            playwright.expect(order).to_contain_text("保单优先")
            playwright.expect(order).to_contain_text("外层 保单，内层 情景")
            playwright.expect(order).to_contain_text("P 1 · PT 1 · S 1 · ST 0")
            page.locator("#steps [data-value='4']").click()
            scope = page.locator("#output-validation-scope")
            playwright.expect(scope).to_contain_text("本次合同的验证范围")
            playwright.expect(scope).to_contain_text("<GP>")
            playwright.expect(scope).to_contain_text("6 / 6 个情景数值一致")
            playwright.expect(scope).to_contain_text("新发现的单个分支结果 0")
            playwright.expect(scope).to_contain_text("此前未见的分支与动态范围组合 6")
            page.locator("#steps [data-value='0']").click()
            playwright.expect(page.locator(".guide-next h2")).to_have_text("待人工确认")
            light = page.locator(".approvals").evaluate("(el) => getComputedStyle(el).backgroundColor")
            page.get_by_role("button", name="Switch to English").click()
            playwright.expect(page.locator("html")).to_have_attribute("lang", "en")
            playwright.expect(second.locator("html")).to_have_attribute("lang", "en")
            second.close()
            playwright.expect(page.locator(".guide-next h2")).to_have_text("Human confirmation required")
            playwright.expect(page.locator(".approvals")).to_contain_text("Approval history")
            playwright.expect(page.locator(".approvals")).to_contain_text("独立复核原文")
            playwright.expect(page.locator("#stage-report")).to_contain_text("原始源报告")
            page.locator("#steps [data-value='7']").click()
            playwright.expect(order).to_contain_text("Policy first")
            playwright.expect(order).to_contain_text("Outer loop Policy, inner loop Scenario")
            page.locator("#steps [data-value='4']").click()
            playwright.expect(scope).to_contain_text("Validation scope for this contract")
            playwright.expect(scope).to_contain_text("Branch outcomes matching between the source formula trace and the Python model 8 / 8")
            playwright.expect(scope).to_contain_text("Excel recalculation checks output and formula values.")
            playwright.expect(scope).to_contain_text("Previously unobserved combinations of branches and dynamic ranges 6")
            playwright.expect(page.locator("#comparison-summary")).to_contain_text("32")
            page.locator("#steps [data-value='0']").click()
            page.click("#open-codex")
            page.get_by_role("button", name="Approve as human").first.click()
            playwright.expect(page.locator("#dialog")).to_contain_text("I reviewed the current report")
            page.get_by_role("button", name="Cancel").click()
            page.click(".codex-head [data-action=codex]")
            page.get_by_role("button", name="Switch to dark mode").click()
            playwright.expect(page.locator("html")).to_have_attribute("data-theme", "dark")
            assert page.locator(".approvals").evaluate("(el) => getComputedStyle(el).backgroundColor") != light
            assert page.evaluate("document.documentElement.scrollWidth") == 390
            page.reload()
            playwright.expect(page.locator("html")).to_have_attribute("lang", "en")
            playwright.expect(page.locator("html")).to_have_attribute("data-theme", "dark")
            page.get_by_role("button", name="Open Codex").click()
            playwright.expect(page.locator("#codex-input")).to_have_attribute(
                "placeholder", "Ask a question or say “Show Step 2 JSON”…"
            )
            (root / plan["json"]).write_text("Changed")
            page.reload()
            page.locator("#steps [data-value='7']").click()
            playwright.expect(order).to_contain_text("The Step 4 classification evidence is stale.")
            assert "Policy first" not in order.inner_text()
            offline = context.new_page()
            offline.goto(snapshot.as_uri())
            offline.locator("#steps [data-value='7']").click()
            playwright.expect(offline.locator("#batch-order")).to_contain_text("保单优先")
            offline.close()
            page.goto(snapshot.as_uri())
            page.get_by_role("button", name="Switch to English").click()
            playwright.expect(page.locator("#main h1")).to_have_text("Ontology graph")
            assert not page.locator('#tools [data-value="review"]').count()
            page.get_by_role("button", name="Refine ontology (optional)").click()
            playwright.expect(page.locator("#main h1")).to_have_text("Refine ontology (optional)")
            page.get_by_role("button", name="Back to ontology editor").click()
            playwright.expect(page.locator("#keyword")).to_have_attribute("placeholder", "Name, address, formula, or definition")
            page.get_by_role("button", name="Edit definition").click()
            playwright.expect(page.locator("#dialog")).to_contain_text("Business definition")
            page.get_by_role("button", name="Cancel").click()
            page.get_by_role("button", name="切换到中文").click()
            playwright.expect(page.locator("#main h1")).to_have_text("本体图谱")
            assert not errors
            browser.close()
        finally:
            server.shutdown()
            worker.join()
