"""Exercise the offline editor when Playwright and a browser are available."""

import json
from pathlib import Path
import sys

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
