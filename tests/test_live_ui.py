"""Exercise the live workbench against a temporary local project in Chromium."""

from importlib.util import find_spec
from pathlib import Path
import sys
from threading import Event, Thread
from types import SimpleNamespace
from urllib.parse import urlencode

import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_actions, studio_codex, studio_drafts, studio_inputs
from excel_to_act.views.studio_conversation import Conversations
from excel_to_act.views.studio_live import Studio
from excel_to_act.views.studio_server import make_server
from test_studio import studio_workflow  # noqa: F401


def test_live_browser_saves_previews_and_adopts_suggestions(studio_workflow, monkeypatch):  # noqa: F811
    playwright = pytest.importorskip("playwright.sync_api")
    root, _, report, ontology = studio_workflow
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    for stage in (1, 2, 3):
        if stage < 3:
            workflow.append_stage_artifact(root, stage, "report.json", {"status": "pass"}, "Ready")
        for reviewer in ("agent", "human"):
            workflow.record_decision(root, stage, reviewer, "approve", "Synthetic test")
    ontology["outputs"]["premium"]["start_cells"] = ["Projection!A1"]
    design_text = "# Design report\n" + "\n".join(f"## Evidence {i}\nRange {i}" for i in range(30))
    design_text += "\n|Source|Evidence|\n|---|---|\n"
    design_text += "".join(f"|Item {n}|{'x' * 110}|\n" for n in range(1000))
    design_text += '## Final section\nLast record\n```mermaid\nflowchart LR\nm0["Input"]\nm1["GP"]\nm0 --> m1\n```'
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, design_text)
    continue_preview = Event()
    chat_answer = ""
    retry_question = "把测试值改成 23"
    object_question = "Explain this selected object"
    draft_question = "Explain the latest saved definition"
    object_started, finish_object = Event(), Event()
    proposal_versions = []
    has_mcp = find_spec("mcp") is not None
    chat_ports = []
    observed_drafts = []

    def preview(root, data, action, fields, design, log):
        assert action == "step3-preview" and fields == {}
        assert design["targets"][0]["definition"] == "Selected premium"
        assert continue_preview.wait(20)
        log("Preview report prepared")
        return {"status": "pass", "markdown": "# Current design preview"}

    def discover(data, mode, message, keys, history, stage, log, *, invoke=None):
        if mode == "chat" and message == draft_question:
            saved = data["designDraft"]["targets"][0]["definition"]
            observed_drafts.append((data["live"]["version"], saved, keys, invoke is not None))
            return {"answer": saved, "suggestions": []}
        if mode == "chat" and message == object_question:
            assert keys == ["output:premium"]
            object_started.set()
            assert finish_object.wait(10)
            return {"answer": "Suggested wording for the selected object", "decision": "uncertain", "suggestions": [
                {"key": "output:premium", "changes": {"label": "Proposed premium"},
                 "source": "Projection!A1", "reason": "Synthetic selected-object evidence"}]}
        if mode == "chat" and message == retry_question:
            assert stage == 3
            proposal_versions.append(data["live"]["version"])
            if len(proposal_versions) == 1:
                other_studio = Studio(root.parent.parent, root.parent.name)
                other_data = other_studio.snapshot(root.parent.name)
                packet = other_data["live"]["draft"] or studio_drafts.empty_packet(other_data)
                packet["suggestions"].append({
                    "key": "output:premium", "source": "Projection!A1", "reason": "Independent review",
                    "changes": {"definition": "Concurrent suggestion"},
                })
                binding = {k: other_data["live"][k] for k in ("project", "manifest", "version")}
                other_studio.post("save", {**binding, "fingerprint": other_data["fingerprint"], "packet": packet})
            return {"answer": "请确认候选方案", "decision": "uncertain", "suggestions": [],
                    "proposal": {"action": "configure", "instruction": message, "inputs": [], "outputs": ["GP"]}}
        if mode == "chat":
            chat_ports.append(data.get("chat_mcp_port"))
            if has_mcp and len(chat_ports) == 1:
                raise ValueError("Simulated chat failure")
            return {"answer": chat_answer, "decision": "uncertain", "suggestions": []}
        assert mode == "discover" and keys == ["output:premium"]
        assert data["designDraft"]["targets"][0]["definition"] == "Selected premium"
        log("Discovery completed")
        return {"answer": "Candidate based on the formula evidence.", "decision": "uncertain",
                "suggestions": [{"key": "output:premium", "changes": {"label": "Gross premium"},
                                 "source": "Projection!A1", "reason": "Output binding"}]}

    monkeypatch.setattr(studio_actions, "run_action", preview)
    monkeypatch.setattr(studio_codex, "run_codex", discover)
    monkeypatch.setattr(studio_inputs, "recommendation_intent", lambda message, language, **kwargs: None)
    monkeypatch.setattr(Conversations, "app_server", lambda self: SimpleNamespace(verify=lambda: None))
    with make_server(root.parent.parent, root.parent.name, chat_mcp=has_mcp) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            browser = pw.chromium.launch(executable_path=binary)
            context = browser.new_context(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 1440, "height": 900})
            page = context.new_page()
            page.set_default_timeout(6000)
            errors = []
            page.on("pageerror", lambda error: errors.append(str(error)))
            url = f"http://127.0.0.1:{server.server_port}"
            page.goto(url)
            data = page.locator("#studio-data").evaluate("el => JSON.parse(el.textContent)")
            binding = {k: data["live"][k] for k in ("project", "manifest", "version")}
            binding.update(fingerprint=data["fingerprint"], stage=3)
            linked = context.new_page()
            linked.on("pageerror", lambda error: errors.append(str(error)))
            writes = []
            linked.on("request", lambda request: writes.append(request.url) if request.method == "POST" else None)

            def open_link(**params):
                linked.goto(url.replace("127.0.0.1", "localhost") + "/?" + urlencode(binding | params))

            def ask_cli(tab, message):
                tab.fill("#codex-input", message)
                tab.click("#chat-options summary")
                tab.click("#conversation-cli")

            open_link(view="json")
            playwright.expect(linked.locator('[data-pane="json"]')).to_be_visible()
            playwright.expect(linked.locator('[data-pane="json"] details').first).to_be_visible()
            playwright.expect(linked.locator("#stage-report")).to_be_hidden()
            open_link(view="evidence")
            for kind, excerpt in (("md", "Last record"), ("json", "Projection!A1")):
                with context.expect_page() as opened:
                    linked.click(f'[data-pane="evidence"] [data-action="open-record"][data-value*="kind={kind}"]')
                raw = opened.value
                playwright.expect(raw.locator("pre")).to_contain_text(excerpt)
                assert raw.url == "about:blank" and raw.evaluate("window.opener === null")
                raw.close()
            open_link(view="graph", key="output:premium")
            playwright.expect(linked.locator("#detail")).to_contain_text("output:premium")
            open_link(view="overview", key="output:premium")
            playwright.expect(linked.locator(".focal button")).to_have_attribute("data-value", "output:premium")
            open_link(view="boundary")
            playwright.expect(linked.locator("#stage-report")).to_contain_text("Pending boundaries")
            open_link(view="graph", key="output:unknown")
            playwright.expect(linked.locator("#studio-link-error")).to_contain_text("没有链接所指")
            assert linked.locator("#graph").count() == 0
            open_link(view="json", manifest="outdated")
            playwright.expect(linked.locator("#studio-link-error")).to_contain_text("版本与当前工作台不同")
            playwright.expect(linked.locator('[data-pane="json"]')).to_be_hidden()
            open_link(view="matrix", matrixRevision="outdated")
            playwright.expect(linked.locator("#studio-link-error")).to_contain_text("版本与当前工作台不同")
            assert not writes

            def display_url(**params):
                return url + "/?" + urlencode(binding | params)

            report_link = display_url(view="report")
            chat_answer = (
                f"可查看这两项。[设计报告]({report_link})\n"
                + report_link.replace("127.0.0.1", "localhost") + "\n"
                + display_url(view="json") + "。\n"
                + "[旧报告](" + display_url(view="report", version=999) + ")\n"
                + "[站外](https://example.org/?" + urlencode(binding | {"view": "report"}) + ")\n"
                + "[其他端口](" + report_link.replace(f":{server.server_port}/", ":1/") + ")\n"
                + "[任务](" + report_link.replace("/?", "/api/run?") + ")"
            )
            linked.click("#steps [data-value='0']")
            linked.click("#chat-options > summary")
            assert linked.is_visible("#chat-mcp") == has_mcp
            if has_mcp:
                assert not linked.is_checked("#chat-mcp")
                linked.check("#chat-mcp")
                playwright.expect(linked.locator("#chat-context")).to_contain_text("只读查询")
            linked.click("#chat-options > summary")
            ask_cli(linked, "把备注整理成表格")
            if has_mcp:
                retry = linked.locator('[data-conversation-retry="cli"]')
                retry.wait_for()
                linked.click("#chat-options > summary")
                linked.uncheck("#chat-mcp")
                linked.click("#chat-options > summary")
                retry.click()
            assistant = linked.locator(".message.assistant").last
            actions = assistant.locator("[data-action=studio-link]")
            playwright.expect(actions).to_have_count(3)
            assert chat_ports == ([server.server_port, None] if has_mcp else [None])
            assert not assistant.locator("[data-action=project-message], a").count()
            assert not linked.locator("#projected-message").count()
            assert "提取源文件" in linked.inner_text("#main h1")
            writes.clear()
            assistant.get_by_role("button", name="设计报告").click()
            work_report = linked.locator('[data-workspace-view="report"]')
            playwright.expect(work_report).to_contain_text("Design report")
            linked.locator('[data-workspace-action="pin"]').click()
            assistant.get_by_role("button", name="在中间展示", exact=True).click()
            playwright.expect(linked.locator('[data-workspace-view="json"]')).to_be_visible()
            linked.locator('[data-workspace-action="split"]').click()
            playwright.expect(work_report).to_be_visible()
            playwright.expect(linked.locator("#workspace-panes")).to_have_class("workspace-split")
            assistant.get_by_role("button", name="旧报告").click()
            playwright.expect(linked.locator("#studio-link-error")).to_contain_text("版本与当前工作台不同")
            assert not writes
            linked.fill("#codex-input", "请给出当前报告地址")
            linked.click('#codex-form button[value="chat"]')
            app_reply = linked.locator("#conversation-messages .assistant").last
            playwright.expect(app_reply.get_by_role("link")).to_have_count(2)
            assert not app_reply.get_by_role("link", name="旧报告").count()
            app_reply.get_by_role("link", name="设计报告").click()
            playwright.expect(work_report).to_contain_text("Design report")
            playwright.expect(linked.locator('[data-workspace-view="report"]')).to_have_count(1)
            linked.close()
            assert page.is_visible("#codex") and not page.locator("#workspace-mode").count()
            assert not page.is_checked("#chat-mcp")
            page.click("#chat-options > summary")
            page.click('#tools [data-value="graph"]')
            assert not page.is_visible("#import") and not page.is_visible("#export")
            other = context.new_page()
            other.goto(url)
            other.click("#chat-options > summary")
            other.click('#tools [data-value="graph"]')
            page.click("#codex [data-action=edit]")
            page.fill("[name=definition]", "Selected premium")
            page.click("#edit .primary")
            playwright.expect(page.locator("#saved")).to_contain_text("版本 1")
            other.click("#codex [data-action=edit]")
            other.fill("[name=definition]", "Other window")
            other.click("#edit .primary")
            playwright.expect(other.locator("#saved")).to_have_text("草稿未保存")
            assert "版本冲突" in other.inner_text("#toast")
            assert "Other window" in other.inner_text("#detail")
            other.on("dialog", lambda dialog: dialog.accept())
            other.reload()
            other.click("#recover-draft")
            assert "Other window" in other.inner_text("#dialog")
            assert "Selected premium" in other.inner_text("#dialog")
            other.close()
            page.reload()
            assert "Selected premium" in page.inner_text("#detail")
            page.click("#steps [data-value='6']")
            assert "等待上游完成" in page.inner_text(".guide-next")
            page.click(".stage-extras > summary")
            page.click(".guide-blocked summary")
            assert "请先完成第 3 步的审批" in page.inner_text(".guide-blocked")
            assert page.locator(".guide-blocked button").first.is_disabled()
            page.click("#chat-options > summary")
            page.click(".guide-next [data-action=stage]")
            assert "分析与设计" in page.inner_text("main h1")
            page.click("#steps [data-value='2']")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "approvals")
            assert "待审" in page.inner_text(".approvals")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "report")
            page.select_option("#report-section", label="Evidence 21")
            assert page.locator("#stage-report").evaluate("el => el.scrollTop") > 0
            page.fill("#report-search", "Range 2")
            playwright.expect(page.locator("#report-hits")).to_have_text("1 / 11")
            page.click("#report-next")
            assert "Range 20" in page.inner_text(".report-hit")
            assert page.locator("#stage-report tr").count() < 201
            page.click("#page-forward")
            assert page.inner_text("#stage-report th:first-child") == "Source"
            page.fill("#report-search", "Item 957")
            playwright.expect(page.locator(".report-hit")).to_contain_text("Item 957")
            page.select_option("#report-section", label="Final section")
            assert "Last record" in page.inner_text("#stage-report")
            assert page.locator(".module-flow b").all_text_contents() == ["Input", "GP"]
            with page.expect_response("**/api/display"):
                page.fill("#codex-input", "展示第 3 步 JSON")
                page.press("#codex-input", "Enter")
            page.wait_for_selector(".json-tree details[open] p")
            assert not page.is_visible("#stage-report")
            page.reload()
            page.click("#chat-history")
            assert "展示第 3 步 JSON" in page.inner_text("#codex-messages")
            page.click("#chat-history")
            if not page.is_visible("[data-value='step3-preview']"):
                page.click(".stage-extras > summary")
            page.click("[data-value='step3-preview']")
            assert not page.is_visible("#action-form")
            page.click("#codex-job-actions [data-action=job-pause]")
            playwright.expect(page.locator("#job-status")).to_contain_text("等待暂停")
            assert page.inner_text("#codex-job-actions") == "取消暂停"
            continue_preview.set()
            playwright.expect(page.locator("#job-status")).to_contain_text("已暂停")
            page.click("#codex-job-actions [data-action=job-resume]")
            page.get_by_text("Current design preview").wait_for()
            page.click("#projected-message button")
            page.click("#chat-options > summary")
            page.click("[data-action=page][data-value=graph]")
            if not page.is_visible("#codex"):
                page.click("#open-codex")
            assert page.is_visible("#codex")
            assert page.locator("#detail").bounding_box()["x"] + page.locator("#detail").bounding_box()["width"] \
                <= page.locator("#codex").bounding_box()["x"]
            page.press("#codex-resize", "ArrowLeft")
            assert page.get_attribute("#codex-resize", "aria-valuenow") == "420"
            page.click("#chat-options > summary")
            page.click("#codex-form button[value=discover]")
            page.get_by_text("Candidate based on the formula evidence.").wait_for()
            assert page.is_visible("#codex")
            page.locator('#codex-messages [data-action="project-message"]').last.click()
            assert "Candidate based on the formula evidence." in page.inner_text("#projected-message")
            assert not page.is_visible("#graph")
            page.click("#projected-message button")
            assert page.is_visible("#graph")
            page.click("#job-detail summary")
            assert "Discovery completed" in page.inner_text("#job-logs")
            page.click(".codex-head [data-action=codex]")
            assert not page.is_visible("#codex")
            page.click("#open-codex")
            page.click("#codex [data-action=edit-suggestion]")
            assert page.input_value("#edit [name=label]") == "Gross premium"
            assert page.input_value("#edit [name=definition]") == "Selected premium"
            page.fill("#edit [name=label]", "Gross premium (reviewed)")
            page.click("#edit .primary")
            playwright.expect(page.locator("#saved")).to_contain_text("版本 3")
            assert "Gross premium (reviewed)" in page.inner_text("#detail")
            page.reload()
            assert "Gross premium (reviewed)" in page.inner_text("#detail")
            assert not page.locator("#codex [data-action=accept]").count()
            page.click("#chat-options > summary")
            page.click("[data-action=page][data-value=history]")
            page.click("[data-action=versions]")
            page.on("dialog", lambda dialog: dialog.accept())
            page.click("[data-action=restore-version][data-value='0']")
            playwright.expect(page.locator("#saved")).to_contain_text("版本 4")
            page.click("#chat-options > summary")
            page.click("[data-action=page][data-value=graph]")
            assert "Gross premium" not in page.inner_text("#detail")
            for width in (1024, 390):
                page.set_viewport_size({"width": width, "height": 800})
                page.click("#open-codex")
                assert page.is_visible("#codex-scrim")
                assert page.get_attribute("#codex", "aria-modal") == "true"
                assert page.locator("#live-header").evaluate("el => el.inert")
                page.press("#codex-input", "Escape")
                assert not page.is_visible("#codex")
                assert not page.locator("#live-header").evaluate("el => el.inert")
                assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
            page.set_viewport_size({"width": 1440, "height": 900})
            page.click("#steps [data-value='2']")
            ask_cli(page, retry_question)
            playwright.expect(page.locator("#conversation-messages [role=alert]").last).to_contain_text("项目版本或只读授权已变更")
            playwright.expect(page.locator("#conversation-messages .user").last).to_contain_text(retry_question)
            assert not page.locator("[data-action=chat-apply]").count()
            assert proposal_versions == [4]
            page.reload()
            page.click("#steps [data-value='2']")
            failed = page.locator("[data-conversation-request]").filter(has_text=retry_question)
            with page.expect_request(lambda request: request.method == "POST" and request.url.endswith("/api/conversation")) as send:
                failed.locator('[data-conversation-retry="cli"]').click()
            assert send.value.post_data_json["version"] == 5
            assert send.value.post_data_json["stage"] == 3
            playwright.expect(page.locator("[data-action=chat-apply]")).to_be_visible()
            assert proposal_versions == [4, 5]

            page.click("#chat-options summary")
            page.click('[data-action="page"][data-value="graph"]')
            page.select_option("#codex-scope", "current")
            ask_cli(page, object_question)
            assert object_started.wait(5)
            page.click("#codex [data-action=edit]")
            page.fill("#edit [name=definition]", "Unsaved synthetic definition")
            finish_object.set()
            playwright.expect(page.locator("#conversation-messages .assistant").last).to_contain_text("Suggested wording")
            playwright.expect(page.locator("#edit [name=definition]")).to_have_value("Unsaved synthetic definition")
            assert Studio(root.parent.parent, root.parent.name).snapshot(root.parent.name)["live"]["version"] == 5
            page.click("#edit .primary")
            playwright.expect(page.locator("#saved")).to_contain_text("版本 6")
            assert "Unsaved synthetic definition" in page.inner_text("#detail")
            ask_cli(page, object_question)
            page.locator("[data-conversation-suggestions]").click()
            playwright.expect(page.locator("#saved")).to_contain_text("版本 7")
            packet = Studio(root.parent.parent, root.parent.name).snapshot(root.parent.name)["live"]["draft"]
            assert any(item["changes"].get("label") == "Proposed premium" for item in packet["suggestions"])
            assert packet["log"][-1]["changes"]["definition"] == "Unsaved synthetic definition"
            page.click("#chat-options summary")
            page.click('[data-action="page"][data-value="graph"]')
            for transport, revision in (("cli", 8), ("app", 9)):
                saves = []
                page.route("**/api/save", lambda route: saves.append(route))
                page.click("#codex [data-action=edit]")
                definition = f"Freshly saved {transport} definition"
                page.fill("#edit [name=definition]", definition)
                with page.expect_request("**/api/save"):
                    page.click("#edit .primary")
                page.select_option("#codex-scope", "current")
                if transport == "cli":
                    ask_cli(page, draft_question)
                else:
                    page.fill("#codex-input", draft_question)
                    page.click('button[value="chat"]')
                playwright.expect(page.locator('[data-conversation-state="pending"]')).to_be_visible()
                assert len(observed_drafts) == revision - 8
                page.select_option("#codex-scope", "none")
                assert len(saves) == 1
                with page.expect_request(lambda request: request.method == "POST" and request.url.endswith("/api/conversation")) as send:
                    saves[0].continue_()
                assert send.value.post_data_json["version"] == revision
                playwright.expect(page.locator("#conversation-messages .assistant").last).to_contain_text(definition)
                assert observed_drafts[-1] == (revision, definition, ["output:premium"], transport == "app")
                page.unroute("**/api/save")

            page.route("**/api/save", lambda route: route.fulfill(status=400, json={"error": "Synthetic save failure"}))
            page.click("#codex [data-action=edit]")
            page.fill("#edit [name=definition]", "This definition could not be saved")
            page.click("#edit .primary")
            ask_cli(page, draft_question)
            playwright.expect(page.locator("#saved")).to_have_text("草稿未保存")
            playwright.expect(page.locator("#codex-input")).to_have_value(draft_question)
            playwright.expect(page.locator("#detail")).to_contain_text("This definition could not be saved")
            assert len(observed_drafts) == 2
            assert not errors
            browser.close()
        finally:
            server.shutdown()
            worker.join()
