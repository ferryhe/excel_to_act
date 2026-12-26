"""Scoped executable previews, using synthetic workflows and simulated Codex output."""

from base64 import b64encode
from contextlib import contextmanager
import os
from pathlib import Path
import re
import sys
from threading import Event
from time import monotonic, sleep
from uuid import uuid4

import pytest
from test_studio import studio_workflow  # noqa: F401
from test_studio_conversation import SimulatedApp, _intent, _native_chat, _wait, _workbook_answer
from test_studio_live import reconciliation_server, request_body, wait
from test_studio_matrix_native import scalar_model  # noqa: F401
from test_studio_projects import write_config

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_codex, studio_inputs
from excel_to_act.views.studio_conversation import Conversations
from excel_to_act.views.studio_live import Job, Studio


_GENERATE = {"action": "matrix-generate", "inputs": ["Model!A1"], "outputs": ["Result"],
             "fields": [{"name": "Model!A1", "value": "15"}]}


def _session(studio, project):
    body = {"project": project, "session": str(uuid4())}
    assert studio.post("action-plan", {**body, "action": "open"}) == {}
    return body


def _binding(studio, session, *, stage=3):
    data = studio.snapshot(session["project"])
    live = data["live"]
    return {**session, "manifest": live["manifest"], "fingerprint": data["fingerprint"], "version": live["version"],
            "matrixRevision": (live.get("matrix") or {}).get("revision"), "stage": stage,
            "step": f"step-{stage}", "stageRevision": data["stages"][stage - 1]["revision"]}


def _ask_result(studio, session, monkeypatch, intent, *, stage=3, use_mcp=None,
                message="Preview this change before applying it", classifier=None):
    def invoke(task, **kwargs):
        schema = kwargs["response_schema"]["properties"]
        if "intent" in schema:
            return classifier or {"intent": "chat", "target": ""}
        assert intent["action"] in schema["action"]["enum"], task
        return {"answer": "Please check the scope", "instruction": "", "inputs": [], "outputs": [],
                "fields": [], **intent}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    body = {**_binding(studio, session, stage=stage), "actionSession": session["session"], "action": "start",
            "request": str(uuid4()), "message": message, "transport": "cli",
            "useMcp": bool(use_mcp), "mcpGrant": use_mcp, "conversation": True}
    studio.post("conversation", body)
    until = monotonic() + 8
    while monotonic() < until:
        turn = studio.post("conversation", {**body, "action": "state"})["turns"][0]
        if turn["status"] not in ("pending", "running"):
            assert turn["status"] == "completed", turn
            return turn
        sleep(0.02)
    pytest.fail("Conversation did not complete")


def _ask(studio, session, monkeypatch, intent, **kwargs):
    return _ask_result(studio, session, monkeypatch, intent, **kwargs)["actionPlan"]


def _plan(studio, session, plan, action, **extra):
    return studio.post("action-plan", {**session, "id": plan["id"], "action": action, **extra})["plan"]


def _job(studio, session, plan, *, timeout=8):
    until = monotonic() + timeout
    while monotonic() < until:
        result = _plan(studio, session, plan, "state")
        if result["status"] != "running":
            return result
        sleep(0.02)
    pytest.fail("Action job did not complete")


def _generate(studio, session, monkeypatch):
    plan = _ask(studio, session, monkeypatch, _GENERATE)
    _plan(studio, session, plan, "confirm", confirmed=True)
    result = _job(studio, session, plan)
    assert result["status"] == "done", result


def _approve_design(studio, root):
    project = root.parent.name

    def run(action, **fields):
        body = request_body(studio.snapshot(project), action=action, fields=fields)
        result = wait(studio, studio.post("run", body))
        assert result["status"] == "done", result

    def approve():
        for actor in ("agent", "human"):
            workflow.record_decision(root, 3, actor, "approve", "Synthetic review")

    run("step3-input", outputs="Result")
    approve()
    run("step3-semantics")
    run("step3-submit")
    approve()
    return workflow.current_revision(workflow.load_workflow(root)[1], 3)


def test_cancel_confirm_and_preview_same_exact_case(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    cancelled = _ask(studio, session, monkeypatch, _GENERATE)
    matrix_path = root / "studio-work" / "matrix.json"
    assert not matrix_path.exists()
    assert _plan(studio, session, cancelled, "cancel")["status"] == "cancelled"
    assert _plan(studio, session, cancelled, "confirm", confirmed=True)["status"] == "cancelled"
    assert not matrix_path.exists()

    preview = _ask(studio, session, monkeypatch, _GENERATE)
    assert preview["after"]["inputs"] == {"Model!A1": [15]}
    started = _plan(studio, session, preview, "confirm", confirmed=True)
    finished = _job(studio, session, preview)
    assert finished["status"] == "done", finished
    assert _plan(studio, session, preview, "confirm", confirmed=True)["job"]["id"] == started["job"]["id"]
    saved = workflow.read_json(matrix_path)
    case = saved["cases"][1]["id"]
    fields = {"case": case, "address": "Model!A1", "value": "19"}
    compare = studio.post("action-plan", {**_binding(studio, session), "action": "preview",
                                         "intent": {"id": "matrix-case", "fields": fields}})["plan"]
    chat = _ask(studio, session, monkeypatch, {"action": "matrix-case",
                 "fields": [{"name": key, "value": val} for key, val in fields.items()]})
    assert {k: compare[k] for k in ("scope", "versions", "before", "after", "effects")} == {
        k: chat[k] for k in ("scope", "versions", "before", "after", "effects")}
    assert compare["id"] == chat["id"]
    assert compare["before"] == {"value": 15} and compare["after"] == {"value": 19}
    different = {**fields, "value": "20"}
    stale = studio.post("action-plan", {**_binding(studio, session), "action": "preview",
                                       "intent": {"id": "matrix-case", "fields": different}})["plan"]
    assert workflow.read_json(matrix_path) == saved
    _plan(studio, session, compare, "confirm", confirmed=True)
    assert _job(studio, session, compare)["status"] == "done"
    assert _plan(studio, session, stale, "confirm", confirmed=True)["status"] == "stale"
    assert workflow.read_json(matrix_path)["cases"][1]["values"] == {"Model!A1": 19}


@pytest.mark.parametrize("with_tools", [False, True], ids=["mcp-off", "mcp-on"])
def test_granted_verification_chat_previews_and_runs_only_after_confirmation(scalar_model, monkeypatch, with_tools):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    studio.chat_mcp_port = 12345
    session = _session(studio, root.parent.name)
    grant = studio.post("chat-mcp", {**_binding(studio, session), "enabled": True})["grant"] if with_tools else None
    message = "先识别影响 Result 的输入，分类后用 Excel 实算"
    executed = []

    def recommend(source, digest, selectors, goal, locale, log, *, out, origin):
        executed.append((selectors, goal, origin, digest))
        return {}

    monkeypatch.setattr(studio_inputs, "recommend", recommend)
    monkeypatch.setattr(studio_inputs, "studio_summary", lambda *_: "Saved verification result")
    source_files = {path: path.read_bytes() for path in root.rglob("*") if path.is_file()}
    turn = _ask_result(studio, session, monkeypatch, {"action": "answer"}, use_mcp=grant,
                       message="哪些输入影响 GP？依据在哪？")
    assert "actionPlan" not in turn and not executed
    options = {"use_mcp": grant, "message": message, "classifier": {"intent": "verify_inputs", "target": "Result"}}
    intent = {"action": "verify-inputs", "outputs": ["Result"]}
    cancelled = _ask(studio, session, monkeypatch, intent, **options)
    assert cancelled["after"]["outputs"] == ["Result"] and cancelled["formal"]
    assert _plan(studio, session, cancelled, "cancel")["status"] == "cancelled"
    assert _plan(studio, session, cancelled, "confirm", confirmed=True, acknowledged=True)["status"] == "cancelled"
    assert not executed and all(path.read_bytes() == before for path, before in source_files.items())
    direct = studio.post("verify-inputs", {**_binding(studio, session), "message": message,
                                          "locale": "zh-CN", "selectors": ["Result"]})
    assert wait(studio, direct)["status"] == "error" and not executed

    preview = _ask(studio, session, monkeypatch, intent, **options)
    with pytest.raises(ValueError, match="明确确认"):
        _plan(studio, session, preview, "confirm", confirmed=True)
    assert not executed
    accepted = _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)
    finished = _job(studio, session, preview)
    assert finished["status"] == "done" and finished["job"]["result"]["recommendation"] == "Saved verification result"
    assert _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)["job"]["id"] == accepted["job"]["id"]
    assert executed == [(["Result"], message, "chat", preview["versions"]["source"])]
    assert all(path.read_bytes() == before for path, before in source_files.items())


def test_granted_chat_and_comparison_share_cancel_and_revocation(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    studio.chat_mcp_port = 12345
    session = _session(studio, root.parent.name)
    _generate(studio, session, monkeypatch)
    binding = _binding(studio, session)
    grant = studio.post("chat-mcp", {**binding, "enabled": True})["grant"]
    case = studio.snapshot(root.parent.name)["live"]["matrix"]["cases"][1]["id"]
    fields = {"case": case, "address": "Model!A1", "value": "19"}
    intent = {"action": "matrix-case", "fields": [{"name": k, "value": v} for k, v in fields.items()]}

    def comparison():
        return studio.post("action-plan", {**binding, "action": "preview", "mcpGrant": grant,
                           "intent": {"id": "matrix-case", "fields": fields}})["plan"]

    chat = _ask(studio, session, monkeypatch, intent, use_mcp=grant)
    row = comparison()
    assert chat["id"] == row["id"]
    assert _plan(studio, session, row, "cancel")["status"] == "cancelled"
    assert _plan(studio, session, chat, "state")["status"] == "cancelled"
    row = comparison()
    assert _ask(studio, session, monkeypatch, intent, use_mcp=grant)["id"] == row["id"]
    studio.post("chat-mcp", {**binding, "enabled": False, "grant": grant})
    assert _plan(studio, session, row, "confirm", confirmed=True)["status"] == "invalidated"
    with pytest.raises(PermissionError):
        comparison()


@pytest.mark.parametrize("scalar_model", ["unrelated"], indirect=True)
def test_matrix_selection_checks_indexed_output_dependencies_in_preview(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    before = {path: path.read_bytes() for path in root.rglob("*") if path.is_file()}
    unrelated = {**_GENERATE, "inputs": ["Model!A2"], "fields": [{"name": "Model!A2", "value": "15"}]}
    error = _ask_result(studio, session, monkeypatch, unrelated)
    assert "actionPlan" not in error and "不是这些输出依赖的源输入 · Model!A2" in error["actionError"]
    accepted = _ask(studio, session, monkeypatch, _GENERATE)
    assert accepted["status"] == "pending" and accepted["after"]["inputs"] == {"Model!A1": [15]}
    assert {path: path.read_bytes() for path in root.rglob("*") if path.is_file()} == before
    assert not (root.parent / ".workflow-studio-evidence").exists()


def test_confirmation_is_bound_to_grant_tab_and_report(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    studio.chat_mcp_port = 12345
    session = _session(studio, root.parent.name)
    other = _session(studio, root.parent.name)
    grant = studio.post("chat-mcp", {**_binding(studio, session), "enabled": True})["grant"]
    intent = {"action": "human-reject", "fields": [{"name": "reason", "value": "Scope incomplete"}]}
    preview = _ask(studio, session, monkeypatch, intent, stage=2, use_mcp=grant)
    assert preview["formal"] and preview["scope"]["report"] == "completed-step"
    assert _plan(studio, other, preview, "confirm", confirmed=True)["status"] == "unavailable"
    studio.post("chat-mcp", {**session, "enabled": False, "grant": grant})
    assert _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)["status"] == "invalidated"
    preview = _ask(studio, session, monkeypatch, intent, stage=2)
    with pytest.raises(ValueError, match="确认"):
        _plan(studio, session, preview, "confirm", confirmed=True)
    assert _plan(studio, session, preview, "state")["status"] == "pending"
    write_config(root.parent.parent)
    generic = studio.page("research")
    assert len(generic["projectContext"]["steps"]) == 2 and not generic["live"].get("actions")
    studio.post("action-plan", {**session, "project": "research", "action": "open"})
    with pytest.raises(PermissionError, match="会话"):
        _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)
    studio.post("action-plan", {**session, "action": "open"})
    assert _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)["status"] == "unavailable"
    preview = _ask(studio, session, monkeypatch, intent, stage=2)
    workflow.record_decision(root, 2, "human", "reject", "Existing external rejection", return_to=2)
    assert _plan(studio, session, preview, "confirm", confirmed=True, acknowledged=True)["status"] == "stale"


def test_ontology_plan_uses_current_text_and_advances_only_the_draft(studio_workflow, monkeypatch):  # noqa: F811
    root, _, report, ontology = studio_workflow
    workflow.append_stage_artifact(root, 3, "analysis_design.json", {**report, "ontology": ontology}, "Released design")
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    change = {"object": "output:premium", "field": "unit", "value": "EUR"}
    plan = _ask(studio, session, monkeypatch, {"action": "ontology-edit", "fields": [
        {"name": key, "value": value} for key, value in change.items()]})
    assert plan["scope"]["report"] == "ontology-draft" and plan["scope"]["object"] == "output:premium"
    assert plan["before"] == {"value": "USD"} and plan["after"] == {"value": "EUR"}
    _plan(studio, session, plan, "confirm", confirmed=True)
    assert _job(studio, session, plan)["status"] == "done"
    data = studio.snapshot(root.parent.name)
    assert data["live"]["version"] == 1 and data["live"]["draft"]["log"][0]["changes"] == {"unit": "EUR"}
    assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest


def test_simulated_app_resumes_v2_thread_and_returns_a_read_only_action_preview(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    prior = _native_chat(studio, root, "Explain the current scope")
    _intent(app)
    thread, _ = _workbook_answer(app, "The input selection is open")
    previous = _wait(studio, prior, lambda turn: turn["status"] == "completed")

    session = _session(studio, root.parent.name)
    body = {**_binding(studio, session), "action": "start", "actionSession": session["session"],
            "request": str(uuid4()), "message": "Use Model!A1 and Result", "conversation": True}
    studio.post("conversation", body)
    _intent(app)
    resumed, turn, params = app.started.get(timeout=5)
    assert resumed == thread and app.threads[thread]["tools"] == []
    assert params["clientUserMessageId"] == body["request"]
    assert "matrix-generate" in params["outputSchema"]["properties"]["action"]["enum"]
    app.finish_json(thread, turn, {"answer": "Preview the requested matrix", "instruction": "", **_GENERATE})
    result = _wait(studio, body, lambda turn: turn["status"] == "completed")
    assert previous["scope"]["versionKey"] == result["scope"]["versionKey"]
    assert result["actionPlan"]["request"] == body["request"]
    assert result["actionPlan"]["after"]["outputs"] == ["Result"]
    assert not (root / "studio-work" / "matrix.json").is_file()


def test_revocation_before_worker_dispatch_retains_receipt_without_writing(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    studio.chat_mcp_port = 12345
    session = _session(studio, root.parent.name)
    grant = studio.post("chat-mcp", {**_binding(studio, session), "enabled": True})["grant"]
    plan = _ask(studio, session, monkeypatch, _GENERATE, use_mcp=grant)
    paused, resume = Event(), Event()
    original = Job.log

    def log(job, message):
        if message == "任务开始":
            paused.set()
            assert resume.wait(5)
        original(job, message)

    monkeypatch.setattr(Job, "log", log)
    try:
        begun = _plan(studio, session, plan, "confirm", confirmed=True)
        assert paused.wait(3)
        assert _plan(studio, session, plan, "confirm", confirmed=True)["job"]["id"] == begun["job"]["id"]
        studio.post("chat-mcp", {**session, "enabled": False, "grant": grant})
    finally:
        resume.set()
    failed = _job(studio, session, plan)
    assert failed["status"] == "error" and "授权" in failed["job"]["error"]
    assert not (root / "studio-work" / "matrix.json").exists()
    restarted = Studio(root.parent.parent)
    restarted.post("action-plan", {**session, "action": "open"})
    assert _plan(restarted, session, plan, "confirm", confirmed=True)["status"] == "unavailable"


def test_decision_rechecks_report_when_business_operation_opens_manifest(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    plan = _ask(studio, session, monkeypatch, {"action": "human-reject", "fields": [
        {"name": "reason", "value": "Reject the specific report in the preview"}]}, stage=2)
    original = workflow.record_decision

    def replace_report(*args, **kwargs):
        workflow.append_stage_artifact(root, 2, "new_report.json", {"status": "pass"}, "New report after authorization")
        return original(*args, **kwargs)

    monkeypatch.setattr(workflow, "record_decision", replace_report)
    _plan(studio, session, plan, "confirm", confirmed=True, acknowledged=True)
    result = _job(studio, session, plan)
    assert result["status"] == "error", result
    revision = workflow.current_revision(workflow.load_workflow(root)[1], 2)
    assert revision["revision"] != plan["versions"]["reportRevision"] and revision["decisions"] == []


@pytest.mark.parametrize("with_excel", [False, True], ids=["synthetic-review", "native-excel"])
def test_review_submit_and_edit_draft_preserves_boundary_decisions(scalar_model, monkeypatch, with_excel):  # noqa: F811
    if with_excel and os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1":
        pytest.skip("Set EXCEL_TO_ACT_TEST_NATIVE=1 on Windows with Microsoft Excel")
    root = scalar_model
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    _generate(studio, session, monkeypatch)
    options = [{"name": "excel", "value": "true"}] if with_excel else []
    review = _ask(studio, session, monkeypatch, {"action": "matrix-review", "fields": options})
    assert ("native-excel" in review["effects"]) is with_excel
    assert review["formal"] is with_excel
    received_checks = []

    def invoke(task, **kwargs):
        received_checks.append(task["excel_checks"])
        return {"answer": "Independent synthetic matrix verdict", "decision": "approve", "suggestions": []}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    _plan(studio, session, review, "confirm", confirmed=True, acknowledged=with_excel)
    result = _job(studio, session, review, timeout=90 if with_excel else 8)
    assert result["status"] == "done", result
    if with_excel:
        assert received_checks[0]["case_count"] == received_checks[0]["numeric_output_count"] == 2
    else:
        assert received_checks == [None]

    submit = _ask(studio, session, monkeypatch, {"action": "matrix-submit"})
    assert submit["formal"] and submit["scope"]["report"] == "input-boundary"
    _plan(studio, session, submit, "confirm", confirmed=True, acknowledged=True)
    result = _job(studio, session, submit)
    assert result["status"] == "done", result
    workflow.record_decision(root, 3, "agent", "approve", "Independent synthetic boundary verdict")
    decision = _ask(studio, session, monkeypatch, {"action": "human-approve",
                    "fields": [{"name": "reason", "value": "Verified exact synthetic scope"}]})
    assert decision["scope"]["report"] == "input-boundary"
    _plan(studio, session, decision, "confirm", confirmed=True, acknowledged=True)
    assert _job(studio, session, decision)["status"] == "done"
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    assert _plan(studio, session, decision, "confirm", confirmed=True, acknowledged=True)["status"] == "done"
    assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest

    current = studio.snapshot(root.parent.name)["live"]["matrix"]
    fields = {"case": current["cases"][1]["id"], "address": "Model!A1", "value": "19"}
    comparison = studio.post("action-plan", {**_binding(studio, session), "action": "preview",
                                            "intent": {"id": "matrix-case", "fields": fields}})["plan"]
    assert _plan(studio, session, comparison, "cancel")["status"] == "cancelled"
    assert studio.snapshot(root.parent.name)["live"]["matrix"] == current
    comparison = studio.post("action-plan", {**_binding(studio, session), "action": "preview",
                                            "intent": {"id": "matrix-case", "fields": fields}})["plan"]
    _plan(studio, session, comparison, "confirm", confirmed=True)
    assert _job(studio, session, comparison)["status"] == "done"
    draft = studio.snapshot(root.parent.name)["live"]["matrix"]
    assert draft["cases"][1]["values"] == {"Model!A1": 19} and not draft.get("submitted")
    assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest


@contextmanager
def _action_browser(root, stage):
    playwright = pytest.importorskip("playwright.sync_api")
    project = root.parent.name
    with reconciliation_server(root.parent.parent, project) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        login = b64encode(f"studio:{server.password}".encode()).decode()
        page = browser.new_page(viewport={"width": 1450, "height": 900},
                                extra_http_headers={"Authorization": "Basic " + login})
        page.set_default_timeout(8000)
        page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences',JSON.stringify({locale:'en'}));")
        url = f"http://127.0.0.1:{server.server_port}/?project={project}&stage={stage}"
        assert page.goto(url).ok
        try:
            yield page, playwright.expect
        finally:
            browser.close()


def _browser_ask(page, expect, monkeypatch, action, question, fields=None):
    def invoke(task, **kwargs):
        properties = kwargs["response_schema"]["properties"]
        if "intent" in properties:
            return {"intent": "chat", "target": ""}
        if action not in properties["action"]["enum"]:
            return {"answer": "This report is available to browse.", "action": "answer"}
        return {"answer": "Check this requested operation", "instruction": "", "inputs": [], "outputs": [],
                "fields": [{"name": key, "value": value} for key, value in (fields or {}).items()], "action": action}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    if page.locator("#codex").is_hidden():
        page.locator('[data-action="codex-show"]:visible').first.click()
    completed = page.locator('[data-conversation-state="completed"]')
    count = completed.count()
    page.locator("#codex-input").fill(question)
    page.locator("#chat-options").evaluate("el=>el.open=true")
    page.locator("#conversation-cli").click()
    expect(completed).to_have_count(count + 1)
    return page.locator("#studio-action-plan")


def test_chromium_returns_to_filtered_difference_and_recovers_lost_confirmation(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    project = root.parent.name
    studio = Studio(root.parent.parent)
    _generate(studio, _session(studio, project), monkeypatch)
    matrix_path = root / "studio-work" / "matrix.json"
    case_id = workflow.read_json(matrix_path)["cases"][1]["id"]
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    with _action_browser(root, 3) as (page, expect):
        errors, receipts = [], []
        page.on("pageerror", lambda error: errors.append(str(error)))
        page.locator('[data-browse-mode="directory"]').click()
        page.locator('[data-directory-category="inputs"] summary').click()
        page.locator('[data-directory-category="inputs"]').get_by_role("button", name="Inputs and scenarios · Scenario draft").click()
        panel = page.locator('[data-workspace-view="matrix"]:visible')
        panel.get_by_role("searchbox").fill(case_id)
        cell = panel.locator(f'[data-scenario-case="{case_id}"] [data-case-address="Model!A1"]')
        cell.get_by_role("button", name="Preview scenario change", exact=False).click()
        page.locator('#matrix-form input[name="value"]').fill("19")
        page.locator("#matrix-form").get_by_role("button", name="Preview").click()
        preview = page.locator("#studio-action-plan")
        expect(preview.locator('[data-plan-status="pending"]')).to_be_visible()
        expect(preview.locator(".action-plan-values section").first).to_contain_text("15")
        expect(preview.locator(".action-plan-values section").last).to_contain_text("19")
        preview.get_by_role("button", name="Return to scenario difference").click()
        expect(cell).to_be_focused()
        expect(panel.get_by_role("searchbox")).to_have_value(case_id)

        def confirm_then_disconnect(route):
            body = route.request.post_data_json
            if body.get("action") != "confirm" or receipts:
                return route.continue_()
            response = route.fetch()
            receipts.append(response.json()["plan"]["job"]["id"])
            route.abort()

        page.route("**/api/action-plan", confirm_then_disconnect)
        preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.get_by_text("Confirmation status is unknown.", exact=False)).to_be_visible()
        preview.get_by_role("button", name="Check status").click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
        preview.get_by_role("button", name="Return to scenario difference").click()
        expect(cell).to_be_focused()
        expect(panel.get_by_role("searchbox")).to_have_value(case_id)
        expect(cell).to_contain_text("19")
        assert len(receipts) == 1 and not errors

        def invoke(task, **kwargs):
            if "intent" in kwargs["response_schema"]["properties"]:
                return {"intent": "chat", "target": ""}
            return {"action": "matrix-case", "answer": "Check this edit", "instruction": "", "inputs": [],
                    "outputs": [], "fields": [{"name": key, "value": value} for key, value in
                    {"case": case_id, "address": "Model!A1", "value": "21"}.items()]}

        monkeypatch.setattr(studio_codex, "_invoke", invoke)
        page.locator("#codex-input").fill("Preview changing this case to 21")
        page.locator("#chat-options").evaluate("el=>el.open=true")
        page.locator("#conversation-cli").click()
        old_preview = page.locator('[data-conversation-action-plan]').last
        expect(old_preview).to_be_visible()
        expect(preview.locator(".action-plan-values section").last).to_contain_text("21")
        cell.get_by_role("button", name="Preview scenario change", exact=False).click()
        page.locator('#matrix-form input[name="value"]').fill("24")
        page.locator("#matrix-form").get_by_role("button", name="Preview").click()
        expect(preview.locator(".action-plan-values section").last).to_contain_text("24")

        started, unblock = Event(), Event()
        original = Job.log

        def log(job, message):
            if message == "任务开始":
                started.set()
                assert unblock.wait(12)
            original(job, message)

        monkeypatch.setattr(Job, "log", log)
        try:
            preview.get_by_role("button", name="Confirm and run").click()
            expect(preview.locator('[data-plan-status="running"]')).to_be_visible()
            assert started.is_set()
            old_preview.click()
            expect(preview.locator(".action-plan-values section").last).to_contain_text("21")
        finally:
            unblock.set()
        expect(page.locator("#project-select")).to_be_enabled(timeout=5000)
        assert workflow.read_json(matrix_path)["cases"][1]["values"] == {"Model!A1": 24}
        assert not errors
        assert (root / workflow.MANIFEST_NAME).read_bytes() == manifest


def test_chromium_approval_is_bound_to_the_displayed_report(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    old = workflow.current_revision(workflow.load_workflow(root)[1], 2)
    current = workflow.append_stage_artifact(root, 2, "new_report.json", {"status": "pass"}, "# New index report")
    workflow.record_decision(root, 2, "agent", "approve", "Synthetic independent review")
    with _action_browser(root, 2) as (page, expect):
        page.locator('[data-browse-mode="directory"]').click()
        page.locator('[data-directory-category="sources"] summary').click()
        directory = page.locator('[data-directory-category="sources"]')
        historical = directory.get_by_role("button", name=f"Report · R{old['revision']}", exact=False)
        historical.click()
        panel = page.locator('[data-workspace-view="report"]:visible')
        expect(panel.locator('[data-workspace-version]')).to_contain_text("Historical version")
        fields = {"reason": "Reviewed the displayed report"}
        preview = _browser_ask(page, expect, monkeypatch, "human-approve", "Approve the displayed historical report", fields)
        expect(preview).to_be_hidden()
        expect(page.locator("#codex-messages")).to_contain_text("Open the current report")

        directory.get_by_role("button", name=f"Report · R{current['revision']}", exact=False).click()
        _browser_ask(page, expect, monkeypatch, "human-approve", "Approve the displayed current report", fields)
        expect(preview.get_by_text("Source versions", exact=False)).to_contain_text(f"R{current['revision']}")
        historical.click()
        expect(panel.locator('[data-workspace-version]')).to_contain_text("Historical version")
        preview.locator("[data-plan-acknowledge]").check()
        preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
    stage = workflow.load_workflow(root)[1]["stages"]["2"]["revisions"]
    assert any(row["reviewer"] == "human" and row["message"] == fields["reason"] for row in stage[-1]["decisions"])
    assert not any(row["message"] == fields["reason"] for row in stage[-2]["decisions"])


def test_chromium_dialogue_displays_generated_design_markdown(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    project = root.parent.name
    studio = Studio(root.parent.parent)

    def run(action, **fields):
        body = request_body(studio.snapshot(project), action=action, fields=fields)
        return wait(studio, studio.post("run", body))

    assert run("step3-input", outputs="Result")["status"] == "done"
    for actor in ("agent", "human"):
        workflow.record_decision(root, 3, actor, "approve", "Synthetic input boundary")
    assert run("step3-semantics")["status"] == "done"
    with _action_browser(root, 3) as (page, expect):
        preview = _browser_ask(page, expect, monkeypatch, "step3-preview", "Preview the current design report in the center")
        preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
        expect(page.locator('#projected-message[data-preview="1"] article')).to_contain_text("Result")
        cards = page.locator("[data-conversation-action-plan]")
        _browser_ask(page, expect, monkeypatch, "human-approve", "Approve the displayed design preview", {"reason": "Reviewed the preview"})
        expect(page.locator("#codex-messages")).to_contain_text("Open the current report")
        expect(cards).to_have_count(1)


def test_chromium_dialogue_opens_the_new_conversion(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    with _action_browser(root, 1) as (page, expect):
        preview = _browser_ask(page, expect, monkeypatch, "step1-rerun", "Start a new conversion from this workbook")
        preview.locator("[data-plan-acknowledge]").check()
        preview.get_by_role("button", name="Confirm and run").click()
        expect(page).to_have_url(re.compile(r"[?]project=studio-conversion-[^&]+$"), timeout=12000)
        assert len(list(root.parent.parent.glob("studio-conversion-*/workflow/workflow.json"))) == 1


def test_chromium_returning_to_project_recovers_accepted_receipt_and_invalidates_pending(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    project = root.parent.name
    studio = Studio(root.parent.parent)
    _generate(studio, _session(studio, project), monkeypatch)
    write_config(root.parent.parent)
    case_id = studio.snapshot(project)["live"]["matrix"]["cases"][1]["id"]
    with _action_browser(root, 3) as (page, expect):
        fields = {"case": case_id, "address": "Model!A1"}
        _browser_ask(page, expect, monkeypatch, "matrix-case", "Preview changing this case to 21", {**fields, "value": "21"})
        preview = _browser_ask(page, expect, monkeypatch, "matrix-case", "Preview changing this case to 19", {**fields, "value": "19"})
        receipts = []

        def lose_response(route):
            body = route.request.post_data_json
            if body.get("action") != "confirm" or body.get("project") != project:
                return route.continue_()
            receipts.append(route.fetch().json()["plan"])
            route.abort()

        page.route("**/api/action-plan", lose_response)
        preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.get_by_text("Confirmation status is unknown.", exact=False)).to_be_visible()
        page.locator("#project-select").select_option("research")
        expect(page).to_have_url(re.compile(r"[?]project=research(&|$)"))
        expect(page.locator("#studio-action-plan")).to_have_count(0)
        other = page.evaluate("""async id => {
            const {live}=JSON.parse(document.querySelector('#studio-data').textContent);
            const session=sessionStorage.getItem('studio.action.tab');
            const send=(action,extra={})=>fetch('/api/action-plan', {method:'POST',
              headers:{'X-Studio-Token':live.token,'Content-Type':'application/json'},
              body:JSON.stringify({project:live.project,session,action,...extra})});
            await send('open');
            return (await (await send('confirm',{id,confirmed:true})).json()).plan;
        }""", receipts[0]["id"])
        assert other["status"] == "unavailable" and "job" not in other
        page.locator("#project-select").select_option(project)
        expect(page).to_have_url(re.compile(r"[?]project=" + re.escape(project) + r"(&|$)"))
        cards = page.locator("[data-conversation-action-plan]")
        cards.last.click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
        stored = page.evaluate("project=>JSON.parse(sessionStorage.getItem('studio.action.receipt.'+project))", project)
        assert stored["plan"]["job"]["id"] == receipts[0]["job"]["id"] and len(receipts) == 1
        cards.nth(cards.count() - 2).click()
        expect(preview.locator('[data-plan-status="unavailable"]')).to_be_visible()
        expect(preview.get_by_role("button", name="Confirm and run")).to_have_count(0)
    assert studio.snapshot(project)["live"]["matrix"]["cases"][1]["values"] == {"Model!A1": 19}


@pytest.mark.parametrize("action", ["step3-input", "matrix-submit"])
def test_chromium_boundary_replacement_discloses_current_design_approval(scalar_model, monkeypatch, action):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    project = root.parent.name
    design = _approve_design(studio, root)
    if action == "matrix-submit":
        session = _session(studio, project)
        _generate(studio, session, monkeypatch)
        review = _ask(studio, session, monkeypatch, {"action": "matrix-review"})
        monkeypatch.setattr(studio_codex, "_invoke", lambda *a, **kw: {
            "answer": "Alternate scenarios assessed", "decision": "approve", "suggestions": []})
        _plan(studio, session, review, "confirm", confirmed=True)
        assert _job(studio, session, review)["status"] == "done"
    with _action_browser(root, 3) as (page, expect):
        fields = {"outputs": "Result"} if action == "step3-input" else {}
        preview = _browser_ask(page, expect, monkeypatch, action, "Submit this input boundary", fields)
        expect(preview.locator(".action-plan-values section").first).to_contain_text(f"R{design['revision']}")
        expect(preview).to_contain_text("Its approvals no longer apply to the current step")
        plan = page.evaluate("project=>JSON.parse(sessionStorage.getItem('studio.action.preview.'+project)).plan", project)
        assert plan["before"]["designApprovals"]["human"] == "approve" and plan["downstream"] == []
        preview.locator("[data-plan-acknowledge]").check()
        preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
    _, manifest = workflow.load_workflow(root)
    active = studio.snapshot(project)["stages"][2]
    assert active["boundaryOnly"] and active["revision"] != design["revision"] and not active.get("human")
    stored = next(row for row in manifest["stages"]["3"]["revisions"] if row["revision"] == design["revision"])
    assert stored["decisions"] == design["decisions"]


@pytest.mark.parametrize("action", ["agent-review", "matrix-review"])
def test_chromium_review_receipt_shows_rejection_and_opens_recovery(scalar_model, monkeypatch, action):  # noqa: F811
    root = scalar_model
    project = root.parent.name
    studio = Studio(root.parent.parent)
    if action == "agent-review":
        revision = workflow.append_stage_artifact(root, 2, "new_report.json", {"status": "pass"}, "# Index report")
        stage = 2
    else:
        revision = _approve_design(studio, root)
        _generate(studio, _session(studio, project), monkeypatch)
        stage = 3
    reason = "A required input is missing. Edit the selected scope before reviewing again."
    with _action_browser(root, stage) as (page, expect):
        preview = _browser_ask(page, expect, monkeypatch, action, "Independently review the current scope")
        monkeypatch.setattr(studio_codex, "_invoke", lambda *a, **kw: {
            "answer": reason, "decision": "reject", "suggestions": []})
        with page.expect_navigation(wait_until="domcontentloaded"):
            preview.get_by_role("button", name="Confirm and run").click()
        expect(preview.locator('[data-plan-status="done"]')).to_be_visible()
        expect(preview.locator('[data-plan-verdict="reject"]')).to_be_visible()
        expect(preview).to_contain_text(reason)
        preview.get_by_role("button", name="Open recovery step").click()
        assert page.evaluate("chatStage()") == stage
        if action == "matrix-review":
            expect(page.locator("#matrix-editor[open]")).to_be_visible()
    active = studio.snapshot(project)["stages"][stage - 1]
    assert active["revision"] == revision["revision"]
    if action == "agent-review":
        assert active["agent"]["decision"] == "reject" and active["agent"]["message"] == reason
    else:
        assert active["human"]["decision"] == "approve"
        assert studio.snapshot(project)["live"]["matrix"]["review"] == {"decision": "reject", "answer": reason}


def test_input_boundary_preview_rejects_constant_output_before_queue(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    studio = Studio(root.parent.parent)
    session = _session(studio, root.parent.name)
    manifest = (root / workflow.MANIFEST_NAME).read_bytes()
    invalid = _ask_result(studio, session, monkeypatch, {"action": "step3-input", "fields": [
        {"name": "outputs", "value": "Model!A1"}]})
    assert "actionPlan" not in invalid and "公式输出 · Model!A1" in invalid["actionError"]
    assert not studio.jobs and (root / workflow.MANIFEST_NAME).read_bytes() == manifest
    valid = _ask(studio, session, monkeypatch, {"action": "step3-input", "fields": [
        {"name": "outputs", "value": "result"}]})
    assert valid["status"] == "pending" and valid["after"]["outputs"] == ["Result"]
