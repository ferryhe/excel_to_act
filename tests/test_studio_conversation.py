"""Studio conversation transport and project ownership regressions."""

from contextlib import contextmanager
import json
from pathlib import Path
from queue import Queue
import sys
from threading import Event
from time import monotonic, sleep
from types import SimpleNamespace
from urllib.parse import parse_qsl, urlsplit
from uuid import uuid4

import pytest

from excel_to_act.views import studio_codex, studio_inputs
from excel_to_act.views.studio_app_server import AppError, AppServer, _check_profile, profile_path
from excel_to_act.views.studio_conversation import Conversations
from excel_to_act.views.studio_live import Studio
from test_studio_projects import loopback, registry as registry, write_config
from test_studio_matrix_native import scalar_model as scalar_model


def test_stdio_transport_dispatches_bound_events_and_denies_other_requests(tmp_path, monkeypatch):
    child = tmp_path / "app.py"
    child.write_text('''
import json, sys

def send(value):
    print(json.dumps(value), flush=True)

for line in sys.stdin:
    message = json.loads(line)
    if message.get("method") == "initialize":
        send({"id": message["id"], "result": {}})
    if message.get("method") == "demo":
        send({"id": 40, "method": "item/commandExecution/requestApproval", "params": {"threadId": "t"}})
        send({"method": "item/agentMessage/delta", "params": {"threadId": "other", "delta": "wrong"}})
        send({"method": "item/agentMessage/delta", "params": {"threadId": "t", "delta": "right"}})
        send({"id": message["id"], "result": {}})
    if message.get("id") == 40:
        send({"method": "denied", "params": {"threadId": "t", "reply": message}})
''', encoding="utf-8")
    monkeypatch.setattr("excel_to_act.views.studio_app_server._command", lambda *_: [sys.executable, str(child)])
    with AppServer(tmp_path / "profile") as server, server.subscribe("t") as events:
        assert server.request("demo", {}) == {}
        assert events.get(timeout=2)["params"]["delta"] == "right"
        assert events.get(timeout=2)["params"]["reply"]["error"]["code"] == -32601


def test_app_profile_rejects_workspace_shared_and_personal_configuration(tmp_path, monkeypatch):
    projects, personal, dedicated = (tmp_path / name for name in ("projects", "personal", "dedicated"))
    monkeypatch.setenv("CODEX_HOME", str(personal))
    for directory in (projects / "profile", personal, Path("relative")):
        monkeypatch.setenv("EXCEL_TO_ACT_CODEX_HOME", str(directory))
        with pytest.raises(AppError, match="profile"):
            profile_path(projects)
    monkeypatch.setenv("EXCEL_TO_ACT_CODEX_HOME", str(dedicated))
    assert profile_path(projects) == dedicated
    dedicated.mkdir()
    (dedicated / "config.toml").write_text('developer_instructions = "synthetic"', encoding="utf-8")
    with pytest.raises(AppError, match="profile"):
        _check_profile(dedicated)


class SimulatedApp:
    def __init__(self, catalog=None):
        self.work = SimpleNamespace(name="isolated-test-cwd")
        self.dead = False
        self.threads = {} if catalog is None else catalog
        self.events = {}
        self.started = Queue()
        self.tool_replies = Queue()
        self.resumed = []
        self.interrupted = []
        self.unsubscribed = []

    def verify(self):
        pass

    @contextmanager
    def subscribe(self, thread):
        self.events[thread] = Queue()
        try:
            yield self.events[thread]
        finally:
            self.events.pop(thread)

    def request(self, method, params, **_):
        if method == "project/create":
            assert params["roots"] == []
            return {"project": {"id": params["idempotencyKey"]}}
        if method == "thread/start":
            assert params["environments"] == [] and params["sandbox"] == "read-only"
            row = {"id": str(uuid4()), "projectId": params["projectId"], "tools": params["dynamicTools"],
                   "ephemeral": params.get("ephemeral", False)}
            self.threads[row["id"]] = row
            return {"thread": row}
        thread = params["threadId"]
        if method == "thread/resume":
            self.resumed.append(thread)
            return {"thread": self.threads[thread]}
        if method == "turn/start":
            turn = str(uuid4())
            self.started.put((thread, turn, params))
            return {"turn": {"id": turn}}
        if method == "thread/unsubscribe":
            self.unsubscribed.append(thread)
            return {"status": "unsubscribed"}
        assert method == "turn/interrupt"
        self.interrupted.append((thread, params["turnId"]))
        self.event(thread, params["turnId"], "turn/completed", turn={"id": params["turnId"], "status": "interrupted"})
        return {}

    def send(self, message):
        self.tool_replies.put(message)

    def event(self, thread, turn_id, method, **params):
        key = params.pop("rpc_id", None)
        message = {"method": method, "params": {"threadId": thread, "turnId": turn_id, **params}}
        if key is not None:
            message["id"] = key
        self.events[thread].put(message)

    def finish(self, thread, turn, answer):
        self.finish_json(thread, turn, {"answer": answer})

    def finish_json(self, thread, turn, result):
        self.event(thread, turn, "item/completed", item={"type": "agentMessage", "id": "final",
                                                        "text": json.dumps(result)})
        self.event(thread, turn, "turn/completed", turn={"id": turn, "status": "completed"})


def _bind(studio, project):
    return {"project": project, "context": studio.page(project)["projectContext"]["id"]}


def _start(studio, binding, text, **extra):
    body = {**binding, "action": "start", "request": str(uuid4()), "step": "find", "message": text, **extra}
    assert studio.post("conversation", body)["turns"][0]["request"] == body["request"]
    return body


def _wait(studio, body, predicate):
    until = monotonic() + 10
    while monotonic() < until:
        turn = studio.post("conversation", {**body, "action": "state"})["turns"][0]
        if predicate(turn):
            return turn
        sleep(0.03)
    pytest.fail(f"Conversation did not reach expected state: {turn}")


def _native_chat(studio, root, message, stage=3):
    data = studio.snapshot(root.parent.name)
    binding = {key: data["live"][key] for key in ("project", "manifest", "version")}
    return _start(studio, binding, message, stage=stage, fingerprint=data["fingerprint"], conversation=True)


def _intent(app, intent="chat", target=""):
    thread, turn, params = app.started.get(timeout=5)
    assert app.threads[thread]["ephemeral"] and app.threads[thread]["tools"] == []
    assert "intent" in params["outputSchema"]["properties"] and "clientUserMessageId" not in params
    app.finish_json(thread, turn, {"intent": intent, "target": target})
    return thread


def _workbook_answer(app, answer):
    thread, turn, params = app.started.get(timeout=5)
    assert not app.threads[thread]["ephemeral"]
    app.finish_json(thread, turn, {"answer": answer, "action": "answer", "instruction": "", "inputs": [], "outputs": []})
    return thread, params


def test_native_step_three_uses_dedicated_app_intent_and_remembers_recommendations(scalar_model, monkeypatch):
    root = scalar_model
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)

    def ambient_cli(*args, **kwargs):
        pytest.fail("App intent must not call the ambient CLI")

    calls = []

    def recommend(source, digest, selectors, goal, locale, log, **kwargs):
        calls.append((selectors, goal, kwargs["origin"]))
        return {}

    monkeypatch.setattr(studio_codex, "_invoke", ambient_cli)
    monkeypatch.setattr(studio_inputs, "recommend", recommend)
    monkeypatch.setattr(studio_inputs, "studio_summary", lambda *args: "Recommendation marker SAPPHIRE-53")
    studio = Studio(root.parent.parent)
    question = _native_chat(studio, root, "Explain the current step")
    internal = _intent(app)
    thread, _ = _workbook_answer(app, "Current step answer")
    assert internal != thread and internal in app.unsubscribed
    first = _wait(studio, question, lambda row: row["status"] == "completed")
    assert first["thread"] == thread and first["answer"] == "Current step answer"

    recommendation = _native_chat(studio, root, "Verify Result inputs")
    internal = _intent(app, "verify_inputs", "Result")
    finished = _wait(studio, recommendation, lambda row: row["status"] == "completed")
    assert calls == [(["Result"], "Verify Result inputs", "chat")]
    assert "SAPPHIRE-53" in finished["answer"] and not finished["thread"] and not finished["turn"]
    assert internal in app.unsubscribed

    for message, includes_local_answer in (("What did you just recommend?", True), ("Explain that again", False)):
        followup = _native_chat(studio, root, message)
        _intent(app)
        resumed, params = _workbook_answer(app, "Follow-up answer")
        prompt = params["input"][0]["text"]
        assert resumed == thread and ("SAPPHIRE-53" in prompt) is includes_local_answer
        assert ("Verify Result inputs" in prompt) is includes_local_answer
        assert "Current step answer" not in prompt
        _wait(studio, followup, lambda row: row["status"] == "completed")


@pytest.mark.parametrize("before_intent_finishes", [True, False])
def test_interrupt_native_step_three_prevents_unstarted_recommendation(scalar_model, monkeypatch, before_intent_finishes):
    root = scalar_model
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    executed = []
    monkeypatch.setattr(studio_inputs, "recommend", lambda *args, **kwargs: executed.append("started"))
    entered, release = Event(), Event()
    if not before_intent_finishes:
        original = studio_inputs.recommendation_intent

        def wait_at_transition(*args, **kwargs):
            found = original(*args, **kwargs)
            entered.set()
            assert release.wait(8)
            return found

        monkeypatch.setattr(studio_inputs, "recommendation_intent", wait_at_transition)

    studio = Studio(root.parent.parent)
    question = _native_chat(studio, root, "Verify the inputs affecting Result")
    try:
        if before_intent_finishes:
            thread, turn, _ = app.started.get(timeout=5)
            app.event(thread, turn, "item/agentMessage/delta", itemId="internal", delta='{"answer":"internal classifier"}')
        else:
            _intent(app, "verify_inputs", "Result")
            assert entered.wait(5)
        studio.post("conversation", {**question, "action": "interrupt"})
    finally:
        release.set()
    interrupted = _wait(studio, question, lambda row: row["status"] == "interrupted")
    assert not executed and not interrupted["answer"] and not interrupted["thread"] and not interrupted["turn"]
    if before_intent_finishes:
        assert app.interrupted == [(thread, turn)] and thread in app.unsubscribed


def test_simulated_turn_stream_deduplication_interrupt_and_restart(tmp_path, monkeypatch):
    write_config(tmp_path, "alpha")
    write_config(tmp_path, "beta")
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    studio = Studio(tmp_path)
    alpha, beta = _bind(studio, "alpha"), _bind(studio, "beta")
    first = _start(studio, alpha, "first Alpha question")
    thread_a, turn_a, _ = app.started.get(timeout=3)
    other = _start(studio, beta, "Beta question")
    thread_b, turn_b, _ = app.started.get(timeout=3)
    assert thread_a != thread_b
    assert studio.post("conversation", first)["turns"][0]["request"] == first["request"]
    assert app.started.empty()

    app.event(thread_a, "old", "item/agentMessage/delta", itemId="late", delta='{"answer":"wrong"}')
    app.event(thread_a, turn_a, "item/agentMessage/delta", itemId="current", delta='{"answer":"Alpha partial')
    partial = _wait(studio, first, lambda turn: turn["answer"] == "Alpha partial")
    assert partial["status"] == "running"
    state = studio.post("conversation", {**first, "action": "state", "cursor": partial["cursor"]})
    assert state == {"turns": [], "unchanged": True}
    assert not _wait(studio, other, lambda turn: turn["turn"] == turn_b)["answer"]
    studio.post("conversation", {**first, "action": "interrupt"})
    _wait(studio, first, lambda turn: turn["status"] == "interrupted")
    app.finish(thread_b, turn_b, "Beta answer")
    _wait(studio, other, lambda turn: turn["status"] == "completed")

    app = SimulatedApp(app.threads)
    restarted = Studio(tmp_path)
    alpha, beta = _bind(restarted, "alpha"), _bind(restarted, "beta")
    assert restarted.post("conversation", {**alpha, "action": "state"})["turns"][0]["status"] == "interrupted"
    assert restarted.post("conversation", {**beta, "action": "state"})["turns"][0]["answer"] == "Beta answer"
    again = _start(restarted, alpha, "Explicit new Alpha question")
    thread, turn, supplied = app.started.get(timeout=3)
    assert thread == thread_a and supplied["clientUserMessageId"] == again["request"]
    app.finish(thread, turn, "Alpha new answer")
    assert _wait(restarted, again, lambda row: row["status"] == "completed")["answer"] == "Alpha new answer"
    assert app.resumed == [thread_a]


def test_resumed_thread_includes_only_cli_messages_it_has_not_seen(tmp_path, monkeypatch):
    write_config(tmp_path, "alpha")
    write_config(tmp_path, "beta")
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    monkeypatch.setattr(studio_codex, "_invoke", lambda task, **kwargs: {"answer": task["message"] + " answer"})
    studio = Studio(tmp_path)
    alpha, beta = _bind(studio, "alpha"), _bind(studio, "beta")
    initial = _start(studio, alpha, "First App question")
    thread, turn, _ = app.started.get(timeout=3)
    app.finish(thread, turn, "Already in the App thread")
    _wait(studio, initial, lambda row: row["status"] == "completed")
    for scope, text in ((alpha, "ORCHID-53"), (beta, "Different project marker")):
        fallback = _start(studio, scope, text, transport="cli")
        _wait(studio, fallback, lambda row: row["status"] == "completed")

    followup = _start(studio, alpha, "What was in the CLI answer?")
    resumed, turn, params = app.started.get(timeout=3)
    assert resumed == thread
    prompt = params["input"][0]["text"]
    assert '"role": "assistant", "content": "ORCHID-53 answer"' in prompt
    assert "Already in the App thread" not in prompt and "Different project marker" not in prompt
    app.finish(thread, turn, "ORCHID-53")
    _wait(studio, followup, lambda row: row["status"] == "completed")

    app = SimulatedApp(app.threads)
    restarted = Studio(tmp_path)
    further = _start(restarted, _bind(restarted, "alpha"), "Explain the answer")
    resumed, turn, params = app.started.get(timeout=3)
    assert resumed == thread and "ORCHID-53" not in params["input"][0]["text"]
    app.finish(thread, turn, "Later answer")
    _wait(restarted, further, lambda row: row["status"] == "completed")


def test_interleaved_project_tools_keep_typed_identity_and_recheck_grants(tmp_path, registry, monkeypatch):
    config = write_config(tmp_path)
    (config.parent / "summary.md").write_text("Synthetic summary", encoding="utf-8")
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    studio = Studio(tmp_path, mcp_registry=registry)
    studio.project_sessions.port = 1
    binding = _bind(studio, "research")
    granted = studio.post("project-access", {**binding, "enabled": True})["grantVersion"]
    denied = _start(studio, binding, "Do not upgrade my ungranted question", grantVersion=granted, useMcp=False)
    assert _wait(studio, denied, lambda row: row["status"] == "error")["error"] == "scope"
    assert app.started.empty()
    query = studio.project_sessions.query

    def with_artifact(context, grant, ref, args):
        payload = query(context, grant, ref, args)
        if ref == "notes/search":
            payload["structuredContent"]["artifact"] = "summary.md"
        return payload

    monkeypatch.setattr(studio.project_sessions, "query", with_artifact)
    question = _start(studio, binding, "Read both sources", step="compare")
    thread, turn, _ = app.started.get(timeout=4)
    names = {row["description"].split(":", 1)[0]: row["name"] for row in app.threads[thread]["tools"]}
    assert set(names) == {"notes/search", "library/search", ".studio/read_project_changes"}
    for key, service in ((21, "notes"), (20, "library")):
        app.event(thread, turn, "item/tool/call", rpc_id=key, callId=str(key),
                  tool=names[service + "/search"], arguments={"query": service})
    assert {app.tool_replies.get(timeout=8)["id"] for _ in range(2)} == {20, 21}
    app.finish(thread, turn, "Current evidence")
    final = _wait(studio, question, lambda row: row["status"] == "completed")
    for item in final["tools"]:
        expected = "notes" if item["callId"] == "21" else "library"
        assert item["tool"] == "search" and item["service"] == expected
        assert item["result"]["structuredContent"]["items"][0]["id"] == expected
        assert item["result"]["content"][0]["type"] == "text"
    saved_link = next(item for item in final["links"] if item["label"] == "summary.md")
    assert "project=research" in saved_link["url"]
    link = dict(parse_qsl(urlsplit(saved_link["url"]).query))
    artifact = {**binding, **link, "path": link["artifact"]}
    assert studio.post("project-artifact", artifact)["text"] == "Synthetic summary"
    (config.parent / "summary.md").write_text("Revised synthetic summary", encoding="utf-8")
    with pytest.raises(PermissionError, match="产物版本"):
        studio.post("project-artifact", artifact)
    assert studio.post("project-artifact", {**binding, "step": "compare", "path": "summary.md"})["text"] == (
        "Revised synthetic summary")

    studio.post("project-access", {**binding, "enabled": False})
    stale = _start(studio, binding, "Previous authorization", grantVersion=granted)
    assert _wait(studio, stale, lambda row: row["status"] == "error")["error"] == "scope"
    assert app.started.empty()
    plain = _start(studio, binding, "Try after permission is off")
    clear_thread, clear_turn, _ = app.started.get(timeout=4)
    assert clear_thread != thread and app.threads[clear_thread]["tools"] == []
    app.finish(clear_thread, clear_turn, "No project tools")
    _wait(studio, plain, lambda row: row["status"] == "completed")

    services = json.loads(registry.read_text(encoding="utf-8"))
    del services["servers"]["notes"]
    registry.write_text(json.dumps(services), encoding="utf-8")
    binding = _bind(studio, "research")
    studio.post("project-access", {**binding, "enabled": True})
    new = _start(studio, binding, "Try after service removal")
    current, current_turn, _ = app.started.get(timeout=4)
    assert current not in {thread, clear_thread}
    assert [row["description"].split(":", 1)[0] for row in app.threads[current]["tools"]] == [
        "library/search", ".studio/read_project_changes",
    ]
    app.event(current, current_turn, "item/tool/call", rpc_id=22, callId="22",
              tool=names["notes/search"], arguments={"query": "old"})
    assert app.tool_replies.get(timeout=3)["result"]["success"] is False
    app.finish(current, current_turn, "Library only")
    assert not _wait(studio, new, lambda row: row["status"] == "completed")["tools"]

    executing, release = Event(), Event()

    def finishes_after_revocation(*args):
        executing.set()
        assert release.wait(5)
        return {"isError": False, "structuredContent": {"text": "Late project data"}, "content": []}

    monkeypatch.setattr(studio.project_sessions, "query", finishes_after_revocation)
    late = _start(studio, binding, "Revoke this running request")
    thread, turn, _ = app.started.get(timeout=4)
    app.event(thread, turn, "item/tool/call", rpc_id=23, callId="23",
              tool=app.threads[thread]["tools"][0]["name"], arguments={"query": "late"})
    try:
        assert executing.wait(3)
        studio.post("project-access", {**binding, "enabled": False})
        error = _wait(studio, late, lambda row: row["status"] == "error")
        assert error["error"] == "scope" and "result" not in error["tools"][0]
    finally:
        release.set()
    assert not app.tool_replies.get(timeout=3)["result"]["success"]


def test_conversation_browser_navigation_disconnect_and_interrupt(tmp_path, monkeypatch):
    pytest.importorskip("mcp")
    playwright = pytest.importorskip("playwright.sync_api")
    config = write_config(tmp_path, "research")
    write_config(tmp_path, "other", title="Other project")
    (config.parent / "summary.md").write_text("Synthetic original view", encoding="utf-8")
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    cli_steps = Queue()

    def cli(task, **kwargs):
        cli_steps.put(task["step"])
        return {"answer": "Recovered question answered"}

    monkeypatch.setattr(studio_codex, "_invoke", cli)
    password = "Synthetic Studio test password"
    with loopback(tmp_path, None, password=password) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=binary)
        page = browser.new_page(http_credentials={"username": "studio", "password": password},
                                viewport={"width": 1440, "height": 900})
        page.set_default_timeout(10_000)
        page.goto(f"http://127.0.0.1:{server.server_port}/")
        page.fill("#codex-input", "Delayed question from Find")
        page.click('button[value="chat"]')
        thread, turn, request = app.started.get(timeout=4)
        assert '"step": "find"' in request["input"][0]["text"]
        page.click('[data-project-step="compare"]')
        page.click('[data-project-artifact="summary.md"]')
        page.select_option("#project-select", "other")
        playwright.expect(page.locator("#project-select")).to_have_value("other")
        app.finish(thread, turn, "Alpha only result")
        assert "Alpha only result" not in page.locator("#codex-messages").inner_text()
        page.select_option("#project-select", "research")
        playwright.expect(page.locator("#main h1")).to_have_text("Compare")
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("Alpha only result")
        assert page.locator("#project-result").is_hidden()

        page.fill("#codex-input", "Stop this test")
        page.click('button[value="chat"]')
        _, unfinished, _ = app.started.get(timeout=4)

        def drop_status(route):
            if route.request.method == "GET":
                route.abort()
            else:
                route.continue_()

        page.route("**/api/conversation?**", drop_status)
        reconnect = page.locator("[data-conversation-reconnect]")
        playwright.expect(reconnect).to_be_visible()
        page.unroute("**/api/conversation?**", drop_status)
        reconnect.click()
        page.click("[data-conversation-interrupt]")
        playwright.expect(page.locator('[data-conversation-state="interrupted"]')).to_be_visible()
        assert app.started.empty() and unfinished != turn

        page.fill("#codex-input", "Submitted before Studio expired")
        page.click('button[value="chat"]')
        expired_thread, _, _ = app.started.get(timeout=4)
        playwright.expect(page.locator('[data-conversation-state="running"]')).to_be_visible()
        page.route("**/api/conversation?**", lambda route: route.fulfill(status=403, json={"error": "Session expired"}))
        refresh = page.locator("[data-conversation-refresh]")
        playwright.expect(refresh).to_be_visible()
        assert not page.locator("[data-conversation-reconnect]").count()
        page.fill("#codex-input", "Unsent composer draft")
        app.events[expired_thread].put(None)
        page.unroute("**/api/conversation?**")
        refresh.click()
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("Submitted before Studio expired")
        playwright.expect(page.locator("#codex-input")).to_have_value("Unsent composer draft")
        assert app.started.empty()

        page.route("**/api/conversation", lambda route: route.fulfill(status=403, json={"error": "Session expired"}))
        page.click('[data-project-step="find"]')
        page.fill("#codex-input", "POST lost before acceptance")
        page.click("#chat-options summary")
        with page.expect_request(lambda req: req.method == "POST" and req.url.endswith("/api/conversation")) as send:
            page.click("#conversation-cli")
        original = send.value.post_data_json
        assert original["transport"] == "cli" and original["step"] == "find"
        playwright.expect(refresh).to_be_visible()
        page.click('[data-project-step="compare"]')
        page.fill("#codex-input", "Another draft while offline")
        page.unroute("**/api/conversation")
        refresh.click()
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("POST lost before acceptance")
        playwright.expect(page.locator("#codex-input")).to_have_value("Another draft while offline")
        assert app.started.empty()
        with page.expect_request(lambda req: req.method == "POST" and req.url.endswith("/api/conversation")) as send:
            page.click("[data-conversation-resend]")
        recovered = send.value.post_data_json
        for field in ("step", "transport", "request", "message"):
            assert recovered[field] == original[field]
        assert cli_steps.get(timeout=4) == "find" and app.started.empty()
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("Recovered question answered")
        playwright.expect(page.locator("#codex-input")).to_have_value("Another draft while offline")
        playwright.expect(page.locator("#main h1")).to_have_text("Compare")

        page.route("**/api/conversation", lambda route: route.fulfill(status=403, json={"error": "Session expired"}))
        page.fill("#codex-input", "Keep question for the old project configuration")
        page.click('button[value="chat"]')
        playwright.expect(refresh).to_be_visible()
        write_config(tmp_path, "research", title="Revised synthetic project")
        page.unroute("**/api/conversation")
        refresh.click()
        page.click("[data-conversation-resend]")
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("原范围或授权已变更")
        playwright.expect(page.locator("#conversation-messages")).to_contain_text("Keep question for the old project configuration")
        assert app.started.empty() and cli_steps.empty()
        browser.close()
