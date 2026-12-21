from base64 import b64encode
from gzip import decompress
from http.client import HTTPConnection
from io import BytesIO
import json
from pathlib import Path
from threading import Thread
import time

from openpyxl import Workbook
import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_codex, studio_drafts
from excel_to_act.views.studio_live import Studio, excel_names
from excel_to_act.views.studio_server import make_server
from test_studio import studio_workflow  # noqa: F401


@pytest.fixture
def live(studio_workflow):  # noqa: F811
    root, _, report, ontology = studio_workflow
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "Test")
    return Studio(root.parent.parent, root.parent.name)


def test_last_branch_gaps_are_read_only_and_bound_to_the_model(tmp_path):
    from excel_to_act.views.studio_guidance import _branch_gaps

    path = tmp_path / "stage5" / "branch-gaps.json"
    path.parent.mkdir()
    gap = dict(schema_version="step5.branch_gaps.v1", source_sha256="workbook", stage4_artifact_sha256="model",
               cases=32, outputs=128, formulas=900, differences=0, covered=1, outcomes=2, exceptions=0,
               gaps=[{"cell": "Premium!W9", "arm": "obj:1:ifna/fallback"}])
    path.write_bytes(workflow.json_bytes(gap))
    assert _branch_gaps(tmp_path, "workbook", "model") == gap
    assert _branch_gaps(tmp_path, "new-source", "model") is None
    assert _branch_gaps(tmp_path, "workbook", "changed") is None
    for invalid in [dict(gap, differences=1), dict(gap, gaps=[{}]), dict(gap, gaps=[])]:
        path.write_bytes(workflow.json_bytes(invalid))
        assert _branch_gaps(tmp_path, "workbook", "model") is None


def request_body(data, **fields):
    return {k: data["live"][k] for k in ("project", "manifest", "version")} | {
        "fingerprint": data["fingerprint"], **fields}


def wait(studio, reply):
    job = studio.jobs[reply["id"]]
    deadline = time.monotonic() + 15
    while job.state["status"] == "running":
        assert time.monotonic() < deadline
        time.sleep(0.01)
    return job.state


@pytest.mark.parametrize("fields,disabled,includes_draft", [
    ({"includeMatrix": False}, False, False),
    ({}, False, False),
    ({"includeMatrix": True}, False, True),
    ({"includeMatrix": True}, True, False),
])
def test_stage_conversation_respects_matrix_selection(live, monkeypatch, fields, disabled, includes_draft):
    data = live.page()
    cases = [{"id": "saved-draft"}]
    data["live"]["matrix"] = {"cases": cases}
    data["live"]["actions"] = [{"id": "step3-input", "disabledReason": "Pending" if disabled else ""}]

    def invoke(task, *, response_schema):
        properties = response_schema["properties"]
        if "intent" in properties:
            return {"intent": "chat", "target": ""}
        actions = properties["action"]["enum"]
        if includes_draft:
            assert task["current"]["cases"] == cases
            assert actions == ["answer", "configure", "repair"]
        else:
            assert "current" not in task
            assert actions == ["answer"]
        return {"answer": "Checked", "action": "answer"}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    result = live._agent(Path(data["workflow"]), data, {
        "mode": "chat", "stage": 3, "conversation": True, "message": "Check", **fields}, print)
    assert result["answer"] == "Checked"


def test_calculation_chat_explains_the_plan_without_design_actions(live, monkeypatch):
    data = live.page()
    data["calculation"].update(status="pass", markdown="Unresolved recurrence", summary={"classified": 2})

    def invoke(task, *, response_schema):
        assert task["step"]["display_step"] == 4 and task["step"]["stage"] == 0
        assert task["calculation"]["excerpt"] == "Unresolved recurrence"
        assert "current" not in task and "candidates" not in task
        assert response_schema["properties"]["action"]["enum"] == ["answer"]
        return {"answer": "Checked", "action": "answer"}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    result = live._agent(Path(data["workflow"]), data, {
        "mode": "chat", "stage": 0, "conversation": True, "includeMatrix": True,
        "message": "这一步的输入和输出有哪些风险？"}, print)
    assert result["answer"] == "Checked" and result["stage"] == 0


def test_background_discovery_keeps_batches_and_resumes_without_approval(live, monkeypatch):
    original = live.snapshot

    def snapshot(project, **kw):
        data = original(project, **kw)
        data["ontology"]["inputs"] = {
            str(i): {"value": {"sources": [f"Model!C{i}"]}, "binding": "fixed_source" if i == 1 else "request"}
            for i in range(1, 21)}
        return data

    monkeypatch.setattr(live, "snapshot", snapshot)
    data = live.page()
    root = Path(data["workflow"])
    packet = studio_drafts.empty_packet(data)
    packet["handled"] = [json.dumps({"key": "input:2"})]
    packet["suggestions"] = [{"key": "input:3", "changes": {"definition": "Existing"},
                              "reason": "From earlier run", "source": "Model!C3"}]
    live.post("save", request_body(data, packet=packet))
    calls = []

    def invoke(task):
        calls.append([obj["key"] for obj in task["objects"]])
        if len(calls) == 2:
            raise ValueError("Codex 登录已失效")
        return {"answer": "OK", "decision": "uncertain", "suggestions": [
            {"key": obj["key"], "source": obj["sources"][0], "reason": "Source",
             "changes": [{"field": "definition", "value": "Definition"}, {"field": "label", "value": "Rate"}]}
            for obj in task["objects"]]}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    before = workflow.hash_file(root / "workflow.json")
    failed = wait(live, live.post("agent", request_body(live.page(), mode="discover-all", stage=3)))
    assert failed["status"] == "error" and failed["progress"]["completed"] == 8
    saved = live.page()
    assert saved["live"]["discovery"]["progress"]["pending"] == 9
    assert saved["live"]["draft"]["suggestions"][0] == packet["suggestions"][0]
    finished = wait(live, live.post("agent", request_body(saved, mode="discover-all", stage=3)))
    assert finished["status"] == "done" and finished["progress"]["total"] == 17
    assert finished["progress"]["completed"] == finished["progress"]["added"] == 17
    assert [len(batch) for batch in calls] == [8, 8, 8, 1] and calls[1] == calls[2]
    after = live.page()["live"]
    assert after["version"] == 4 and after["draft"]["log"] == []
    assert all(list(s["changes"]) == ["definition"] for s in after["draft"]["suggestions"])
    assert finished["progress"]["incomplete"] == 0
    assert {s["key"] for s in after["draft"]["suggestions"]} == {f"input:{i}" for i in range(3, 21)}
    assert workflow.hash_file(root / "workflow.json") == before


def test_display_translation_follows_locale_and_does_not_edit_evidence(live, monkeypatch):
    calls = []

    def translate(task, **kw):
        calls.append((task["language"], task["texts"]))
        return {"translations": ["Gross premium"] if task["language"] == "en" else ["毛保费"]}

    monkeypatch.setattr(studio_codex, "_invoke", translate)
    before = live.page()["live"]
    body = {"project": live.default, "locale": "en", "texts": ["毛保费", "毛保费"]}
    assert live.post("translate", body)["translations"] == ["Gross premium"] * 2
    assert live.post("translate", body)["translations"] == ["Gross premium"] * 2
    assert live.post("translate", {**body, "locale": "zh-CN", "texts": ["Gross premium"]}) == {
        "translations": ["毛保费"]}
    assert calls == [("en", ["毛保费"]), ("zh-CN", ["Gross premium"])]
    after = live.page()["live"]
    for key in ["version", "manifest", "draft", "messages"]:
        assert before[key] == after[key]


def test_studio_versions_conflicts_and_review_scope(live, monkeypatch):
    data = live.page()
    root = Path(data["workflow"])
    before = workflow.hash_file(root / "workflow.json")
    packet = studio_drafts.empty_packet(data)
    packet["log"].append({"key": "output:premium", "changes": {"unit": "EUR", "definition": "Premium"},
                          "time": "now", "reason": "Review"})
    body = request_body(data, packet=packet)
    assert live.post("save", body) == {"version": 1}
    with pytest.raises(ValueError, match="冲突"):
        live.post("save", body)
    reloaded = Studio(live.projects, live.default).page()
    assert reloaded["live"]["draft"] == packet
    design = studio_drafts.edited_design(data, packet)
    assert design["targets"][0]["units"] == "EUR"
    assert data["designDraft"]["targets"][0]["units"] == "USD"
    packet["log"].append({"key": "output:premium", "changes": {"unit": "USD"}, "time": "later", "reason": "Undo"})
    assert studio_drafts.edited_design(data, packet)["targets"][0]["units"] == "USD"
    packet["log"][0]["changes"]["selector"] = "wrong"
    with pytest.raises(ValueError, match="业务说明"):
        live.post("save", request_body(reloaded, packet=packet))

    def review(context, mode, message, keys, history, stage, log):
        assert context["designDraft"]["targets"][0]["units"] == "EUR"
        assert keys == ["output:premium"]
        return {"answer": "Evidence insufficient", "suggestions": [], "decision": "uncertain"}

    monkeypatch.setattr(studio_codex, "run_codex", review)
    result = wait(live, live.post("agent", request_body(reloaded, mode="review", keys=["output:premium"])))
    assert result["status"] == "done", result
    assert live.page()["live"]["messages"][-1]["content"] == "Evidence insufficient"
    result = wait(live, live.post("restore", request_body(reloaded, target=0)))
    assert result["result"]["version"] == 2
    assert live.page()["live"]["draft"]["log"] == []
    assert workflow.hash_file(root / "workflow.json") == before


def test_studio_receipt_is_bound_to_reviewed_revision(live, monkeypatch):
    root = live.root(live.default)
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    for stage in (1, 2):
        workflow.append_stage_artifact(root, stage, "test.json", {"status": "pass"}, "Ready")
        for role in ("agent", "human"):
            workflow.record_decision(root, stage, role, "approve", "Synthetic test")
    data = live.page()
    called = []

    def replaced(context, mode, message, keys, history, stage, log):
        assert history == []
        workflow.append_stage_artifact(root, 3, "design.json", {"status": "pass"}, "Replacement")
        return {"answer": "Old decision", "decision": "approve", "suggestions": []}

    monkeypatch.setattr(studio_codex, "run_codex", replaced)
    monkeypatch.setattr(workflow, "record_decision", lambda *args, **kwargs: called.append(args))
    result = wait(live, live.post("agent", request_body(data, mode="stage-review", stage=3)))
    assert result["status"] == "error" and not called
    assert "变化" in result["error"]


def test_unattended_studio_requires_password_without_echoing_it(tmp_path, monkeypatch):
    from http.server import ThreadingHTTPServer
    from typer.testing import CliRunner

    from excel_to_act.interfaces.cli import app

    started = []
    monkeypatch.setattr(ThreadingHTTPServer, "serve_forever", lambda server: started.append(server.password))
    args = ["views", "serve", "--projects", str(tmp_path), "--port", "0"]
    runner = CliRunner()
    assert runner.invoke(app, args).exit_code == 1
    args.append("--password-stdin")
    assert runner.invoke(app, args, input="short\n").exit_code == 1
    password = "test-only-unattended-login"
    result = runner.invoke(app, args, input=password + "\n")
    assert result.exit_code == 0 and started == [password]
    assert password not in result.output


def test_studio_transport_enforces_local_session_and_serves_reports(live, tmp_path):
    with make_server(live.projects, live.default) as server:
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            client = HTTPConnection(*server.server_address, timeout=10)

            def request(method, path, payload=None, headers=None):
                client.request(method, path, payload, headers or {})
                result = client.getresponse()
                return result.status, result.read().decode()

            login = {"Authorization": "Basic " + b64encode(f"studio:{server.password}".encode()).decode()}
            origin = {"Origin": f"http://127.0.0.1:{server.server_port}"}
            path = "/api/report?stage=3&kind=md&project=" + live.default
            for url in ("/", "/?project=" + live.default, path, "/api/input-evidence", "/api/job"):
                status, response = request("GET", url)
                assert status == 401 and live.default not in response and "studio-data" not in response
            assert request("GET", "/", headers={"Authorization": "Basic invalid"})[0] == 401
            status, html = request("GET", "/", headers=login)
            assert status == 200 and "connect-src 'self'" in html
            assert server.password not in html and login["Authorization"] not in html
            for encodings, compressed in (("GZip; q=0.8, br", True), ("*", True),
                                          ("gzip;q=0, *;q=1", False), ("gzip;q=0.5, identity;q=1", False)):
                client.request("GET", "/", headers={**login, "Accept-Encoding": encodings})
                result = client.getresponse()
                content = result.read()
                assert result.status == 200 and result.getheader("Vary") == "Accept-Encoding"
                assert result.getheader("Cache-Control") == "no-store"
                assert len(content) == int(result.getheader("Content-Length"))
                assert result.getheader("Content-Encoding") == ("gzip" if compressed else None)
                assert (decompress(content) if compressed else content).decode() == html
            data = json.loads(html.split('id="studio-data" type="application/json">')[1].split("</script>")[0])
            token = {**login, **origin, "X-Studio-Token": data["live"]["token"]}
            assert request("GET", "/?project=..", headers=login)[0] == 400
            assert request("GET", "/", headers={"Host": "wrong.example"})[0] == 403
            assert request("POST", "/api/decision", "{}", {**origin, "X-Studio-Token": data["live"]["token"]})[0] == 401
            assert request("POST", "/api/decision", "{", {**origin, "Content-Length": "100"})[0] == 401
            assert request("POST", "/api/save", "{}", {**login, **origin})[0] == 403
            assert request("POST", "/api/save", "{}", {**login, "X-Studio-Token": data["live"]["token"]})[0] == 403
            assert request("POST", "/api/save", "{}", {**token, "Origin": "https://wrong.example"})[0] == 403
            evidence = "/api/input-evidence?project=" + live.default
            for url in (path, evidence):
                assert request("GET", url, headers=login)[0] == 403
            assert request("GET", path, headers=token) == (200, "Test")
            assert request("GET", path + "&sha=obsolete", headers=token)[0] == 400
            packet = studio_drafts.empty_packet(data)
            status, body = request("POST", "/api/save", json.dumps(request_body(data, packet=packet)), token)
            assert status == 200 and json.loads(body)["version"] == 1

            # Only the create action returns access to a newly created project's first job.
            project = tmp_path.name + "-other"
            upload = f"/api/create?project={project}&filename=example.xlsx"
            assert request("POST", upload, "x", token)[0] == 403
            book = Workbook()
            book.active["A1"] = 5
            stream = BytesIO()
            book.save(stream)
            book.close()
            status, reply = request("POST", upload, stream.getvalue(),
                                    {**token, "X-Studio-Token": data["live"]["createToken"]})
            assert status == 200, reply
            started = json.loads(reply)
            other = {**token, "X-Studio-Token": started["jobToken"]}
            job = "/api/job?id=" + started["id"]
            assert request("GET", job, headers=token)[0] == 403
            assert request("POST", "/api/pause", json.dumps({"id": started["id"]}), token)[0] == 403
            for _ in range(200):
                status, payload = request("GET", job, headers=other)
                assert status == 200
                if json.loads(payload)["status"] != "running":
                    break
                time.sleep(0.05)
            assert json.loads(payload)["status"] == "done", payload
            for action in ("decision", "save", "agent", "chat-mcp"):
                assert request("POST", "/api/" + action, json.dumps({"project": project}), token)[0] == 403
            assert request("GET", path, headers=other)[0] == 403
            assert request("GET", evidence, headers=other)[0] == 403
            assert request("POST", "/api/history", json.dumps({"project": project, "offset": 0}), other)[0] == 200
        finally:
            server.shutdown()
            worker.join()


def test_empty_studio_and_rejected_upload(tmp_path):
    studio = Studio(tmp_path)
    data = studio.page()
    assert not data["live"]["projects"] and len(data["stages"]) == 7
    with pytest.raises(ValueError, match="路径"):
        studio.create("../escape", "a.xlsx", None)
    with pytest.raises(ValueError, match="xlsx"):
        studio.create("abc", "file.csv", None)
    assert not list(tmp_path.iterdir())


def test_status_cache_expires_when_workbook_changes(live):
    data = live.snapshot(live.default, verify=True)
    assert live.page()["live"]["verifiedAt"]
    Path(data["source"]["workbook_path"]).write_bytes(b"change outside Studio")
    refreshed = live.page()
    assert refreshed["reportsOnly"] and not refreshed["live"]["verifiedAt"]
    assert refreshed["activeDelivery"] is None


def test_cell_names_cache_checks_workbook_and_design_binding(live, monkeypatch, tmp_path):
    from excel_to_act.views import studio_excel

    root = live.root(live.default)
    _, manifest = workflow.load_workflow(root)
    source = tmp_path / "sealed.xlsx"
    source.write_bytes(b"sealed")
    manifest["source"].update(step1_source_copy_path=str(source), workbook_sha256=workflow.hash_file(source))
    workflow._write_manifest(root, manifest)
    data = {"origin": "native", "ontology": {"calculations": {}, "inputs": {}}, "fingerprint": "first"}
    names = {"Sheet!A1": ("Premium", None)}
    calls = []

    def display_names(*args, **kwargs):
        calls.append(args)
        return names

    monkeypatch.setattr(studio_excel, "display_names", display_names)
    cache = {}
    assert excel_names(root, data, cache=cache) == names
    excel_names(root, data, cache=cache).clear()
    assert excel_names(root, data, cache=cache) == names and len(calls) == 1
    assert excel_names(root, {**data, "fingerprint": "second"}, cache=cache) == names and len(calls) == 2
    source.write_bytes(b"edited")
    assert excel_names(root, {**data, "fingerprint": "second"}, cache=cache) == {} and len(calls) == 2


def test_preview_validation_cache_keeps_file_checks_and_isolates_snapshots(studio_workflow):  # noqa: F811
    from excel_to_act.views.studio import _step3_snapshot
    from excel_to_act.views.studio_design import design_path, load_ontology_preview

    root, boundary, report, ontology = studio_workflow
    _, manifest = workflow.load_workflow(root)
    artifact = boundary["artifact"]
    stage = {"revision": boundary["revision"], "jsonSha256": artifact["json_sha256"],
             "mdSha256": artifact["md_sha256"]}
    design = design_path(root, manifest)
    design.parent.mkdir()
    design.write_text("{}", encoding="utf-8")
    preview = design.with_suffix(".report.json")
    payload = {**report, "status": "preview", "ontology": ontology,
               "input_boundary_reference": {"revision": stage["revision"], "artifact": artifact}}
    preview.write_bytes(workflow.json_bytes(payload))
    pointer = design.with_suffix(".preview.json")
    reference = {"path": str(preview), "design": workflow.hash_file(design), "sha256": workflow.hash_file(preview)}
    pointer.write_bytes(workflow.json_bytes(reference))
    validated = set()

    def snapshot():
        loaded, ref = load_ontology_preview(root, manifest, stage)
        view = {"jsonPath": ref["path"], "jsonSha256": ref["sha256"]}
        return _step3_snapshot(loaded, view, manifest["source"], None, validated=validated)

    snapshot()["ontology"]["review"].clear()
    assert validated and snapshot()["ontology"]["review"] == ontology["review"]
    ontology["semantic_plan_sha256"] = "a" * 64
    preview.write_bytes(workflow.json_bytes(payload))
    with pytest.raises(ValueError, match="Design preview changed"):
        snapshot()
    reference["sha256"] = workflow.hash_file(preview)
    pointer.write_bytes(workflow.json_bytes(reference))
    with pytest.raises(ValueError, match="semantic plan hash"):
        snapshot()


def test_status_cache_includes_prior_boundary_inputs_and_delivery_files(live, tmp_path):
    from excel_to_act.views.studio_live import _input_stamps

    _, manifest = workflow.load_workflow(live.root(live.default))
    boundary = workflow._input_boundary_revision(manifest)
    assert boundary["revision"] != workflow.current_revision(manifest, 3)["revision"]
    boundary["input_files"] = {"catalog_input": {"path": str(tmp_path / "catalog.json")}}
    manifest["delivery"] = {"path": str(tmp_path),
                            "readback": {"files": {"model.py": "hash"}, "result_path": str(tmp_path / "result")}}
    for name in ("catalog.json", "model.py", "result"):
        file = tmp_path / name
        before = _input_stamps(manifest)
        file.write_bytes(b"updated")
        assert _input_stamps(manifest)[str(file)] != before[str(file)]


def test_probe_requires_an_actual_fallback_and_matching_control(tmp_path, monkeypatch):
    from types import SimpleNamespace
    import sys
    from excel_to_act.views.studio_probes import _python_control

    source, dest = "Model!A1", "Model!B1"
    layout = {"formula_cells": [{"address": source, "indices": [0], "variable_id": "x"},
                                {"address": dest, "indices": [0], "variable_id": "y"}]}
    (tmp_path / "variant_v1.json").write_bytes(workflow.json_bytes(layout))
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "path", sys.path.copy())

    def formula(values, refs, index):
        value = values["x"][index]
        values["__branches__"]["site"] = 2 if value == "#N/A" else 1
        return "" if value == "#N/A" else value * 2

    functions = {"compute_y": formula}

    def run():
        values = {"x": [3], "__branches__": {}}
        result = functions["compute_y"](values, ["x"], 0)
        return {"status": "pass", "cells": {source: values["x"][0], dest: result},
                "branch_hits": values["__branches__"]}

    monkeypatch.setitem(sys.modules, "model", SimpleNamespace(run_model=run, runtime=SimpleNamespace(ExcelError=str)))
    monkeypatch.setitem(sys.modules, "formula_families_v1", SimpleNamespace(FAMILY_FUNCTIONS=functions))
    probe = _python_control({"forced_cell": source}, {"origin": dest}, "v1", {})
    assert probe == {"python": "", "control": {source: 3, dest: 6}, "branch_hits": {"site": 2}}

def test_display_history_preserves_workflow_and_pages_older_messages(live):
    start = live.page()
    root = live.root(start["live"]["project"])
    body = {"project": start["live"]["project"]}
    studio_drafts.persist(root, start, 0, None, [("user", str(n)) for n in range(100)])
    live.post("display", {**body, "message": "展示第3步", "answer": "已展示 · 分析与设计"})
    saved = live.page()["live"]
    assert saved["version"] == 0 and saved["manifest"] == start["live"]["manifest"]
    assert saved["messages"][-1]["content"] == "已展示 · 分析与设计"
    assert [m["content"] for m in live.post("history", {**body, "offset": 100})] == ["0", "1"]
