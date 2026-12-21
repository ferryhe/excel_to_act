from pathlib import Path
import sys
from threading import Event, Thread

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3 import profiling, workflow as step3_workflow
from excel_to_act.views import studio_codex, studio_matrix as matrix
from excel_to_act.views import studio_inputs
from excel_to_act.views import studio_matrix_assist as assist
from excel_to_act.views.studio_server import make_server
from test_studio_matrix_native import _approve, scalar_model  # noqa: F401


def _capture_scalar(path, cases, ranges, *, output, check_validation):
    assert check_validation and cases[0]["inputs"] == cases[-1]["inputs"]
    for case in cases:
        a, b = case["inputs"].get("Model!A1", 10), case["inputs"].get("Model!A2", 2)
        record = {**case, "source_sha256": wf.hash_file(path), "validation": {}, "calculation_state": 0, "macros_executed": False,
                  "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
                  "targets": {key: a*b if a > 10 else a+b for key in case["targets"]}}
        (output / (case["case_id"] + ".json")).write_bytes(wf.json_bytes(record))


def _classified(address="Model!A1", values=("25",)):
    return {"fields": [{"address": address, "role": "model_point", "values": list(values),
                        "label": "Test amount", "reason": "User amount"}]}


def _matrix_request(root, op, **fields):
    data = {"live": {"manifest": wf.hash_file(root / wf.MANIFEST_NAME)}}
    current = matrix.snapshot(root, wf.load_workflow(root)[1])
    return matrix.run(root, data, {"op": op, "revision": current.get("revision", ""), **fields}, print)


@pytest.mark.parametrize("options", [
    {}, {"auto": True},
    {"auto": True, "conversation": True, "inputs": ["Model!A1"], "message": "Test with 25"},
], ids=["manual", "ai", "conversation"])
def test_generate_backs_up_reviewed_matrix(scalar_model, monkeypatch, options):  # noqa: F811
    root = scalar_model
    path = root / "studio-work" / "matrix.json"

    def invoke(task, *, response_schema=None):
        if "fields" in task:
            return _classified()
        if "objects" in task:
            assert task["message"] == "Test with 25"
            return {"answer": "Test amount", "decision": "uncertain", "suggestions": [
                {"key": "Model!A1", "source": "Model!A1", "reason": "Test amount",
                 "changes": [{"field": "alternative", "value": "25"}]}]}
        return {"answer": "Checked coverage", "decision": "approve", "suggestions": []}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    before = wf.load_workflow(root)[1]
    assert not before.get("input_boundary_policy")
    original_manifest = (root / wf.MANIFEST_NAME).read_bytes()
    _matrix_request(root, "generate", outputs="Result")
    assert (root / wf.MANIFEST_NAME).read_bytes() == original_manifest
    _matrix_request(root, "review")
    original = path.read_bytes()
    previous = wf.read_json(path)
    backup = path.with_name(f"matrix-backup-{previous['revision']}.json")
    with pytest.raises(ValueError, match="情景矩阵已更新"):
        _matrix_request(root, "generate", outputs="Result", revision="outdated", **options)
    assert path.read_bytes() == original and not backup.exists()

    _matrix_request(root, "generate", outputs="Result", **options)
    assert backup.read_bytes() == original
    current = wf.read_json(path)
    assert current["revision"] != previous["revision"] and "review" not in current
    assert (root / wf.MANIFEST_NAME).read_bytes() == original_manifest


def test_generate_after_upstream_revision_uses_empty_visible_revision(scalar_model):  # noqa: F811
    root = scalar_model
    path = root / "studio-work" / "matrix.json"
    _matrix_request(root, "generate", outputs="Result")
    original = path.read_bytes()
    old = wf.read_json(path)
    matrix.actions.run_action(root, {"origin": "native"}, "step2-index", {}, None, print)
    _approve(root, 2)
    assert not matrix.snapshot(root, wf.load_workflow(root)[1])
    with pytest.raises(ValueError, match="情景矩阵已更新"):
        _matrix_request(root, "generate", outputs="Result", revision=old["revision"])
    assert path.read_bytes() == original
    _matrix_request(root, "generate", outputs="Result")
    assert path.with_name(f"matrix-backup-{old['revision']}.json").read_bytes() == original


def test_first_generation_keeps_a_concurrent_upstream_revision(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    validate = step3_workflow._validate_saved_index
    new_manifest = None

    def change_upstream(*args):
        nonlocal new_manifest
        result = validate(*args)
        matrix.actions.run_action(root, {"origin": "native"}, "step2-index", {}, None, print)
        _approve(root, 2)
        new_manifest = wf.load_workflow(root)[1]
        return result

    monkeypatch.setattr(step3_workflow, "_validate_saved_index", change_upstream)
    with pytest.raises(ValueError, match="工作流已发生变化"):
        _matrix_request(root, "generate", outputs="Result")
    assert wf.load_workflow(root)[1] == new_manifest
    assert not (root / "studio-work" / "matrix.json").exists()


def test_only_matrix_submission_writes_boundary_policy(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    write = wf._write_manifest
    writes = []

    def record_write(path, manifest):
        writes.append(manifest)
        write(path, manifest)

    monkeypatch.setattr(wf, "_write_manifest", record_write)
    monkeypatch.setattr(matrix, "_review", lambda *args: {"decision": "approve", "answer": "Covered"})
    _matrix_request(root, "generate", outputs="Result")
    _matrix_request(root, "review")
    assert writes == [] and not wf.load_workflow(root)[1].get("input_boundary_required")
    draft = wf.read_json(root / "studio-work" / "matrix.json")
    analysis = Path(draft["files"]["analysis"]["path"]).parent
    trace = profiling.build_source_candidate_trace(analysis, root, root.parent / "formal-trace")
    assert trace["status"] == "blocked" and "input-boundary process" in trace["diagnostics"][0]["message"]

    assert _matrix_request(root, "confirm", confirmed=True)["status"] == "pass"
    assert len(writes) == 1 and writes[0] == wf.load_workflow(root)[1]
    assert writes[0]["input_boundary_policy"]["required_before_semantic_design"] is True
    assert writes[0]["input_boundary"]["revision"] == 1
    _approve(root, 3)
    with pytest.raises(ValueError, match="does not release Step 4"):
        wf.require_stage_approved(root, 3)


@pytest.mark.parametrize("change", ["draft", "manifest", "backup failure"])
def test_generate_preserves_current_matrix_on_conflict_or_backup_failure(scalar_model, monkeypatch, change):  # noqa: F811
    root = scalar_model
    path = root / "studio-work" / "matrix.json"
    _matrix_request(root, "generate", outputs="Result")
    original = path.read_bytes()
    generate = matrix._from_excel
    write = wf._atomic_write
    updated = original

    def during_generation(root, manifest, body, language, log):
        nonlocal updated
        result = generate(root, manifest, body, language, log)
        if change == "draft":
            _matrix_request(root, "save", cases=wf.read_json(path)["cases"][:-1])
            updated = path.read_bytes()
            assert updated != original
        if change == "manifest":
            matrix.actions._submit_inputs(root, manifest, "Result", log, baseline=True)
        return result

    def write_with_failed_backup(target, payload):
        if change == "backup failure" and target.name.startswith("matrix-backup-"):
            raise OSError("Backup could not be saved")
        write(target, payload)

    monkeypatch.setattr(matrix, "_from_excel", during_generation)
    monkeypatch.setattr(wf, "_atomic_write", write_with_failed_backup)
    reason = {"draft": "情景矩阵已更新", "manifest": "工作流已发生变化", "backup failure": "Backup could not be saved"}
    with pytest.raises((ValueError, OSError), match=reason[change]):
        _matrix_request(root, "generate", outputs="Result")
    assert path.read_bytes() == updated
    assert not list(path.parent.glob("matrix-backup-*.json"))


@pytest.mark.parametrize("decision", ["uncertain", "reject"])
def test_confirm_requires_passing_review_of_current_matrix(scalar_model, monkeypatch, decision):  # noqa: F811
    root = scalar_model
    path = root / "studio-work" / "matrix.json"
    _matrix_request(root, "generate", outputs="Result")
    monkeypatch.setattr(matrix, "_review", lambda *args: {"decision": decision, "answer": "Check these cases"})
    _matrix_request(root, "review")
    original = path.read_bytes()
    manifest = wf.load_workflow(root)[1]
    with pytest.raises(ValueError, match="复核通过后才能提交"):
        _matrix_request(root, "confirm", confirmed=True)
    assert path.read_bytes() == original and wf.load_workflow(root)[1] == manifest


def test_business_limits_and_text_candidates():
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A2"] = 20, "Annual"
    for address, rule in [("A1", DataValidation(type="whole", operator="between", formula1="0", formula2="60")),
                          ("A2", DataValidation(type="list", formula1='"Annual,Monthly"'))]:
        sheet.add_data_validation(rule)
        rule.add(sheet[address])
    assert matrix._options(sheet["A1"]) == ([0, 60], [0, 60])
    assert matrix._options(sheet["A2"]) == (["Monthly"], [])
    sheet["B1"], sheet["B2"], sheet["B3"] = 1, 2, 3
    sheet["C1"] = 2
    rule = DataValidation(type="list", formula1="$B$1:$B$3")
    sheet.add_data_validation(rule)
    rule.add(sheet["C1"])
    assert matrix._limits(sheet["C1"]) == {"allowed": [1, 2, 3]}
    sheet["B1"] = "=A1+1"
    limits = matrix._limits(sheet["C1"])
    assert limits == {"dynamic": "$B$1:$B$3", "literalChoices": [2, 3]}
    assert matrix._options(sheet["C1"])[0] == [3]
    assert matrix._valid_option({"base": 2, **limits}, 21)
    book.close()


def test_dropdown_resolves_defined_name_on_quoted_sheet():
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "Annual"
    choices = book.create_sheet("O'Brien Rates")
    choices["A1"], choices["A2"] = "Annual", "Monthly"
    book.defined_names.add(DefinedName("Modes", attr_text="'O''Brien Rates'!$A$1:$A$2"))
    rule = DataValidation(type="list", formula1="=Modes")
    sheet.add_data_validation(rule)
    rule.add(sheet["A1"])
    assert matrix._limits(sheet["A1"]) == {"allowed": ["Annual", "Monthly"]}
    book.close()


def test_suggest_values_only_updates_selected_after_excel(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    manifest = wf.load_workflow(root)[1]
    candidate = {"inputs": [{"address": "Model!A1", "name": "Amount", "base": 10, "enabled": True, "options": [40]},
                            {"address": "Model!A2", "name": "Term", "base": 2, "enabled": False, "options": []}],
                 "outputs": ["Result"]}

    def identify(task):
        assert [o["key"] for o in task["objects"]] == ["Model!A1"]
        return {"answer": "Test amount", "decision": "uncertain", "suggestions": [
            {"key": key, "source": key, "reason": "Test changes",
             "changes": [{"field": "alternative", "value": "25"}]} for key in ("Model!A1", "Model!A2")]}

    def unchanged(path, cases, ranges, *, output, check_validation):
        for case in cases:
            record = {**case, "source_sha256": wf.hash_file(path), "validation": {}, "calculation_state": 0,
                      "macros_executed": False, "targets": {"Result": 12},
                      "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False}}
            (output / (case["case_id"] + ".json")).write_bytes(wf.json_bytes(record))

    monkeypatch.setattr(studio_codex, "_invoke", identify)
    monkeypatch.setattr(studio_inputs, "capture_scenarios", unchanged)
    before = wf.json_bytes(candidate)
    with pytest.raises(ValueError, match="草稿未修改"):
        matrix._recognize(root, manifest, candidate, "en", print)
    assert wf.json_bytes(candidate) == before
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    matrix._recognize(root, manifest, candidate, "en", print)
    assert candidate["inputs"][0]["options"] == [25]
    assert not candidate["inputs"][1]["enabled"] and not candidate["inputs"][1]["options"]
    assert "[excel-evidence:" in candidate["recognition"]
    out = next(x for x in (root.parent / ".workflow-studio-evidence").glob("recommend-*")
               if x.name in candidate["recognition"])
    digest = wf.hash_file(out / "recommendation.json")
    assert "probe_1" in studio_inputs.read_evidence(root, out.name, digest)
    (out / "native" / "probe_1.json").write_bytes(b"{}")
    with pytest.raises(ValueError, match="不一致"):
        studio_inputs.read_evidence(root, out.name, digest)


def test_deterministic_cases_and_no_approval_on_edit():
    fields = [{"address": "Model!A1", "base": 10, "enabled": True, "options": [12, 15]},
              {"address": "Model!A2", "base": True, "enabled": True, "options": [False]}]
    cases = matrix._generate(fields, 42)
    assert cases == matrix._generate(fields, 42)
    matrix._validate_cases({"inputs": fields}, cases, complete=True)
    for row in ({"id": "bad", "kind": "single", "values": {"Model!A2": 1}},
                {"id": "bad", "kind": "single", "values": {"not-a-source": 1}},
                {"id": "bad", "kind": "combined", "values": {"Model!A1": 4}},
                {**cases[1], "id": "repeated"}):
        with pytest.raises(ValueError):
            matrix._validate_cases({"inputs": fields}, cases + [row], complete=False)
    with pytest.raises(ValueError, match="组合"):
        matrix._validate_cases({"inputs": fields}, cases[:4], complete=True)


def test_excel_input_selection_and_validated_ranges(scalar_model, monkeypatch):  # noqa: F811
    root = scalar_model
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    _, manifest = wf.load_workflow(root)
    body = {"auto": True, "manifest": wf.hash_file(root / "workflow.json"), "inputs": ["Model!A2"]}

    def invoke(task, **kwargs):
        if "candidates" in task:
            return {"answer": "Result", "suggestions": [{"id": "1", "reason": "Named output"}]}
        if "fields" in task:
            assert {i["address"] for i in task["fields"]} == {"Model!A1", "Model!A2"}
            assert all(i["usedBy"] == "Model!B1" for i in task["fields"])
            return _classified("Model!A2", ("1", "5"))
        assert [i["key"] for i in task["objects"]] == ["Model!A2"]
        return {"answer": "Sample range", "decision": "uncertain", "suggestions": [
            {"key": "Model!A2", "source": "Model!A2", "reason": "Test range",
             "changes": [{"field": "alternative", "value": "1\n2\n5\n5\nabc"}]}]}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    draft = matrix._from_excel(root, manifest, body, "en", print)
    assert draft["outputs"] == ["Result"]
    assert [i["address"] for i in draft["inputs"] if i["enabled"]] == ["Model!A2"]
    assert [c["values"] for c in draft["cases"]] == [{}, {"Model!A2": 1}, {"Model!A2": 5}]
    body.update(inputs=[], manifest=wf.hash_file(root / "workflow.json"))
    _, manifest = wf.load_workflow(root)
    assert matrix._from_excel(root, manifest, body, "en", print)["cases"] == draft["cases"]
    assert not (root / "studio-work" / "matrix.json").exists()
    with pytest.raises(ValueError, match="Model!B1"):
        matrix._from_excel(root, manifest, {"outputs": "Result", "inputs": ["Model!B1"]}, "en", print)
    for constraint in [{"allowed": [1, 2]}, {"bounds": [0, 3]}, {"bounds": [0, 7], "whole": True}]:
        field = {"enabled": True, "address": "Model!A2", "base": 2, **constraint}
        with pytest.raises(ValueError, match="Model!A2"):
            matrix._validate_cases({"inputs": [field]}, [draft["cases"][0],
                {"id": "bad", "kind": "single", "values": {"Model!A2": 4.5}}], complete=False)


def test_direct_output_and_baseline_preserve_draft(scalar_model):  # noqa: F811
    root = scalar_model
    digest = wf.hash_file(root / "workflow.json")
    matrix.run(root, {"live": {"manifest": digest}}, {"op": "generate", "outputs": "Model!B1"}, print)
    path = root / "studio-work" / "matrix.json"
    before = path.read_bytes()
    draft = wf.read_json(path)
    assert draft["outputs"] == ["Model!B1"]
    body = {"op": "baseline", "outputs": "Model!B1", "revision": draft["revision"]}
    with pytest.raises(ValueError):
        matrix.run(root, {}, body, print)
    result = matrix.run(root, {}, {**body, "confirmed": True}, print)
    report = wf.read_json(root / result["artifact"]["json"])
    assert not report.get("sample_boundary") and not report["open_questions"]
    assert all(i["logical_role"] == "fixed_source" for i in report["variables"])
    assert path.read_bytes() == before


def test_diagnose_cannot_change_baseline_or_apply_invalid_values():
    item = {"address": "A!B1", "enabled": True, "base": 2, "allowed": [1, 2], "options": [1]}
    draft = {"inputs": [item], "cases": matrix._generate([item], 42)}
    for name in ("saved", "single_001"):
        with pytest.raises(ValueError):
            assist.repaired(draft, {"remove": [], "disable": [], "upsert": [
                {"id": name, "kind": "single", "values": [{"address": "A!B1", "value": "3"}]}]})
    assert draft["cases"] == matrix._generate([item], 42)


def test_stage_three_chat_separates_human_receipts_and_draft(monkeypatch):
    calls = []
    monkeypatch.setattr(studio_codex, "_invoke", lambda task: calls.append(task) or {
        "answer": "Checked", "decision": "uncertain", "suggestions": []})
    data = {"inputBoundary": {"revision": 2, "status": "unverified", "guide": {"status": "confirmed"},
                              "human": {"decision": "approve"}, "agent": {"decision": "approve"}},
            "live": {"matrix": {"outputs": ["Model!B1"], "inputs": [
                {"address": "Model!A1", "enabled": True}, {"address": "Model!A2", "enabled": False}],
                "cases": [{"id": "saved"}], "review": {"decision": "approve"}}}}
    for enabled in (False, True):
        studio_codex.run_codex({**data, "includeMatrix": enabled}, "chat", "Check", [], [], 3, print)
    assert "current" not in calls[0]
    context = calls[1]["current"]
    assert context["submitted_boundary"]["human_decision"] == "approve"
    assert context["submitted_as_revision"] is None
    assert context["inputs"] == [{"address": "Model!A1"}]


def test_large_candidate_list_loaded_on_demand(scalar_model):  # noqa: F811
    from excel_to_act.views.studio_live import Studio

    root = scalar_model
    studio = Studio(root.parent.parent, "project")
    _, manifest = wf.load_workflow(root)
    fields = [{"address": f"Model!A{n}", "enabled": n == 1} for n in range(1, 502)]
    path = root / "studio-work" / "matrix.json"
    path.write_bytes(wf.json_bytes({"inputs": fields, "revision": "test", "binding": matrix._binding(manifest)}))
    live = studio.page()["live"]
    assert live["matrix"]["inputs"] == fields[:1] and live["matrix"]["moreInputs"]
    body = {"manifest": live["manifest"], "project": "project", "revision": "test"}
    assert studio.post("matrix-inputs", body) == fields
    with pytest.raises(ValueError, match="已更新"):
        studio.post("matrix-inputs", {**body, "revision": "previous"})


def test_conversation_configures_and_repairs_only_after_confirmation(scalar_model, monkeypatch):  # noqa: F811
    pw = pytest.importorskip("playwright.sync_api")
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    root = scalar_model
    original = wf.load_workflow(root)[1]
    draft = root / "studio-work" / "matrix.json"
    calls = []

    def invoke(task, *, response_schema=None):
        if "intent" in (response_schema or {}).get("properties", {}):
            assert set(task) == {"task", "language", "message"}
            return {"intent": "chat", "target": ""}
        if "candidates" in task and "step" not in task:
            assert task["candidates"]["1"]["name"] == "Result" and "history" not in task
            return {"answer": "Result", "suggestions": [{"id": "1", "reason": "Named result"}]}
        if "fields" in task:
            calls.append(task)
            return _classified()
        if "step" in task:
            templates = {
                "把结果整理成表格放在中间": "结果如下。\n\n| 字段 | 数值 |\n| --- | --- |\n| Result | 50 |",
                "只解释这张表": "结果是 50。",
                "画个流程图": '```mermaid\nflowchart LR\nA["输入"]\nB["结果"]\nA --> B\n```',
                "生成 JSON 放到中间": '校验值\n```json\n{"Result":50}\n```',
            }
            if task["message"] in templates:
                assert "mermaid" in task["task"]
                return {"answer": templates[task["message"]], "action": "answer", "instruction": "",
                        "inputs": [], "outputs": []}
            calls.append(task)
            action = ["answer", "configure", "repair"][len(calls)-1]
            return {"answer": "请确认本次设置" if action != "answer" else "请告诉我输入和输出。",
                    "action": action, "instruction": task["message"],
                    "inputs": ["Model!A1"], "outputs": ["Result"]}
        if "excel_checks" in task:
            return {"answer": "Change to 19", "disable": [], "remove": [],
                    "upsert": [{"id": "single_001", "kind": "single",
                                "values": [{"address": "Model!A1", "value": "19"}]}]}
        assert task["outputs"] == ["Result"] and task["message"] == calls[1]["message"]
        return {"answer": "Testing 20", "decision": "uncertain", "suggestions": [
            {"key": "Model!A1", "source": "Model!A1", "reason": "User specified",
             "changes": [{"field": "alternative", "value": "20"}]}]}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    with make_server(root.parent.parent, "project") as server, pw.sync_playwright() as engine:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(engine.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        Thread(target=server.serve_forever, daemon=True).start()
        browser = engine.chromium.launch(executable_path=binary)
        try:
            page = browser.new_page(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 390, "height": 844})
            page.set_default_timeout(10000)
            errors = []
            page.on("pageerror", lambda error: errors.append(str(error)))
            page.goto(f"http://127.0.0.1:{server.server_port}/?stage=3")
            assert not page.is_visible("#codex")
            assert page.is_visible('#main [data-pane="matrix"]') and not page.is_visible("#stage-report")
            assert page.evaluate("document.documentElement.scrollWidth") == 390
            page.click("#open-codex")
            page.click("#codex [data-action=chat-candidates]")
            page.get_by_text("Excel 实算验证通过的业务输入").wait_for()
            assert "current" not in calls[0] and "history" not in calls[0]
            assert calls[0]["targets"] == {"Result": "Model!B1"}
            assert {item["address"] for item in calls[0]["fields"]} == {"Model!A1", "Model!A2"}
            assert "Result 50" in page.inner_text("#codex-messages")
            with page.context.expect_page() as opened:
                page.get_by_role("button", name="查看 Excel 逐项实算记录").click()
            pw.expect(opened.value.locator("pre")).to_contain_text("probe_1")
            opened.value.close()
            assert not draft.exists()
            assert not page.locator("[data-action=chat-apply]").count()
            page.fill("#codex-input", "以 Model!A1 为输入，测试 20，输出 Result")
            page.click("button[value=chat]")
            page.wait_for_selector("[data-action=chat-apply]")
            assert not draft.exists()
            assert wf.load_workflow(root)[1] == original
            assert "Result 50" in calls[1]["history"][-1]["content"]
            assert calls[1]["candidates"]["outputs"][0]["name"] == "Result"
            with page.expect_navigation():
                page.click("[data-action=chat-apply]")
            assert wf.read_json(draft)["cases"][1]["values"] == {"Model!A1": 20}
            page.click("#open-codex")
            assert page.is_visible("[data-action=chat-review]")
            page.fill("#codex-input", "把 20 改成 19")
            page.press("#codex-input", "Enter")
            page.click("[data-action=chat-apply]")
            page.wait_for_selector("#matrix-form")
            assert wf.read_json(draft)["cases"][1]["values"] == {"Model!A1": 20}
            with page.expect_navigation():
                page.click("#matrix-form .primary")
            assert wf.read_json(draft)["cases"][1]["values"] == {"Model!A1": 19}
            assert wf.load_workflow(root)[1] == original
            assert page.is_visible('#main [data-pane="matrix"]')
            page.click("#open-codex")
            assert page.is_visible("#codex-input")
            for prompt, selector in [
                ("把结果整理成表格放在中间", "table td"),
                ("画个流程图", ".module-flow b"),
                ("生成 JSON 放到中间", ".json-tree summary"),
            ]:
                page.fill("#codex-input", prompt)
                page.press("#codex-input", "Enter")
                page.wait_for_selector("#projected-message " + selector)
                assert not page.is_visible("#codex")
                page.click("#open-codex")
                if "表格" in prompt:
                    page.fill("#codex-input", "只解释这张表")
                    page.press("#codex-input", "Enter")
                    page.get_by_text("结果是 50。", exact=True).wait_for()
                    assert "Result" in page.inner_text("#projected-message table")
                    assert page.is_visible("#codex")
            page.click(".codex-head [data-action=codex]")
            page.click("#projected-message .bar button")
            assert page.is_visible('#main [data-pane="matrix"]')
            assert wf.load_workflow(root)[1]["stages"] == original["stages"]
            assert not errors
        finally:
            browser.close()
            server.shutdown()


def test_baseline_guide_preserves_reviewed_draft_in_browser(scalar_model, monkeypatch):  # noqa: F811
    pw = pytest.importorskip("playwright.sync_api")
    root = scalar_model
    draft_path = root / "studio-work" / "matrix.json"
    _matrix_request(root, "generate", outputs="Result")
    draft = wf.read_json(draft_path)
    draft["review"] = {"decision": "approve", "answer": "Old draft review"}
    draft_path.write_bytes(wf.json_bytes(draft))
    original = draft_path.read_bytes()

    def unexpected_model_call(*args, **kwargs):
        pytest.fail("Baseline confirmation and submission must not contact Codex")

    monkeypatch.setattr(studio_codex, "_invoke", unexpected_model_call)
    with make_server(root.parent.parent, "project") as server, pw.sync_playwright() as engine:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(engine.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        Thread(target=server.serve_forever, daemon=True).start()
        browser = engine.chromium.launch(executable_path=binary)
        try:
            page = browser.new_page(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 1380, "height": 900})
            page.goto(f"http://127.0.0.1:{server.server_port}")
            page.click('#steps [data-value="2"]')
            submit_draft = ".guide-next [data-action=chat-submit]"
            assert page.is_visible(submit_draft)

            def set_baseline(enabled):
                page.click("#chat-options > summary")
                page.click("[data-action=edit-matrix]")
                page.locator("#baseline-only").set_checked(enabled)
                page.keyboard.press("Escape")
                page.click('#steps [data-value="1"]')
                page.click('#steps [data-value="2"]')

            set_baseline(True)
            assert not page.locator("[data-action=chat-review], [data-action=chat-submit], [data-action=chat-apply]").count()
            assert "Old draft review" not in page.inner_text("#codex-messages")
            page.click(".guide-next [data-action=chat-baseline]")
            assert page.input_value("#action-form textarea") == "Result"
            page.click("#action-form [data-action=close]")
            set_baseline(False)
            assert page.is_visible(submit_draft)
            set_baseline(True)
            page.click(".guide-next [data-action=chat-baseline]")
            page.check("#action-form input[type=checkbox]")
            with page.expect_navigation():
                page.click("#action-form .primary")
            page.wait_for_selector(".guide-next [data-action=stage-review]")
            assert draft_path.read_bytes() == original
        finally:
            browser.close()
            server.shutdown()


def test_matrix_in_browser(scalar_model, monkeypatch):  # noqa: F811
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    pw = pytest.importorskip("playwright.sync_api")
    root = scalar_model
    tasks = []
    (root.parent / "studio-replay.json").write_bytes(wf.json_bytes({
        "schema": "studio.replay.v1", "source": wf.load_workflow(root)[1]["source"]["workbook_sha256"],
        "outputs": ["Result"], "rows": [["saved", 1, 12, 12, 0]], "formulas": 1, "exact": 1,
        "tolerance": 1e-12, "scope": "", "scopeEn": "", "note": "", "noteEn": "", "review": "",
    }))

    allow_review = Event()
    uncertain_review = Event()

    def invoke(task, *, response_schema=None):
        if "current" in task and "excel_checks" in task:
            assert task["current"]["cases"][1]["values"] == {"Model!A1": 20}
            return {"answer": "Replace the test point", "disable": [], "remove": [],
                    "upsert": [{"id": "single_001", "kind": "single",
                                "values": [{"address": "Model!A1", "value": "19"}]}]}
        if "candidates" in task:
            assert task["candidates"]["1"]["address"] == "Model!B1"
            tasks.append(task)
            return {"answer": "Check Result", "suggestions": [{"id": "1", "reason": "Final amount"}]}
        tasks.append(task)
        if "fields" in task:
            return _classified()
        if "objects" in task:
            return {"answer": "Check the chosen fields", "decision": "uncertain", "suggestions": [
                {"key": "Model!A1", "source": "Model!A1", "reason": "From the source",
                 "changes": [{"field": "label", "value": "Test amount"}, {"field": "alternative", "value": "25"}]},
                {"key": "Model!A2", "source": "Model!A2", "reason": "Term",
                 "changes": [{"field": "alternative", "value": "3"}]}
            ]}
        assert allow_review.wait(12)
        return {"answer": "Checked current cases", "decision": "uncertain" if uncertain_review.is_set() else "approve",
                "suggestions": []}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    with make_server(root.parent.parent, "project") as server, pw.sync_playwright() as engine:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(engine.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        Thread(target=server.serve_forever, daemon=True).start()
        browser = engine.chromium.launch(executable_path=binary)
        try:
            page = browser.new_page(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 1380, "height": 900})
            errors = []
            page.on("pageerror", lambda e: errors.append(str(e)))
            page.on("dialog", lambda dlg: dlg.accept())
            page.set_default_timeout(16000)
            page.goto(f"http://127.0.0.1:{server.server_port}")
            for title in ("独立实算对账", "Independent recalculation"):
                page.click('#steps [data-value="0"]')
                assert title not in page.inner_text("#main")
                page.click('#steps [data-value="4"]')
                assert title in page.inner_text("#main")
                assert page.locator("#replay-rows tbody tr").count() == 1
                assert ("次输出比较" if title == "独立实算对账" else "output comparisons") in page.inner_text("#main")
                page.click("#studio-language")
            page.click('#steps [data-value="2"]')

            def submit(selector="#matrix-form .primary"):
                with page.expect_navigation():
                    page.click(selector)

            def editor():
                if not page.is_visible("#codex"):
                    page.click("#open-codex")
                page.click("#chat-options > summary")
                page.click("[data-action=edit-matrix]")
                assert page.is_visible("#matrix-editor")

            editor()
            assert page.locator(".field-toggle:visible").count() == 2
            assert page.is_visible("#fields-inputs") and not page.is_visible("#fields-outputs")
            assert page.locator(".field-toggle").first.get_attribute("id") == "define-inputs"
            assert page.is_visible(".matrix-start [data-matrix=auto]")
            page.click("#next-outputs")
            assert page.is_visible("#fields-outputs") and not page.is_visible("#fields-inputs")
            assert not page.locator("#fields-outputs [data-matrix=auto]").count()
            assert not page.locator(".matrix-extra").count()
            page.click("[data-matrix=generate]")
            assert page.is_visible("#matrix-form [name=outputs]")
            page.click("#matrix-form [data-action=close]")
            page.click("#define-outputs")
            page.click("#editor-done")
            assert page.is_visible("#codex")
            assert not page.is_visible("#codex-scope")
            page.fill("#codex-input", "用 Result 做输出，测试 25")
            page.click("#chat-options > summary")
            page.click("#codex-configure")
            assert page.input_value("#matrix-form [name=goal]") == "用 Result 做输出，测试 25"
            page.click("#matrix-form [data-action=close]")
            assert not tasks and not (root / "studio-work" / "matrix.json").exists()
            page.click("#chat-options > summary")
            page.click("#codex-configure")
            submit()
            assert len(tasks) == 2 and all(t["message"] == "用 Result 做输出，测试 25" for t in tasks)
            assert "矩阵识别结果" in page.inner_text("#codex-messages")
            assert not page.locator("[data-matrix=confirm]").count()
            page.click("#chat-options > summary")
            page.click("#codex-configure")
            assert "Model!A1" in page.inner_text("#setup-fields") and "Result" in page.inner_text("#setup-fields")
            assert "备份原草稿和复核意见" in page.inner_text("#matrix-form")
            assert "替换手工修改" in page.inner_text("#matrix-form")
            page.select_option("#matrix-form select", index=1)
            assert "Model!A1" not in page.inner_text("#setup-fields")
            page.click("#matrix-form [data-action=close]")
            page.click(".codex-head [data-action=codex]")
            page.click('#steps [data-value="1"]')
            page.click("#open-codex")
            assert not page.is_visible("#codex-scope") and not page.is_visible("#codex-configure")
            page.click(".codex-head [data-action=codex]")
            page.click('#steps [data-value="2"]')
            editor()
            page.click("#define-outputs")
            page.click("[data-matrix=generate]")
            page.fill("#matrix-form [name=outputs]", "Result")
            page.check("#matrix-form input[type=checkbox]")
            submit()
            assert page.is_visible("#fields-inputs") and not page.is_visible("#fields-outputs")
            assert not page.is_visible("#fields-cases")
            page.click("#define-outputs")
            submit("[data-matrix=auto]")
            assert "Test amount" in page.inner_text("#scenario-matrix")
            page.click("#define-inputs")
            assert "AI · 25" in page.inner_text("#scenario-matrix")
            assert page.locator("[data-matrix=inputs]").get_attribute("title")
            assert page.locator("#fields-cases > .matrix-table tbody tr").count() == 2
            assert page.locator(".field-toggle:visible").count() == 3
            page.click("#next-cases")
            assert page.is_visible("#fields-cases") and not page.is_visible("#fields-inputs")
            page.click("#define-cases")
            assert not page.is_visible("#fields-cases")
            page.check("#baseline-only")
            assert not page.locator("#define-cases").count()
            page.click("#submit-baseline")
            assert page.input_value("#action-form textarea") == "Result"
            page.click("#action-form [data-action=close]")
            page.uncheck("#baseline-only")
            tasks.clear()
            page.click("#define-outputs")
            assert not page.is_visible("#fields-inputs")
            page.click("#fields-outputs [data-action=excel-open]")
            page.click("#excel-load-draft")
            assert "Model!B1" in page.inner_text("#excel-inspector")
            assert "Test amount" in page.inner_text("#excel-selected")
            assert "Result" in page.inner_text("#excel-selected")
            page.click("#excel-clear")
            page.click("[data-excel-cell='Model!A1']")
            page.click("#excel-choose-cell")
            assert "Model!A1" in page.inner_text("#excel-selected")
            assert page.is_disabled("#excel-use-matrix")
            page.click("[data-excel-cell='Model!A2']")
            page.click("#excel-choose-cell")
            page.click("[data-excel-cell='Model!B1']")
            assert "=IF(" in page.inner_text("#excel-inspector")
            page.select_option("#excel-output-ref", value="")
            page.click("#excel-choose-cell")
            page.click("#excel-use-matrix")
            assert page.input_value("#matrix-form textarea") == "Model!B1"
            page.click("#matrix-form [data-action=close]")
            editor()
            page.click("#define-outputs")
            page.click("#fields-outputs [data-action=excel-open]")
            page.click("#excel-choose-cell")
            page.select_option("#excel-output-ref", value="Result")
            page.click("#excel-suggest-button")
            suggestion = page.locator(".excel-codex-result input")
            suggestion.wait_for()
            assert tasks[-1]["language"] == "zh-CN"
            tasks.clear()
            assert not suggestion.is_checked()
            page.click("#excel-choose-cell")
            assert suggestion.is_checked()
            suggestion.uncheck()
            assert page.is_disabled("#excel-use-matrix")
            suggestion.check()
            page.click("#excel-use-matrix")
            assert page.input_value("#matrix-form textarea") == "Result"
            assert "Model!A1, Model!A2" in page.inner_text("#matrix-form")
            page.check("#matrix-form input[type=checkbox]")
            submit()
            editor()
            assert page.locator("#fields-cases > .matrix-table tbody tr").count() >= 6
            assert not page.locator("[data-matrix=confirm]").count()
            page.click("#editor-done")
            page.click("#studio-language")
            editor()
            assert "Business scenarios" in page.inner_text("#scenario-matrix")
            page.click("#editor-done")
            page.click("#chat-options > summary")
            assert page.inner_text("#codex-configure") == "Set up draft…"
            page.click("#codex-configure")
            assert "Model!A2" in page.inner_text("#setup-fields")
            page.click("#matrix-form [data-action=close]")
            editor()
            page.locator("#scenario-matrix tr").filter(has_text="random_").first.locator("[data-matrix=edit]").click()
            assert page.input_value("#matrix-form select") == "random"
            submit()
            page.click("#define-inputs")
            submit("[data-matrix=recognize]")
            assert {i["key"] for i in tasks[0]["objects"]} == {"Model!A1", "Model!A2"}
            page.click("#define-inputs")
            page.click("#fields-inputs > details > summary")
            with page.context.expect_page() as opened:
                page.click('#fields-inputs [data-action="open-record"][data-value*="run="]')
            pw.expect(opened.value.locator("pre")).to_contain_text("Source SHA-256")
            opened.value.close()
            assert tasks[0]["language"] == "en"
            page.click("[data-matrix=inputs]")
            page.uncheck("[name=use1]")
            page.fill("[name=values0]", "20")
            submit()
            assert page.is_visible("#fields-cases") and not page.is_visible("#fields-inputs")
            page.route("**/api/matrix", lambda route: route.fulfill(status=400, json={"error": "Review failed"}), times=1)
            page.click("[data-matrix=review]")
            page.wait_for_selector("#codex-job-actions [data-action=job-retry]")
            assert page.is_enabled("[data-matrix=review]") and page.is_visible("#fields-cases")
            assert not page.locator("#matrix-submit").count()
            page.click("[data-matrix=review]")
            page.wait_for_selector("#codex-job-actions [data-action=job-pause]")
            assert page.is_disabled("#define-outputs") and page.is_disabled("#baseline-only")
            assert page.is_disabled("[data-matrix=edit]") and page.is_disabled("[data-matrix=review]")
            assert page.is_enabled("#codex-job-actions [data-action=job-pause]")
            page.click("#editor-done")
            page.click('#steps [data-value="1"]')
            page.click('#steps [data-value="2"]')
            assert page.is_disabled("[data-action=edit-matrix]")
            with page.expect_navigation():
                allow_review.set()
            editor()
            assert not page.locator(".field-body:visible").count()
            assert page.is_visible("#matrix-submit") and page.is_disabled("[data-matrix=confirm]")
            assert page.is_enabled("#define-outputs")
            old = matrix.snapshot(root, wf.load_workflow(root)[1])
            page.click("#editor-done")
            page.click("#chat-options > summary")
            page.click("#codex-diagnose")
            page.uncheck("#matrix-form [name=excel]")
            page.click("#matrix-form .primary")
            page.get_by_text("Replace the test point").wait_for()
            assert matrix.snapshot(root, wf.load_workflow(root)[1]) == old
            assert "Model!A1 = 19" in page.inner_text("#matrix-form")
            submit()
            editor()
            assert "10 → 19" in page.inner_text("#scenario-matrix")
            assert not page.locator("[data-matrix=confirm]").count()
            assert wf.read_json(root / "studio-work" / f"matrix-backup-{old['revision']}.json")["review"] == old["review"]
            page.click("[data-matrix=edit]")
            page.fill("[name=value0]", "18")
            submit()
            assert not page.locator("[data-matrix=confirm]").count()
            assert "10 → 18" in page.inner_text("#scenario-matrix")
            with pytest.raises(ValueError, match="已更新"):
                matrix.run(root, {}, {"revision": old["revision"], "op": "confirm", "confirmed": True}, print)
            page.fill("#matrix-search", "single")
            assert page.locator("#fields-cases > .matrix-table tbody tr:visible").count() == 1
            uncertain_review.set()
            submit("[data-matrix=review]")
            assert not page.locator("#matrix-submit").count()
            assert page.is_enabled("[data-matrix=review]")
            assert "You can submit after the review passes." in page.inner_text("#fields-cases")
            uncertain_review.clear()
            submit("[data-matrix=review]")
            assert tasks[-1]["cases"][1]["values"] == {"Model!A1": 18}
            assert "history" not in tasks[-1] and "recognition" not in tasks[-1]
            page.check("#matrix-checked")
            submit("[data-matrix=confirm]")
            editor()
            assert "Submitted R1" in page.inner_text("#scenario-matrix")
            assert not page.is_visible("#matrix-search")
            assert not page.locator("[data-matrix=confirm]").count()
            assert page.is_visible("[data-action=stage-review]")
            page.click("#define-cases")
            assert page.is_visible("#matrix-search")
            _, manifest = wf.load_workflow(root)
            rev = wf._input_boundary_revision(manifest)
            report = wf.read_json(root / rev["artifact"]["json"])
            assert not rev["decisions"] and not report["open_questions"]
            assert report["sample_boundary"]["case_axes"] == {"Model!A1": [10, 18]}
            page.click("[data-matrix=edit]")
            page.fill("[name=value0]", "19")
            submit()
            assert not page.is_visible("[data-action=stage-review]")
            assert page.is_visible("[data-matrix=review]")
            assert "R1" in page.inner_text("#codex .scope-difference")
            assert "Submitted input boundary · R1 · 2 cases" in page.inner_text(".heading")
            assert "Draft · 2 cases" in page.inner_text(".matrix-start")
            assert not page.is_visible(".approvals") and not page.is_visible("#stage-report")
            page.click("#editor-done")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "report")
            assert page.is_visible("#stage-report") and not page.is_visible(".approvals")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "approvals")
            assert page.is_visible(".approvals") and not page.is_visible("#stage-report")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "matrix")
            editor()
            submit("[data-matrix=review]")
            assert page.is_disabled("[data-matrix=submitReview]")
            page.check("#matrix-checked")
            submit("[data-matrix=submitReview]")
            page.wait_for_selector(".guide-next [data-action=human-approve]")
            editor()
            assert "Submitted R2" in page.inner_text("#scenario-matrix")
            assert not page.locator(".field-body:visible").count()
            assert page.is_enabled("[data-action=human-approve]")
            assert "report_excerpt" in tasks[-1]
            _, manifest = wf.load_workflow(root)
            assert [d["reviewer"] for d in wf._input_boundary_revision(manifest)["decisions"]] == ["agent"]
            assert not errors
        finally:
            browser.close()
            server.shutdown()

@pytest.mark.parametrize("message", ["先识别影响 Result 的输入，分类后用 Excel 实算。",
                                    "What drives Result? Classify the drivers and test them in Excel."])
def test_chat_and_skill_use_same_verification(scalar_model, monkeypatch, message):  # noqa: F811
    from typer.testing import CliRunner

    from excel_to_act.interfaces.cli import app
    from excel_to_act.views.studio_live import Studio

    root = scalar_model
    studio = Studio(root.parent.parent, "project")
    data = studio.snapshot("project")
    data["live"]["messages"] = [{"role": "user", "content": "old settings"}]
    requests = []

    def invoke(task, *, response_schema):
        assert "history" not in task and "current" not in task and "old settings" not in str(task)
        if "intent" in response_schema["properties"]:
            assert task["message"] == message
            return {"intent": "verify_inputs", "target": "Result"}
        assert task["targets"] == {"Result": "Model!B1"}
        requests.append(task["fields"])
        return _classified()

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    monkeypatch.setattr(studio_inputs, "capture_scenarios", _capture_scalar)
    answer = studio._agent(root, data, dict(mode="chat", stage=3, message=message), print)["answer"]
    assert "Result 50" in answer and "[excel-evidence:" in answer
    assert not (root / "studio-work" / "matrix.json").exists()
    out = root.parent / "cli"
    workbook = wf.load_workflow(root)[1]["source"]["step1_source_copy_path"]
    args = ["step3", "recommend-inputs", "--workbook", workbook, "--target", "Result", "--out", str(out)]
    result = CliRunner().invoke(app, args)
    assert result.exit_code == 0, result.output
    assert len(requests) == 2 and requests[0] == requests[1]
    report = wf.read_json(out / "recommendation.json")
    assert report["baseline"] == report["restored"] == {"Result": 12}
    assert report["fields"][0]["recommended"] and report["origin"] == "cli"
    assert set(report["records"]) == {"baseline.json", "probe_1.json", "restore.json"}
    assert CliRunner().invoke(app, args).exit_code != 0
