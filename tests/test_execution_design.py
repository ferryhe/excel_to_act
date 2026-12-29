"""Plan and preview a synthetic projection through the current workflow and Studio."""

from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from copy import deepcopy
import json
from pathlib import Path
import subprocess
import sys
from threading import Event, current_thread

from openpyxl import Workbook
import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.calculation_plan import calculate, plan_status
from excel_to_act.steps.step3.execution_design import execution_context, execution_settings, validate_execution_plan
from excel_to_act.steps.step3.input_boundary import confirmed_boundary_reference
from excel_to_act.steps.step3.objects import ObjectAnalysis
from excel_to_act.steps.step3.ontology import build_ontology
from excel_to_act.steps.step4.generator import generate_model
from excel_to_act.steps.step5.workflow import validate_generated
from excel_to_act.views import studio_codex
from studio_reconciliation_fixture import approve, put
from test_step4_modular_compiler import _different_named_row_axes, _markov_recurrence_fixture
from test_studio_live import reconciliation_client, reconciliation_server, request_body


@pytest.fixture
def execution_project(tmp_path):
    project = tmp_path / "project"
    project.mkdir()
    book = Workbook()
    sheet = book.active
    sheet.title = "Projection"
    cells = {"A1": 10, "B2": "=$A$1", "C2": "=B2+1", "B3": "=C2", "C3": "=B3+1",
             "B4": "=C3", "C4": "=B4+1", "D1": "=A1*2", "E1": "=D1+C4",
             "F2": "=$A$1", "F3": "=F2+2", "F4": "=F3+2"}
    for address, value in cells.items():
        sheet[address] = value
    source = project / "model.xlsx"
    book.save(source)
    book.close()
    source_sha = workflow.hash_file(source)
    promoted = project / "promoted"
    source_copy = promoted / "source_evidence" / source.name
    source_copy.parent.mkdir(parents=True)
    source_copy.write_bytes(source.read_bytes())
    promotion = Path(put(promoted / "promotion.json", {"files": {f"source_evidence/{source.name}": source_sha}})["path"])
    root, manifest = workflow.create_workflow(project / "workflow", {
        "source_id": "projection", "run_id": "small", "workbook_path": str(source),
        "step1_source_copy_path": str(source_copy), "workbook_sha256": source_sha,
    })
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    stage1 = workflow.append_stage_artifact(
        root, 1, "source.json", {}, "Synthetic workbook",
        input_files={"source_workbook": source, "promotion.json": promotion,
                     f"step1:source_evidence/{source.name}": source_copy})
    approve(root, 1)
    index = Path(put(root / "inputs" / "index.json", {"entries": [{"source_id": "projection"}]})["path"])
    stage2 = workflow.append_stage_artifact(root, 2, "index.json", {}, "Synthetic workbook index",
                                            input_files={"step2_index": index},
                                            input_stages={1: stage1["artifact"]["json_sha256"]})
    approve(root, 2)
    targets = [{"target_id": "total", "result_order": 0, "shape": [], "selector": "Projection!E1",
                "start_cells": ["Projection!E1"], "value_type": "number"}]
    catalog = Path(put(root / "inputs" / "catalog.json", {"inputs": ["Projection!A1"]})["path"])
    shared = Path(put(root / "inputs" / "analysis.json", {"status": "pass"})["path"])
    boundary = workflow.append_stage_artifact(
        root, 3, "input_boundary.json",
        {"schema_version": "step3.input_boundary.v1", "phase": "input_boundary", "boundary_sha256": "b" * 64,
         "source": manifest["source"], "target_selection": {"targets": targets}},
        "Synthetic input boundary", input_files={"catalog_input": catalog, "analysis_json": shared},
        input_stages={2: stage2["artifact"]}, initialize_input_boundary_policy=True)
    approve(root, 3)
    manifest = workflow.load_workflow(root)[1]
    reference, boundary_json, boundary_md = confirmed_boundary_reference(root, manifest)
    variables = {}
    mappings = []
    annotations = {}
    for key, coordinates in {"amount": ["A1"], "opening": ["B2", "B3", "B4"], "closing": ["C2", "C3", "C4"],
                             "side": ["D1"], "total": ["E1"], "independent": ["F2", "F3", "F4"]}.items():
        refs = [f"Projection!{address}" for address in coordinates]
        projection = len(refs) > 1
        if projection:
            annotations[key] = {"time_origin": 2}
        variables[key] = {"role": "raw" if key == "amount" else "derived",
                          "kind": "projection_series" if projection else "scalar",
                          "shape": [len(refs)] if projection else [], "axes": [],
                          "source_extents": [{"ref": ref} for ref in refs],
                          "dependencies": [], "error_policy": "preserve", "initial_condition": None}
        if key != "amount":
            mappings.append({"variable_id": key, "module_id": "projection",
                             "equation_family_id": key, "source_members": refs})
    variables["independent"]["equation_segments"] = [{
        "execution": "ascending_recurrence", "recurrence_group": "independent_state", "index_axis": "Period",
        "index_start": 1, "index_stop_exclusive": 3, "snapshot_before_update": True,
    }]
    semantic = {"variables": variables, "source_mappings": mappings, "source": {"source_sha256": source_sha},
                "selection_basis": "static_candidate"}
    plan_ref = put(root / "inputs" / "semantic_plan.json", semantic)
    analysis = {"path": str(root / "inputs"), "artifacts": {"semantic_plan": plan_ref}}
    design = {"targets": targets, "object_model": {"objects": annotations}}
    trace = {"cells": [{"address": f"Projection!{address}", "sheet": "Projection", "formula": formula}
                       for address, formula in cells.items() if isinstance(formula, str)]}
    report = {"schema_version": "step3.analysis_design.v1", "status": "ready_for_review",
              "source": manifest["source"], "binding_sha256": "c" * 64, "analysis": analysis,
              "design": design, "object_analysis": ObjectAnalysis(semantic, design).finish(trace),
              "input_boundary_reference": reference}
    report["ontology"] = build_ontology(semantic, trace, report)
    design_source = Path(put(root / "inputs" / "design.json", design)["path"])
    original = workflow.append_stage_artifact(
        root, 3, "analysis_design.json", report, "Original synthetic design",
        input_files={"design_input": design_source, "step3_semantic_plan": Path(plan_ref["path"]),
                     "source_workbook": source, "step1_source_copy": source_copy, "step3_analysis": shared,
                     "confirmed_input_boundary_json": boundary_json, "confirmed_input_boundary_markdown": boundary_md},
        input_stages={2: stage2["artifact"]})
    approve(root, 3)
    assert calculate(root)["status"] == "pass"
    generated = workflow.append_stage_artifact(
        root, 4, "generation.json", {"status": "ready_for_review"}, "Synthetic generation evidence",
        input_stages={3: original["artifact"]})
    approve(root, 4)
    workflow.append_stage_artifact(
        root, 5, "reconciliation.json", {"status": "ready_for_review"}, "Synthetic reconciliation evidence",
        input_stages={4: generated["artifact"]})
    approve(root, 5)
    return root, boundary, original, report


def _settings():
    return {"order": ["opening", "closing", "independent", "side", "total"], "partitions": [
        {"id": "state", "device": "cpu", "objects": ["opening", "closing"]},
        {"id": "independent", "device": "gpu", "objects": ["independent"]},
        {"id": "totals", "device": "cpu", "objects": ["side", "total"]},
    ]}


def test_execution_constraints_use_ontology_and_compiler_recurrence(execution_project):
    _, _, _, report = execution_project
    context = execution_context(report)
    settings = _settings()
    plan = validate_execution_plan(context, settings)
    assert plan["backend_status"] == "planning_only"
    assert plan["objects"]["opening"]["prerequisites"] == [
        {"ref": "amount", "offsets": []}, {"ref": "closing", "offsets": [-1]}]
    assert plan["recurrences"][0]["row_order"] == "ascending"
    assert {"objects": ["opening", "closing"], "partition": "state", "row_order": "ascending"} in plan["recurrences"]
    assert plan["declared_recurrences"] == [{"group": "independent_state", "objects": ["independent"],
        "axis": "Period", "start": 1, "stop_exclusive": 3, "snapshot_before_update": True}]
    assert {part["id"]: part["wave"] for part in plan["partitions"]} == {"state": 1, "independent": 1, "totals": 2}
    assert plan["cross_partition_dependencies"] == [{"prerequisite": "closing", "consumer": "total", "offsets": [],
                                                     "from_partition": "state", "to_partition": "totals"}]

    reversed_rows = {**settings, "order": ["closing", "opening", "independent", "side", "total"]}
    with pytest.raises(ValueError, match=r"closing must follow opening.*\[0\]"):
        validate_execution_plan(context, reversed_rows)
    split_rows = deepcopy(settings)
    split_rows["partitions"][0]["objects"] = ["opening"]
    split_rows["partitions"][1]["objects"].append("closing")
    with pytest.raises(ValueError, match="one partition: opening, closing"):
        validate_execution_plan(context, split_rows)
    with pytest.raises(ValueError, match="total must follow side"):
        validate_execution_plan(context, {**settings, "order": ["opening", "closing", "independent", "total", "side"]})
    duplicate = deepcopy(settings)
    duplicate["partitions"][0]["objects"].append("total")
    with pytest.raises(ValueError, match="repeated total"):
        validate_execution_plan(context, duplicate)
    cyclic = {**context, "objects": {**context["objects"], "side": {
        **context["objects"]["side"], "prerequisites": [{"ref": "independent", "offsets": []}]}}}
    layout = [
        {"id": "A", "device": "cpu", "objects": ["opening", "closing", "side"]},
        {"id": "B", "device": "gpu", "objects": ["independent", "total"]},
    ]
    with pytest.raises(ValueError, match="Partition dependencies contain a cycle.*closing → total"):
        validate_execution_plan(cyclic, {**settings, "partitions": layout})


@pytest.mark.parametrize("label_axis", [True, False])
@pytest.mark.parametrize(("expression", "offsets"), [
    ("=D2+1", [-1]),
    ("same-row", [0]),
    ("=D3+1", [-1, 0]),
    ("=D2+D3", [-1, 0]),
    ("=D4+1", [-1, 1]),
    ('=INDIRECT("D"&ROW())', [-1]),
])
def test_snapshot_recurrence_uses_mapped_program_offsets(tmp_path, expression, offsets, label_axis):
    semantic, trace = _markov_recurrence_fixture(3)
    left, right = semantic["variables"]
    for mapping in semantic["source_mappings"]:
        mapping["module_id"] = "markov"
    for cell in trace["cells"]:
        cell["sheet"] = "Main"
        if expression == "same-row" and cell["address"].startswith("Main!C"):
            cell["formula"] = "=" + cell["address"].replace("Main!C", "D") + "+1"
        elif cell["address"] == "Main!C3":
            cell["formula"] = expression
    for variable in semantic["variables"].values():
        variable["error_policy"] = "preserve"
    semantic["source"] = {"source_sha256": "f" * 64}
    semantic["selection_basis"] = "static_candidate"
    design = {
        "targets": [{"target_id": "state", "selector": "Main!C4", "start_cells": ["Main!C4"],
                     "result_order": 0, "shape": [], "value_type": "number"}],
    }
    if label_axis:
        design["object_model"] = {"objects": {key: {"index_axis": "markov_step"} for key in (left, right)}}
    ref = put(tmp_path / "semantic_plan.json", semantic)
    report = {"design": design, "object_analysis": ObjectAnalysis(semantic, design).finish(trace),
              "analysis": {"artifacts": {"semantic_plan": ref}}}
    report["ontology"] = build_ontology(semantic, trace, report)
    assert report["ontology"]["calculations"][left]["index_axis"] == ("markov_step" if label_axis else None)
    assert report["ontology"]["calculations"][left]["inputs"] == [{"ref": right, "offsets": []}]
    context = execution_context(report)
    unknown = "INDIRECT" in expression
    expected = {"ref": right, "offsets": offsets}
    if unknown:
        expected["offsets_complete"] = False
    if 0 in offsets:
        expected["snapshot_same_row"] = True
    assert context["objects"][left]["prerequisites"] == [expected]
    if offsets == [-1] and not unknown:
        plan = validate_execution_plan(context, execution_settings(context))
        assert plan["recurrences"][0]["objects"] == [left, right]
    elif 0 in offsets:
        with pytest.raises(ValueError, match=f"{left} requires {right} in the same row"):
            execution_settings(context)
    elif unknown or 1 in offsets:
        with pytest.raises(ValueError, match="unknown or forward"):
            execution_settings(context)


@pytest.mark.parametrize("label_axis", [True, False])
@pytest.mark.parametrize(("future", "cross_sheet", "shared_axis", "bound_trace"), [
    (False, False, False, True), (True, False, False, True), (False, True, False, True),
    (False, False, True, True), (False, False, True, False), (True, False, True, True),
    (False, True, True, True),
])
def test_named_row_axes_use_compiler_evidence(tmp_path, future, cross_sheet, shared_axis, bound_trace, label_axis):
    semantic, trace = _different_named_row_axes(future=future, cross_sheet=cross_sheet)
    left_axis, right_axis = ("period", "period") if shared_axis else ("left_row", "right_row")
    if shared_axis:
        semantic = json.loads(json.dumps(semantic).replace('"left_row"', '"period"').replace('"right_row"', '"period"'))
    for mapping in semantic["source_mappings"]:
        mapping["module_id"] = "model"
    for cell in trace["cells"]:
        cell["sheet"] = cell["address"].split("!")[0]
    for variable in semantic["variables"].values():
        variable.update(kind="projection_series", error_policy="preserve", initial_condition=None)
    semantic["source"] = {"source_sha256": "f" * 64}
    semantic["selection_basis"] = "static_candidate"
    if bound_trace:
        semantic["evidence"] = {"source_candidate_trace": put(tmp_path / "trace.json", trace)}
    design = {
        "targets": [{"target_id": "total", "selector": "Calc!G2", "start_cells": ["Calc!G2"],
                     "result_order": 0, "shape": [], "value_type": "number"}],
    }
    if label_axis:
        design["object_model"] = {"objects": {"model.left": {"index_axis": left_axis},
                                             "model.right": {"index_axis": right_axis}}}
    ref = put(tmp_path / "semantic_plan.json", semantic)
    report = {"design": design, "object_analysis": ObjectAnalysis(semantic, design).finish(trace),
              "analysis": {"artifacts": {"semantic_plan": ref}}}
    report["ontology"] = build_ontology(semantic, trace, report)
    assert report["ontology"]["calculations"]["model.left"]["index_axis"] == (left_axis if label_axis else None)
    context = execution_context(report)
    if future or cross_sheet:
        message = "model.left, model.right:.*future-row" if future else "model.left requires model.right.*unknown"
        with pytest.raises(ValueError, match=message):
            execution_settings(context)
    else:
        assert context["objects"]["model.left"]["prerequisites"] == [{"ref": "model.right", "offsets": [0]}]
        assert context["objects"]["model.right"]["prerequisites"] == [{"ref": "model.left", "offsets": [-1]}]
        plan = validate_execution_plan(context, execution_settings(context))
        assert plan["recurrences"] == [{"objects": ["model.right", "model.left"], "partition": "main",
                                       "row_order": "ascending"}]
        with pytest.raises(ValueError, match="model.left must follow model.right"):
            validate_execution_plan(context, {**execution_settings(context), "order": ["model.left", "model.right"]})


def test_confirm_preserves_concurrent_workflow_review_and_can_retry(execution_project, monkeypatch):
    root, _, original, _ = execution_project
    ready, reviewed = Event(), Event()
    original_write = workflow._atomic_write
    next_revision = f"revision-{original['revision'] + 1:04d}"

    def pause_publication(path, content):
        if path.parent.name == next_revision and path.name == "analysis_design.json":
            ready.set()
            assert reviewed.wait(20)
        original_write(path, content)

    with reconciliation_server(root.parent.parent) as server:
        fetch, page = reconciliation_client(server)
        settings = _settings()
        code, _, raw = fetch("/api/execution-plan", request_body(page, action="preview", settings=settings))
        assert code == 200
        confirmation = request_body(page, action="confirm", settings=settings, preview=json.loads(raw)["preview"])
        with monkeypatch.context() as controlled:
            controlled.setattr(workflow, "_atomic_write", pause_publication)
            with ThreadPoolExecutor(max_workers=1) as executor:
                pending = executor.submit(fetch, "/api/execution-plan", confirmation)
                try:
                    assert ready.wait(10)
                    decision = subprocess.run([
                        sys.executable, "-m", "excel_to_act.interfaces.cli", "workflow", "reject",
                        "--workflow", str(root), "--stage", "3", "--reviewer", "human", "--return-to", "3",
                        "--message", "Concurrent design review",
                    ], capture_output=True, encoding="utf-8", timeout=15, check=False)
                    assert decision.returncode == 0, decision.stdout + decision.stderr
                    receipt = json.loads(decision.stdout)["receipt"]
                    assert receipt["decision"] == "reject"
                finally:
                    reviewed.set()
                code, _, raw = pending.result()
        assert code == 400, raw
        assert not (root / "stage3" / next_revision).exists()
        assert not list((root / "stage3").glob(".pending-*"))
        fetch, refreshed = reconciliation_client(server)
        code, _, raw = fetch("/api/execution-plan", request_body(refreshed, action="preview", settings=settings))
        assert code == 200, raw
        code, _, raw = fetch("/api/execution-plan", request_body(
            refreshed, action="confirm", settings=settings, preview=json.loads(raw)["preview"]))
        assert code == 200 and json.loads(raw)["revision"] == original["revision"] + 1

    manifest = workflow.load_workflow(root)[1]
    old = manifest["stages"]["3"]["revisions"][original["revision"] - 1]
    assert old["decisions"][-1]["message"] == "Concurrent design review"
    assert not workflow.current_revision(manifest, 3)["decisions"]


@pytest.mark.parametrize("winner", ["studio", "classification"])
def test_classification_and_confirmation_serialize_without_losing_design(execution_project, monkeypatch, winner):
    root, _, original, _ = execution_project
    _, manifest = workflow.load_workflow(root)
    manifest.pop("calculation_plan")
    workflow._write_manifest(root, manifest)
    prepared, confirming, resume = Event(), Event(), Event()
    lock = workflow._manifest_commit_lock
    write = workflow._write_manifest

    @contextmanager
    def pause_classification_before_lock(path):
        if current_thread().name.startswith("classify"):
            if winner == "studio":
                prepared.set()
                assert resume.wait(10)
        else:
            confirming.set()
        with lock(path):
            yield

    def pause_classification_while_committing(path, document):
        if winner == "classification" and current_thread().name.startswith("classify"):
            prepared.set()
            assert resume.wait(10)
        write(path, document)

    with reconciliation_server(root.parent.parent) as server:
        fetch, data = reconciliation_client(server)
        settings = _settings()

        def preview(page):
            code, _, raw = fetch("/api/execution-plan", request_body(page, action="preview", settings=settings))
            assert code == 200, raw
            return request_body(page, action="confirm", settings=settings, preview=json.loads(raw)["preview"])

        requested = preview(data)
        with monkeypatch.context() as controlled:
            controlled.setattr(workflow, "_manifest_commit_lock", pause_classification_before_lock)
            controlled.setattr(workflow, "_write_manifest", pause_classification_while_committing)
            with (ThreadPoolExecutor(max_workers=1, thread_name_prefix="classify") as classifier,
                  ThreadPoolExecutor(max_workers=1) as browser_request):
                calculation = classifier.submit(calculate, root)
                try:
                    assert prepared.wait(10)
                    confirmation = browser_request.submit(fetch, "/api/execution-plan", requested)
                    if winner == "studio":
                        code, _, raw = confirmation.result()
                        assert code == 200, raw
                    else:
                        assert confirming.wait(10)
                finally:
                    resume.set()
                if winner == "studio":
                    with pytest.raises(ValueError, match="Workflow changed during calculation planning"):
                        calculation.result()
                else:
                    assert calculation.result()["status"] == "pass"
                    code, _, raw = confirmation.result()
                    assert code == 400 and "workflow changed" in json.loads(raw)["error"].casefold()
        if winner == "classification":
            fetch, data = reconciliation_client(server)
            code, _, raw = fetch("/api/execution-plan", preview(data))
            assert code == 200, raw
    _, manifest = workflow.load_workflow(root)
    assert workflow.current_revision(manifest, 3)["revision"] == original["revision"] + 1
    approve(root, 3)
    resumed = calculate(root)
    assert resumed["binding"]["design_revision"] == original["revision"] + 1


def test_formal_exact_case_review_receives_saved_execution_plan(execution_project, monkeypatch, tmp_path):
    _, _, _, source_report = execution_project
    report = deepcopy(source_report)
    report["design"]["tool_interface"] = {"support_domain": {"status": "exact_cases"}}
    report["case_semantics"] = []
    tasks = []
    monkeypatch.setattr(studio_codex, "_invoke", lambda task: tasks.append(task) or {
        "answer": "Local mocked review", "decision": "uncertain", "suggestions": [],
    })
    for revision, device in enumerate((None, "cpu", "gpu"), 1):
        if device:
            settings = _settings()
            settings["partitions"][1]["device"] = device
            report["design"]["execution_plan"] = settings
            report["execution_plan"] = validate_execution_plan(execution_context(source_report), settings)
        files = {"json": workflow.json_bytes(report), "md": b"Private detail in the checked report"}
        stage = {"stage": 3, "revision": revision, "status": "awaiting_confirmation"}
        for kind, content in files.items():
            path = tmp_path / f"design-{revision}.{kind}"
            path.write_bytes(content)
            stage[f"{kind}Path"] = str(path)
            stage[f"{kind}Sha256"] = workflow.hash_bytes(content)
        result = studio_codex.run_codex({"locale": "en", "stages": [stage]}, "stage-review", "", [], [], 3, lambda _: None)
        assert result["evidence"]["revision"] == revision and result["decision"] == "uncertain"
    legacy, cpu, gpu = (task["checks"]["design_evidence"]["formal_design"]["execution_plan"] for task in tasks)
    assert legacy == {}
    assert all(task["report_excerpt"] == "" for task in tasks)
    assert all("Private detail" not in repr(task) for task in tasks)
    assert gpu["order"] == _settings()["order"]
    assert gpu["backend_status"] == "planning_only" and gpu["dependency_basis"] == "static"
    assert gpu["partitions"][1] == {"id": "independent", "device": "gpu", "objects": ["independent"],
                                    "prerequisite_partitions": [], "wave": 1}
    assert {"consumer": "opening", "ref": "closing", "offsets": [-1]} in gpu["prerequisites"]
    assert gpu["cross_partition_dependencies"][0]["from_partition"] == "state"
    assert any(row["row_order"] == "ascending" for row in gpu["recurrences"])
    assert gpu["declared_recurrences"][0]["snapshot_before_update"] is True
    assert "CPU/GPU" in tasks[2]["criteria"] and "CPU/GPU" not in tasks[0]["criteria"]
    assert cpu["partitions"][1]["device"] == "cpu" and tasks[1] != tasks[2]
    cpu["partitions"][1]["device"] = "gpu"
    assert tasks[1] == tasks[2]


def test_execution_plan_http_binds_preview_to_design_and_preserves_history(execution_project):
    root, boundary, original, _ = execution_project
    _, before = workflow.load_workflow(root)
    with reconciliation_server(root.parent.parent) as server:
        fetch, data = reconciliation_client(server)

        def submit(snapshot, action, **fields):
            code, _, raw = fetch("/api/execution-plan", request_body(snapshot, action=action, **fields))
            return code, json.loads(raw)

        code, opened = submit(data, "open")
        assert code == 200 and opened["revision"] == original["revision"] and not opened["saved"]
        other = deepcopy(_settings())
        other["partitions"][1]["device"] = "cpu"
        code, preview = submit(data, "preview", settings=_settings())
        assert code == 200
        competing = submit(data, "preview", settings=other)[1]
        assert competing["preview"] != preview["preview"]
        assert preview["impact"] == {"old_decisions": True, "classification": 1,
                                     "generation": 1, "reconciliation": 1, "delivery": False}
        assert submit(data, "confirm", settings=other, preview=preview["preview"])[0] == 400
        assert workflow.load_workflow(root)[1] == before
        semantic = Path(original["input_files"]["step3_semantic_plan"]["path"])
        checked_semantic = semantic.read_bytes()
        semantic.write_bytes(checked_semantic + b" ")
        assert submit(data, "confirm", settings=_settings(), preview=preview["preview"])[0] == 400
        assert workflow.load_workflow(root)[1] == before
        semantic.write_bytes(checked_semantic)
        code, result = submit(data, "confirm", settings=_settings(), preview=preview["preview"])
        assert code == 200, result
        assert submit(data, "confirm", settings=other, preview=competing["preview"])[0] == 400
        _, refreshed = reconciliation_client(server)
        code, opened = submit(refreshed, "open")
        assert code == 200 and opened["revision"] == result["revision"]
        assert opened["saved"] and opened["settings"] == _settings()
        assert [row["status"] for row in refreshed["stages"][3:5]] == ["stale", "stale"]
        assert refreshed["calculation"]["status"] == "stale"

    _, after = workflow.load_workflow(root)
    saved = workflow.current_revision(after, 3)
    historical = after["stages"]["3"]["revisions"][original["revision"] - 1]
    assert historical == workflow.current_revision(before, 3)
    assert saved["input_files"] == historical["input_files"]
    assert saved["input_stages"] == historical["input_stages"]
    assert after["stages"]["4"] == before["stages"]["4"] and after["stages"]["5"] == before["stages"]["5"]
    assert after["input_boundary"]["revision"] == boundary["revision"]
    assert not saved["decisions"]
    assert workflow.stage_status(root, after, 3)["status"] == "awaiting_confirmation"
    assert [workflow.stage_status(root, after, stage)["status"] for stage in (4, 5)] == ["stale", "stale"]
    assert plan_status(root, after)["status"] == "stale"
    assert "stage 3 is awaiting_confirmation" in generate_model(root)["reason"]
    assert "stage 4 is stale" in validate_generated(root)["reason"]
    assert "CPU/GPU selections record planning intent" in (root / saved["artifact"]["md"]).read_text(encoding="utf-8")
    with pytest.raises(ValueError, match="workflow changed"):
        workflow.record_decision(root, 3, "human", "approve", "Old design shown",
                                 expected_manifest=data["live"]["manifest"])


def test_execution_plan_in_chromium(execution_project):
    root, _, original, _ = execution_project
    playwright = pytest.importorskip("playwright.sync_api")
    with reconciliation_server(root.parent.parent) as server, playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.exists() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chrome or Chromium required")
        browser = pw.chromium.launch(executable_path=executable)
        context = browser.new_context(http_credentials={"username": "studio", "password": server.password})
        context.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale: 'en'}));")
        page, other = context.new_page(), context.new_page()
        url = f"http://127.0.0.1:{server.server_port}/?project=project&stage=3&view=execution-plan"
        for tab in (page, other):
            tab.goto(url)
            playwright.expect(tab.get_by_role("heading", name=f"Execution plan · R{original['revision']}")).to_be_visible()
            tab.get_by_label("Target device intent").select_option("gpu")
            tab.get_by_role("button", name="Preview execution plan").click()
            playwright.expect(tab.get_by_role("button", name="Confirm and submit this preview")).to_be_enabled()
        panel = page.locator('[data-pane="execution-plan"]')
        playwright.expect(panel).to_contain_text("Will become stale")
        playwright.expect(panel).to_contain_text("Reconciliation R1")
        ordering = page.get_by_label("Execution order", exact=False)
        original_order = ordering.input_value()
        ordering.fill("total")
        playwright.expect(page.get_by_role("button", name="Confirm and submit this preview")).to_be_disabled()
        page.get_by_role("button", name="Preview execution plan").click()
        playwright.expect(panel.locator("[data-plan-status]")).to_contain_text("missing")
        ordering.fill(original_order)
        page.get_by_role("button", name="Preview execution plan").click()
        playwright.expect(page.get_by_role("button", name="Confirm and submit this preview")).to_be_enabled()
        other.get_by_role("button", name="Confirm and submit this preview").click()
        playwright.expect(other.get_by_role("heading", name=f"Execution plan · R{original['revision'] + 1}")).to_be_visible()
        page.get_by_role("button", name="Confirm and submit this preview").click()
        playwright.expect(panel.locator("[data-plan-status]")).to_contain_text("Refresh Studio")
        other.reload()
        playwright.expect(other.get_by_label("Target device intent")).to_have_value("gpu")
        playwright.expect(other.get_by_text("This design has a saved execution plan.")).to_be_visible()
        browser.close()


@pytest.mark.parametrize("endpoint", ["A1", "$A$1"])
def test_same_physical_offset_endpoint_preserves_unrelated_guard_proof(endpoint):
    from excel_to_act.steps.step3.calculation import _Parser
    from excel_to_act.steps.step4.execution_plan import execution_plan

    calls = [("main!B1", "conditional"), ("main!C1", "reader"), ("main!D1", "other")]
    formulae = ['=IF(Mode="A",10,20)', '=IF(Mode="A",B1,0)', f'=SUM(A1:OFFSET({endpoint},1,0))']
    programs = {}
    for (address, owner), formula in zip(calls, formulae, strict=True):
        node = _Parser(formula, "Main", keep_anchors=True).parse()
        programs[address] = (*node, owner) if node[:2] == ("call", "IF") else node
    _, conflicts = execution_plan(programs, calls, {"mode": {"variable_id": "mode"}},
                                  {"Main!C1": "reader", "Main!D1": "other"})
    assert conflicts["conditional/false"]["readers"] == ["reader"]
