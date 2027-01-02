from concurrent.futures import ThreadPoolExecutor
from copy import deepcopy
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from threading import Event
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import calculation_batch, conversion_workflow as workflow, seven_stage
from excel_to_act.steps.native_policy import has_native_macro_policy
from excel_to_act.steps.step3 import calculation
from excel_to_act.steps.step5 import workflow as comparison
from excel_to_act.steps.step7 import workflow as final_report
from excel_to_act.views import studio_actions, studio_matrix, studio_matrix_native
from excel_to_act.views.studio_live import Studio
from test_studio_live import reconciliation_client, reconciliation_server, request_body


@pytest.fixture
def scalar_model(tmp_path, request):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Model"
    sheet["A1"], sheet["A2"], sheet["B1"] = 10, 2, "=IF(A1>10,A1*A2,A1+A2)"
    if getattr(request, "param", True):
        workbook.defined_names.add(DefinedName("Result", attr_text="'Model'!$B$1"))
    if getattr(request, "param", None) == "dynamic":
        sheet["A3"] = 0
        workbook.defined_names.add(DefinedName("HiddenRate", attr_text="'Model'!$A$3"))
        sheet["B1"] = '=A1*A2+INDIRECT("Hidden"&"Rate")'
    if getattr(request, "param", None) == "unrelated":
        sheet["B1"] = "=A1*2"
    source = tmp_path / "matrix.xlsx"
    workbook.save(source)
    workbook.close()
    root = Path(studio_actions.create_project(source, tmp_path / "project", print)["workflow"])
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    _approve(root, 1)
    _assert_pass(studio_actions.run_action(root, {"origin": "native"}, "step2-index", {}, None, print))
    _approve(root, 2)
    return root


def _approve(root, stage):
    for role in ("agent", "human"):
        workflow.record_decision(root, stage, role, "approve", "Isolated scalar matrix fixture")


def _assert_pass(result):
    assert result["status"] == "pass", result
    return result


def _matrix():
    return {"inputs": [{"address": "Model!A1", "base": 10, "enabled": True}],
            "cases": [{"id": "saved", "kind": "baseline", "values": {}},
                      {"id": "increased", "kind": "single", "values": {"Model!A1": 15}}],
            "seed": 42}


def _submit(root, matrix, output="Result"):
    _, manifest = workflow.load_workflow(root)
    analysis, targets, catalog = studio_actions._draft_inputs(root, manifest, output, print)
    return studio_matrix_native.prepare_boundary(root, analysis, targets, catalog, matrix, print)


@pytest.mark.parametrize("scalar_model", ["dynamic"], indirect=True)
def test_repair_named_source_from_matrix_traces(scalar_model):
    root = scalar_model
    _, manifest = workflow.load_workflow(root)
    matrix = studio_matrix._new(root, manifest, "Result", print)
    matrix.update(_matrix(), revision="original", review={"decision": "approve"})
    result = _assert_pass(_submit(root, matrix))
    boundary = root / result["artifact"]["json"]
    sample = workflow.read_json(boundary)["sample_boundary"]
    matrix["submitted"] = result["revision"]
    draft = root / "studio-work" / "matrix.json"
    draft.write_bytes(workflow.json_bytes(matrix))
    folder = studio_actions._evidence_dir(root, "matrix-") / "sealed"
    folder.mkdir()
    cases = []
    for request, case in zip(sample["request_cases"], matrix["cases"], strict=True):
        trace = {"source_sha256": sample["source_workbook_sha256"], "case_id": case["id"],
                 "request_sha256": "raw", "names": [{"name": "HiddenRate", "destination": "Model!A3"},
                                                    {"name": "Result", "destination": "Model!B1"}],
                 "cells": [{"role": "source_value", "address": "Model!A3", "value": 0},
                           {"role": "calculated_formula", "address": "Model!B1", "value": 20}]}
        path = studio_matrix_native._write(folder / (case["id"] + ".json"), trace)
        cases.append({"case_id": case["id"], "public_request": request, "raw_request": {"sha256": "raw"},
                      "trace": studio_matrix_native._ref(path)})
    studio_matrix_native._write(folder / "exact_cases.json", {
        "status": "pass", "source_sha256": sample["source_workbook_sha256"],
        "boundary_json_sha256": workflow.hash_file(boundary), "cases": cases})
    before = workflow.hash_file(root / "workflow.json")
    data = {"live": {"manifest": before}}
    preview = studio_matrix.run(root, data, {"op": "checkMappings", "revision": "original"}, print)["mappingGaps"]
    assert preview["items"] == [{"name": "HiddenRate", "address": "Model!A3", "value": 0}]
    assert workflow.read_json(draft) == matrix
    fix = {"op": "fixMappings", "revision": "original", "confirmed": True}
    with pytest.raises(ValueError, match="重新检查"):
        studio_matrix.run(root, data, {**fix, "digest": "stale"}, print)
    studio_matrix.run(root, data, {**fix, "digest": preview["digest"]}, print)
    repaired = workflow.read_json(draft)
    assert "submitted" not in repaired and "review" not in repaired
    assert workflow.hash_file(root / "workflow.json") == before
    assert repaired["cases"] == matrix["cases"] and repaired["inputs"] == matrix["inputs"]
    assert workflow.read_json(draft.with_name("matrix-backup-original.json")) == matrix
    result = _assert_pass(_submit(root, repaired))
    updated = workflow.read_json(root / result["artifact"]["json"])["sample_boundary"]
    assert updated["case_axes"] == sample["case_axes"]
    assert {"address": "Model!A3", "source_literal": 0, "present": True} in updated["fixed_source_literals"]


def test_mixed_excel_number_formats_share_one_axis_choice(scalar_model):
    matrix = _matrix()
    matrix["inputs"].append({"address": "Model!A2", "base": 2, "enabled": True})
    matrix["cases"].extend([
        {"id": "other", "kind": "single", "values": {"Model!A2": 3}},
        {"id": "both", "kind": "combined", "values": {"Model!A1": 15.0, "Model!A2": 3.0}},
    ])
    result = _assert_pass(_submit(scalar_model, matrix))
    sample = workflow.read_json(scalar_model / result["artifact"]["json"])["sample_boundary"]
    assert sample["case_axes"] == {"Model!A1": [10, 15], "Model!A2": [2, 3]}
    assert sample["request_case_count"] == 4


def test_case_map_keeps_single_row_arrays_and_only_active_followers():
    boundary = {"variables": [], "target_selection": {"targets": []}}
    profile = {"families": [{"family_id": "transpose", "source_members": ["Model!B1"],
                             "representative_address": "Model!B1", "member_count": 1}]}
    static = {"source": {}, "array_mappings": [{"instances": [
        {"anchor": "Model!B1", "array_ref": "B1:D1", "shape": [1, 3]},
    ]}]}
    trace = {"cells": [{"address": "Model!D1", "role": "calculated_array_formula", "array_ref": "B1:D1"}],
             "names": []}
    mapping = studio_matrix_native._case_map(boundary, trace, profile, static, {"fields": []},
                                              {"edges": [], "internal_dependencies": []})
    assert mapping["variables"][0]["shape"] == [1, 3]
    assert mapping["array_mappings"][0]["instances"][0]["source_members"] == ["Model!D1"]
    trace["cells"][0]["array_ref"] = "C1:D1"
    with pytest.raises(ValueError, match="数组公式"):
        studio_matrix_native._case_map(boundary, trace, profile, static, {"fields": []},
                                       {"edges": [], "internal_dependencies": []})


def test_scalar_matrix_seals_ordered_requests_and_checks_unchanged_sources(scalar_model):
    matrix = _matrix()
    matrix["cases"][1]["id"] = "input_catalog"
    result = _assert_pass(_submit(scalar_model, matrix))
    report = workflow.read_json(scalar_model / result["artifact"]["json"])
    sample = report["sample_boundary"]
    assert sample["matrix_cases"] == [{"id": "saved", "kind": "baseline"}, {"id": "input_catalog", "kind": "single"}]
    request = Path(sample["request_cases"][1]["path"])
    assert request.name == "input_catalog.json"
    assert request.parent.name == "requests"
    assert workflow.hash_file(request) == sample["request_cases"][1]["sha256"]
    assert sample["fixed_source_literals"] == [{"address": "Model!A2", "present": True, "source_literal": 2}]
    assert sample["case_axes"] == {"Model!A1": [10, 15]}
    assert sample["request_raw_cell_count"] == 1
    assert sample["external_vectors"] == []
    matrix["cases"][1]["values"]["Model!A2"] = 4
    with pytest.raises(ValueError, match="标识、类型或输入无效"):
        _submit(scalar_model, matrix)


def test_manual_matrix_uses_workbook_spelling_through_excel_validation(scalar_model, monkeypatch):
    root = scalar_model
    matrix_path = root / "studio-work" / "matrix.json"

    def run(op, **fields):
        data = {"live": {"manifest": workflow.hash_file(root / "workflow.json")}}
        revision = workflow.read_json(matrix_path)["revision"] if matrix_path.exists() else ""
        return studio_matrix.run(root, data, {"op": op, "revision": revision, **fields}, print)

    with pytest.raises(ValueError, match="多个输出指向同一单元格"):
        run("generate", outputs="result\nResult")
    with pytest.raises(ValueError, match="missing_name"):
        run("generate", outputs="missing_name")
    _assert_pass(run("generate", outputs="result"))
    assert workflow.read_json(matrix_path)["outputs"] == ["Result"]
    monkeypatch.setattr(studio_matrix, "_review", lambda *args: {"decision": "approve"})
    _assert_pass(run("review"))
    submitted = _assert_pass(run("confirm", confirmed=True))
    report = workflow.read_json(root / submitted["artifact"]["json"])
    targets = report["target_selection"]["targets"]
    assert [(row["selector"], row["start_cells"]) for row in targets] == [("Result", ["Model!B1"])]
    _approve(root, 3)

    def capture(*args, targets, **kwargs):
        assert targets == ["Result"]
        return {"status": "pass", "named_targets": {"Result": {"value": None}}}

    monkeypatch.setattr(studio_matrix_native, "capture_excel_oracle", capture)
    _, manifest = workflow.load_workflow(root)
    with pytest.raises(ValueError, match="Result 必须是有限的数值标量"):
        studio_actions._prepare_semantics(root, manifest, print)


@pytest.mark.parametrize("value", [True, "quoted result"])
def test_scalar_matrix_reports_that_an_excel_output_must_be_numeric(scalar_model, monkeypatch, value):
    _assert_pass(_submit(scalar_model, _matrix()))
    _approve(scalar_model, 3)
    monkeypatch.setattr(studio_matrix_native, "capture_excel_oracle",
                        lambda *args, **kwargs: {"status": "pass", "named_targets": {"Result": {"value": value}}})
    _, manifest = workflow.load_workflow(scalar_model)
    with pytest.raises(ValueError, match="Result 必须是有限的数值标量"):
        studio_actions._prepare_semantics(scalar_model, manifest, print)


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1",
                    reason="Set EXCEL_TO_ACT_TEST_NATIVE=1 on Windows with Microsoft Excel")
@pytest.mark.parametrize("scalar_model,selector", [(True, "Result"), (False, "Model!B1")], indirect=["scalar_model"])
def test_scalar_matrix_runs_all_eight_steps_with_native_excel(scalar_model, monkeypatch, selector):
    compared = _reconcile_scalar_matrix(scalar_model, monkeypatch, selector)
    for case in compared["cases"]:
        oracle = workflow.read_json(Path(case["native_oracle"]["path"]))
        assert oracle["engine"] == "Microsoft Excel"
        assert oracle["engine_settings"]["version"] != "synthetic"
        assert has_native_macro_policy(oracle)
    _exercise_isolated_delivery(scalar_model, monkeypatch, selector, compared)


@pytest.mark.parametrize("scalar_model,selector,second_reviewer", [
    (True, "Result", "human"), (False, "Model!B1", "human"), (True, "Result", "delegate"),
    (True, "Result", "concurrent-plan"),
], indirect=["scalar_model"])
def test_scalar_bundle_generation_and_reconciliation_without_excel(scalar_model, monkeypatch, selector,
                                                                   second_reviewer):
    """Exercise the same compiler and standalone model in CI, with fixed Excel responses."""
    observed = _stub_matrix_excel(monkeypatch, selector)
    if selector == "Model!B1":
        # Exercise the CLI path where generation itself first registers the interface.
        monkeypatch.setattr(
            studio_actions, "export_tool_interface", lambda root: {"status": "pass"}
        )
    compared = _reconcile_scalar_matrix(scalar_model, monkeypatch, selector)
    assert observed == [10, 15, 10, 15]
    _exercise_isolated_delivery(
        scalar_model, monkeypatch, selector, compared, second_reviewer=second_reviewer
    )


def test_current_exact_case_needs_paths_for_new_approval_and_candidate(scalar_model, monkeypatch):
    root = scalar_model
    _stub_matrix_excel(monkeypatch, "Result")
    path_evidence = calculation.FormulaEvaluator.execution_path_evidence
    run_action = studio_actions.run_action

    def older_source(self):
        evidence = path_evidence(self)
        evidence.pop("execution_path_source")
        return evidence

    def diagnose_before_reproducing_old_report(*args, **options):
        result = run_action(*args, **options)
        if args[2] != "step5-variations":
            return result
        assert result["status"] == "fail" and result["stage"] == "reconcile"
        diagnostic = workflow.read_json(Path(result["result"]["artifact"]))
        assert diagnostic["status"] == "not_ready" and diagnostic["mismatch_count"] == 0
        assert diagnostic["target_results"]["Result"]["matched"] is True
        assert diagnostic["execution_paths"]["status"] == "unverified"
        assert "Independent execution paths are required" in result["reason"]
        # Recreate the already-issued report to exercise admission without a fresh reconciliation.
        with monkeypatch.context() as old:
            old.setattr(comparison, "_formal_path_gap", lambda *_args: None)
            return run_action(*args, **options)

    monkeypatch.setattr(calculation.FormulaEvaluator, "execution_path_evidence", older_source)
    with monkeypatch.context() as patch:
        patch.setattr(studio_actions, "run_action", diagnose_before_reproducing_old_report)
        leaked = _reconcile_scalar_matrix(root, monkeypatch, "Result")
    reports = [Path(case["report"]["path"]) for case in leaked["cases"]]
    repeated = comparison.finalize_cases(root, reports)
    assert (
        repeated["status"] == "blocked"
        and "Independent execution paths are required" in repeated["reason"]
    )
    assert (
        workflow.stage_status(root, workflow.load_workflow(root)[1], 5)["status"]
        != "simulated_approved"
    )
    with pytest.raises(ValueError, match="Independent execution paths are required"):
        _approve(root, 5)

    # Only simulate the prior approval in the isolated fixture. New admission still runs normally.
    with monkeypatch.context() as old:
        old.setattr(comparison, "_formal_path_gap", lambda *_args: None)
        _approve(root, 5)
    upstream = seven_stage.require_upstream

    def fixture_upstream(path, manifest):
        assert path == root and manifest["mode"] == "synthetic_fixture"
        upstream(path, {**manifest, "mode": "production"})
        return path, manifest

    with monkeypatch.context() as patch:
        patch.setattr(seven_stage, "require_upstream", fixture_upstream)
        with pytest.raises(ValueError, match="Independent execution paths are required"):
            run_action(root, {"origin": "native"}, "step6-candidate", {}, None, print)
        assert workflow.current_revision(workflow.load_workflow(root)[1], 6) is None
        with monkeypatch.context() as old:
            old.setattr(comparison, "_formal_path_gap", lambda *_args: None)
            _assert_pass(run_action(root, {"origin": "native"}, "step6-candidate", {}, None, print))
        with pytest.raises(ValueError, match="Independent execution paths are required"):
            _approve(root, 6)
    assert workflow.load_workflow(root)[1]["delivery"] is None


def _stub_matrix_excel(monkeypatch, selector):
    observed = []

    def excel_response(command, **kwargs):
        request = workflow.read_json(Path(command[command.index("-RequestPath") + 1]))
        assert request["targets"] == [selector]
        override, = request["input_overrides"]
        assert override["qualified_address"] == "Model!A1"
        amount = override["value"]
        observed.append(amount)
        expected = {10: 12, 15: 30}[amount]
        formula = "=IF(A1>10,A1*A2,A1+A2)"
        result = {
            "engine": "Microsoft Excel", "calculation_state": 0, "full_rebuild_seconds": 0.0,
            "macros_executed": False,
            "engine_settings": {"version": "synthetic", "calculation": -4105, "xlm_preflight": "clear",
                                "automation_security": 3, "events_enabled": False},
            "applied_inputs": {"Model!A1": {"value": amount, "formula": str(amount)}},
            "named_targets": {selector: {"value": expected, "formula": formula}},
            "ranges": {r["qualified_address"]: {"values": [[expected]], "formulas": [[formula]],
                                               "excel_errors": [[None]]} for r in request["ranges"]},
        }
        Path(command[command.index("-OutputPath") + 1]).write_bytes(workflow.json_bytes(result))
        return SimpleNamespace(returncode=0)

    monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(calculation, "shutil", SimpleNamespace(copy2=shutil.copy2, which=lambda _: "fixture"))
    monkeypatch.setattr(calculation, "subprocess", SimpleNamespace(run=excel_response))
    return observed


def _reconcile_scalar_matrix(root, monkeypatch, selector, *, inspect_trial=None):
    data = {"origin": "native"}
    matrix = _matrix()
    matrix["cases"][1]["id"] = "sealed"
    _assert_pass(_submit(root, matrix, selector))
    _approve(root, 3)
    messages = []
    prepared = _assert_pass(studio_actions.run_action(root, data, "step3-semantics", {}, None, messages.append))
    progress = [msg for msg in messages if isinstance(msg, dict)]
    assert [(item["phase"], item.get("completed")) for item in progress] == [
        ("boundary", None), ("analysis", None), ("excel", 0), ("excel", 1),
        ("trace", 0), ("trace", 1), ("trace", 2),
        ("mapping", 0), ("mapping", 1), ("mapping", 2), ("design", None),
    ]
    analysis = Path(prepared["analysis"])
    path = Path(prepared["design"])
    data = {"origin": "native", "analysisPath": str(analysis)}
    submitted = _assert_pass(studio_actions.run_action(root, data, "step3-submit", {},
                                                      workflow.read_json(path), print))
    assert submitted["revision"] == 2
    _approve(root, 3)
    classified = _assert_pass(studio_actions.run_action(root, data, "calculation-plan", {}, None, print))
    assert classified["step"] == 4
    assert classified["binding"]["design_sha256"] == submitted["artifact"]["json_sha256"]
    ontology_path = root / classified["artifact"]["ontology"]
    assert workflow.hash_file(ontology_path) == classified["artifact"]["ontology_sha256"]
    ontology = workflow.read_json(ontology_path)
    assert ontology["schema_version"] == "step4.ontology.v1"
    assert ontology["calculations"] and all("classification" in row for row in ontology["calculations"].values())
    # The exporter bars simulated approval in normal use. Keep the simulation in this fixture.
    boundary_status = workflow.input_boundary_status

    def simulated_boundary(path, manifest):
        status = boundary_status(path, manifest)
        if status["status"] == "simulated_input_boundary_confirmed":
            status["status"] = "input_boundary_confirmed"
        return status

    monkeypatch.setattr(workflow, "input_boundary_status", simulated_boundary)
    generated = _assert_pass(studio_actions.run_action(root, data, "step4-generate", {}, None, print))
    report = workflow.read_json(root / generated["artifact"]["json"])
    manifest = workflow.load_workflow(root)[1]
    assert len(manifest["tool_interfaces"]) == 1
    assert manifest["calculation_plan"] == report["calculation_plan"] == {
        key: value for key, value in classified.items() if key not in {"status", "step"}
    }
    stats = report["code_statistics"]
    markdown = (root / generated["artifact"]["md"]).read_text(encoding="utf-8")
    assert f"{stats['unique_formula_modules']} distinct formula modules out of {stats['formula_modules']}" in markdown
    assert f"{stats['unique_pricing_modules']} distinct pricing drivers out of {stats['pricing_modules']}" in markdown
    assert report["verified_request_variant_count"] == 2
    assert report["target_names"] == [selector]
    bundle = Path(generated["bundle"]["path"])
    constraints = report["execution_constraints"]
    assert workflow.read_json(bundle / "model_manifest.json")["execution_constraints"] == constraints
    assert all((bundle / name).is_file() for variant in constraints["variants"].values() for name in variant["files"])
    programs = workflow.read_json(bundle / constraints["file"])["variants"]
    assert sorted(programs) == ["v0001", "v0002"]
    assert all(proof["schedule"]["ordered_members"] == ["model!B1"] for proof in programs.values())
    assert all(proof["targets"][0]["name"] == selector for proof in programs.values())
    assert all(group["ordered_barriers"] == ["short_circuit"]
               for proof in programs.values() for group in proof["groups"].values())
    assert len({proof["scope"]["request_sha256"] for proof in programs.values()}) == 2
    cases, _ = comparison._exact_case_matrix(comparison._exact_case_contract(bundle))
    shared = constraints["package_assets"]
    names = {shared["manifest"], *workflow.read_json(bundle / shared["manifest"])[shared["ledger"]]}
    assert {"family_manifest.json", "source_map.json", "schedule_v0002.json.gz"} <= names
    assert set(constraints["variants"]["v0001"]["files"]).isdisjoint(constraints["variants"]["v0002"]["files"])
    assert set(constraints["variants"]["v0001"]["imports"]) <= names
    detached = bundle.parent / "detached"
    detached.mkdir()
    for name in names:
        shutil.copyfile(bundle / name, detached / name)
    request, output = detached / "request.json", detached / "result.json"
    command = [sys.executable, "-E", "-S", str(detached / "model.py"),
               "--inputs", str(request), "--out", str(output)]
    for case, expected in zip(cases, (12, 30), strict=True):
        shutil.copyfile(case["public_request"]["path"], request)
        process = subprocess.run(command, cwd=detached, capture_output=True, text=True)
        assert process.returncode == 0, process.stderr
        assert workflow.read_json(output)["targets"] == {selector: expected}
    unsigned = workflow.read_json(request)
    next(iter(unsigned["inputs"].values()))["values"] = 13
    request.write_bytes(workflow.json_bytes(unsigned))
    rejected = subprocess.run(command, cwd=detached, capture_output=True, text=True)
    assert rejected.returncode and "approved" in rejected.stderr
    _approve(root, 4)
    if inspect_trial:
        inspect_trial(root)
    app = Studio(root.parent.parent, root.parent.name)
    snapshot = app.snapshot(root.parent.name)
    assert snapshot["calculation"]["batchEnabled"]
    before = workflow.load_workflow(root)[1]
    result = _assert_pass(studio_actions.run_action(
        root, snapshot, "calculation-batch", {"workers": "2"}, None, print,
    ))["calculationBatch"]
    assert result["matched"] == result["cases"] == result["outputs"] == 2
    assert result["workers"] == 2 and result["mismatchCount"] == 0
    assert result["timer_scope"] == "batch_api" and result["seconds"] > 0
    assert app.snapshot(root.parent.name)["calculation"]["batch"] == result
    assert workflow.load_workflow(root)[1] == before
    assert calculation_batch.saved_trial(root, "new-generation", "new-plan") is None
    path = root / "calculation" / "batch.json"
    receipt = workflow.read_json(path)
    assert receipt["summary"] == result
    del receipt["summary"]["timer_scope"]
    legacy_bytes = workflow.json_bytes(receipt)
    path.write_bytes(legacy_bytes)

    for hashes in (["a"], ["b", "a"], ["a", "changed"]):
        with monkeypatch.context() as patch:
            patch.setattr(calculation_batch, "_invoke",
                          lambda folder, source, workers: {"hashes": hashes if workers else ["a", "b"]})
            with pytest.raises(ValueError, match="differs from serial"):
                calculation_batch.run_batch_trial(root, 2)
        assert path.read_bytes() == legacy_bytes

    with monkeypatch.context() as patch:
        def revise_during_execution(folder, source, workers):
            if workers:
                newer = deepcopy(before)
                newer["stages"]["4"]["current_revision"] += 1
                patch.setattr(workflow, "load_workflow", lambda _: (root, newer))
            return {"hashes": ["a", "b"], "timer_scope": "batch_api", "seconds": 0.1, "outputs": 2,
                    "stats": {"workers_used": 2, "formula_reuses": 0, "request_reuses": 0}}

        patch.setattr(calculation_batch, "_invoke", revise_during_execution)
        with pytest.raises(ValueError, match="Workflow changed"):
            calculation_batch.run_batch_trial(root, 2)
    assert path.read_bytes() == legacy_bytes
    assert app.snapshot(root.parent.name)["calculation"]["batch"] == receipt["summary"]
    assert workflow.load_workflow(root)[1] == before
    compared = _assert_pass(studio_actions.run_action(root, data, "step5-variations", {}, None, print))
    report = workflow.read_json(root / compared["artifact"]["json"])
    assert report["compared"]["exact_cases"] == 2
    assert report["mismatch_count"] == 0
    assert report["branch_coverage"]["covered"] == 2
    return report


def _exercise_isolated_delivery(root, monkeypatch, selector, compared, *, second_reviewer="human"):
    def run(action, **fields):
        return studio_actions.run_action(root, {"origin": "native"}, action, fields, None, print)

    _approve(root, 5)
    with pytest.raises(ValueError, match="is synthetic"):
        run("step6-candidate")
    assert run("step7-report")["status"] == "blocked"
    _, manifest = workflow.load_workflow(root)
    assert manifest["mode"] == "synthetic_fixture"
    require_upstream = seven_stage.require_upstream
    stage_status = seven_stage.stage_status
    human_supplemented_stage6 = False

    def simulated_upstream(path, manifest):
        assert path == root and manifest["mode"] == "synthetic_fixture"
        require_upstream(path, {**manifest, "mode": "production"})
        return path, manifest

    def simulated_delivery_review(path, manifest, stage):
        state = stage_status(path, manifest, stage)
        if second_reviewer == "delegate" and stage in (5, 6) and state["status"] == "simulated_approved":
            state = {**state, "delegate": {**state["human"], "receipt_id": f"synthetic-delegate-{stage}",
                                          "reviewer": "delegate", "message": "Synthetic authorized delegate review."}}
            if stage != 6 or not human_supplemented_stage6:
                state.update(reviewer_pair=["agent", "delegate"], human=None)
        if stage == 6 and state["status"] == "simulated_approved":
            assert path == root and manifest["mode"] == "synthetic_fixture"
            return {**state, "status": "approved"}
        return state

    # Exercise the actual package and report paths with fixture-only review receipts.
    with monkeypatch.context() as patch:
        patch.setattr(seven_stage, "require_upstream", simulated_upstream)
        patch.setattr(final_report, "require_upstream", simulated_upstream)
        patch.setattr(seven_stage, "stage_status", simulated_delivery_review)
        patch.setattr(final_report, "stage_status", simulated_delivery_review)
        result = _assert_pass(run("step6-candidate"))
        candidate = workflow.read_json(root / result["artifact"]["json"])
        assert candidate["comparison_case"] == compared["cases"][0]["case_id"] == "saved"
        assert candidate["smoke"]["result_sha256"] == compared["cases"][0]["model_result"]["sha256"]
        with pytest.raises(ValueError, match="requires current Agent and actual human acceptance"):
            run("step6-deliver")
        _approve(root, 6)
        assert run("step7-report")["reason"] == "no effective delivery record"
        if second_reviewer == "concurrent-plan":
            _confirm_plan_during_readback(root, patch, run, candidate)
            return
        delivery = _assert_pass(run("step6-deliver"))["delivery"]
        assert delivery["package_sha256"] == candidate["package_sha256"]
        assert delivery["readback"]["files"] == candidate["files"]
        assert delivery["readback"]["result_sha256"] == candidate["smoke"]["result_sha256"]
        assert _assert_pass(run("step6-deliver"))["idempotent"] is True
        result = _assert_pass(run("step7-report"))
        report = workflow.read_json(root / result["artifact"]["json"])
        assert report["status"] == "ready_for_review" and report["delivery"] == delivery
        assert report["publication"]["comparison"]["sha256"] == candidate["comparison_sha256"]
        assert report["publication"]["comparison"]["case_count"] == 2
        assert [(row["case_id"], row["target_results"][selector]["excel"],
                 row["target_results"][selector]["model"]) for row in report["case_results"]] == [
            ("saved", 12, 12), ("sealed", 30, 30),
        ]
        markdown = (root / result["artifact"]["md"]).read_text(encoding="utf-8")
        assert all(f"{selector} / {case}" in markdown for case in ("saved", "sealed"))
        assert delivery["readback"]["result_sha256"] in markdown
        policy = report["review_policy"]
        assert policy["stage7_required_reviewer_pair"] == ["agent", "human"]
        assert policy["stage7_delegated_approval"] == {
            "reviewer_pair": ["agent", "delegate"],
            "required_workflow_mode": "production",
            "required_authorization_stage": 7,
        }
        assert "Agent and human approval of this exact JSON/Markdown pair by default" in markdown
        assert "authorization covers this native production workflow and the report stage" in markdown
        if second_reviewer == "delegate":
            assert delivery["receipt_id"] == "synthetic-delegate-6"
            for stage in ("5", "6"):
                record = report["stages"][stage]
                review = report["review_policy"]["accepted_stage_reviews"][stage]
                assert record["reviewer_pair"] == review["reviewer_pair"] == ["agent", "delegate"]
                assert record["delegate_receipt"] == review["delegate"]
                assert record["human_receipt"] is review["human"] is None
                assert f"| Step {stage} | Delegate | approve |" in markdown
        _approve(root, 7)
        assert workflow.stage_status(root, workflow.load_workflow(root)[1], 7)["status"] == "simulated_approved"
        if second_reviewer == "delegate":
            human_supplemented_stage6 = True
            assert seven_stage.require_delivery(root) == delivery
            assert workflow.stage_status(root, workflow.load_workflow(root)[1], 7)["status"] == "simulated_approved"

    _, manifest = workflow.load_workflow(root)
    assert manifest["mode"] == "synthetic_fixture"
    assert all(receipt["simulation"] for stage in manifest["stages"].values()
               for revision in stage["revisions"] for receipt in revision["decisions"])
    with pytest.raises(ValueError, match="is synthetic"):
        seven_stage.require_delivery(root)


def _confirm_plan_during_readback(root, monkeypatch, run, old_candidate):
    before = workflow.load_workflow(root)[1]
    old_design = workflow.current_revision(before, 3)
    readback, resume = Event(), Event()
    run_entry = seven_stage._run_entry

    def read_existing_package(*args, **kwargs):
        readback.set()
        assert resume.wait(20)
        return run_entry(*args, **kwargs)

    with reconciliation_server(root.parent.parent, project=root.parent.name) as server:
        fetch, page = reconciliation_client(server, project=root.parent.name)

        def plan(action, **fields):
            code, _, raw = fetch("/api/execution-plan", request_body(page, action=action, **fields))
            assert code == 200, raw
            return json.loads(raw)

        settings = plan("open")["settings"]
        settings["partitions"][0]["device"] = "gpu"
        proof = plan("preview", settings=settings)["preview"]
        with monkeypatch.context() as pause:
            pause.setattr(seven_stage, "_run_entry", read_existing_package)
            with ThreadPoolExecutor(max_workers=1) as executor:
                pending = executor.submit(run, "step6-deliver")
                try:
                    assert readback.wait(10)
                    saved = plan("confirm", settings=settings, preview=proof)
                    assert saved["revision"] == old_design["revision"] + 1
                finally:
                    resume.set()
                with pytest.raises(ValueError, match="Workflow changed before publication"):
                    pending.result()

    _, current = workflow.load_workflow(root)
    assert workflow.current_revision(current, 3)["revision"] == saved["revision"]
    assert current["stages"]["3"]["revisions"][old_design["revision"] - 1] == old_design
    assert current["delivery"] is None and current["delivery_history"] == before["delivery_history"]
    assert [workflow.stage_status(root, current, step)["status"] for step in (3, 4, 5)] == [
        "awaiting_confirmation", "stale", "stale",
    ]
    assert (root / "deliveries" / old_candidate["version"] / "model.py").is_file()
    earlier_result_path, = (root / "deliveries" / ".readback" / old_candidate["version"]).glob("*.json")
    with pytest.raises(ValueError, match="stage 3 is awaiting_confirmation"):
        run("step6-deliver")

    _approve(root, 3)
    _assert_pass(run("calculation-plan"))
    _assert_pass(run("step4-generate"))
    _approve(root, 4)
    compared = _assert_pass(run("step5-variations"))
    assert workflow.read_json(root / compared["artifact"]["json"])["mismatch_count"] == 0
    _approve(root, 5)
    candidate = _assert_pass(run("step6-candidate", version="synthetic-replanned"))
    _approve(root, 6)
    restored = _assert_pass(run("step6-deliver"))["delivery"]
    assert restored["version"] == "synthetic-replanned"
    assert restored["readback"]["result_sha256"] == workflow.read_json(root / candidate["artifact"]["json"])[
        "smoke"]["result_sha256"]
    earlier_result = workflow.read_json(earlier_result_path)
    current_result = workflow.read_json(Path(restored["readback"]["result_path"]))
    assert current_result["targets"] == earlier_result["targets"] == {"Result": 12}
    assert current_result["branch_hits"] == earlier_result["branch_hits"]
    assert seven_stage.require_delivery(root) == restored


@pytest.mark.parametrize("workers", [True, 0, -1, 5, 1.5])
def test_batch_trial_rejects_invalid_worker_count(tmp_path, workers):
    with pytest.raises(ValueError, match="CPU workers"):
        calculation_batch.run_batch_trial(tmp_path, workers)
