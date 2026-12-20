import os
from pathlib import Path
import shutil
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3 import calculation
from excel_to_act.views import studio_actions, studio_matrix, studio_matrix_native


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
def test_scalar_matrix_reconciles_full_native_excel(scalar_model, monkeypatch, selector):
    _reconcile_scalar_matrix(scalar_model, monkeypatch, selector)


@pytest.mark.parametrize("scalar_model,selector", [(True, "Result"), (False, "Model!B1")], indirect=["scalar_model"])
def test_scalar_bundle_generation_and_reconciliation_without_excel(scalar_model, monkeypatch, selector):
    """Exercise the same compiler and standalone model in CI, with fixed Excel responses."""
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
    _reconcile_scalar_matrix(scalar_model, monkeypatch, selector)
    assert observed == [10, 15, 10, 15]


def _reconcile_scalar_matrix(root, monkeypatch, selector):
    matrix = _matrix()
    matrix["cases"][1]["id"] = "sealed"
    _assert_pass(_submit(root, matrix, selector))
    _approve(root, 3)
    _, manifest = workflow.load_workflow(root)
    messages = []
    prepared = _assert_pass(studio_actions._prepare_semantics(root, manifest, messages.append))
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
    assert report["verified_request_variant_count"] == 2
    assert report["target_names"] == [selector]
    _approve(root, 4)
    compared = _assert_pass(studio_actions.run_action(root, data, "step5-variations", {}, None, print))
    report = workflow.read_json(root / compared["artifact"]["json"])
    assert report["compared"]["exact_cases"] == 2
    assert report["mismatch_count"] == 0
    assert report["branch_coverage"]["covered"] == 2
