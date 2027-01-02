from __future__ import annotations

import json
import hashlib
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from threading import Barrier
from types import SimpleNamespace

import pytest

from openpyxl import Workbook
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import seven_stage
from excel_to_act.steps.step3.calculation import FormulaEvaluator
from excel_to_act.steps.conversion_workflow import (
    _write_manifest,
    append_stage_artifact,
    create_workflow,
    hash_file,
    load_workflow,
    record_decision,
)
from excel_to_act.steps.conversion_workflow import create_workflow as create_native_workflow
from excel_to_act.steps.step5.workflow import (
    _active_formula_addresses,
    _active_formula_details,
    _bound_stage3_design,
    _compare_named_targets,
    _compare_active_formula_members,
    _compare_external_boundary,
    _oracle_range_cells,
    _preflight_oracle,
    _matches,
    _target_shapes,
    _value_has_shape,
    _reconciliation_markdown,
    _verify_python,
    reconcile,
    validate_generated,
)
from excel_to_act.steps.step5 import workflow as step5_workflow


@pytest.mark.parametrize(("record", "reason"), [
    (None, "missing native value"),
    ({"has_formula": False}, "missing native value"),
    ({"value": 3}, "native input is not a verified literal"),
    ({"value": 3, "has_formula": True}, "native input is not a verified literal"),
    ({"value": 3, "formula": "=1+2"}, "native input is not a verified literal"),
    ({"value": 3, "formula": "=1+2", "has_formula": False}, "native input is not a verified literal"),
    ({"value": 4, "has_formula": False}, "value differs"),
    ({"value": 3, "has_formula": False, "excel_error": "#VALUE!"}, "native input contains an Excel error"),
])
def test_saved_primary_input_comparison_requires_typed_literal_evidence(record, reason: str) -> None:
    records = {"'OTHER TAB'!$C$3": {"value": True, "has_formula": False},
               "C3": {"value": 2, "formula": "2"},
               "Inputs!A3": {"value": 45329, "has_formula": False},
               "Inputs!A4": {"value": "#N/A", "has_formula": False, "formula": "#N/A"},
               "Inputs!A5": {"value": "=literal", "has_formula": False, "formula": "=literal"}}
    if record is not None:
        records["INPUTS!$a$1"] = record
    mismatches = step5_workflow._compare_saved_primary_inputs(
        {"primary_inputs": records, "engine_settings": {"date_1904": False}},
        {"inputs!A1": 3, "other tab!C3": True, "main!C3": 2,
         "inputs!A3": {"excel_datetime": "2024-02-07T00:00:00", "date_only": False},
         "inputs!A4": "#N/A", "inputs!A5": "=literal"}, legacy=False)
    assert [item["address"] for item in mismatches] == ["inputs!A1"]
    assert mismatches[0]["reason"] == reason


@pytest.mark.parametrize("record", [
    {"value": None, "has_formula": False, "excel_error": "#N/A", "formula": "2042"},
    {"value": {"excel_error": "#N/A"}, "has_formula": False},
])
def test_saved_primary_input_does_not_match_identical_excel_errors(record: dict) -> None:
    error = {"excel_error": "#N/A"}

    mismatches = step5_workflow._compare_saved_primary_inputs(
        {"primary_inputs": {"Input!A1": record}}, {"input!A1": error}, legacy=False)

    assert mismatches == [{"address": "input!A1", "model_source": error, "excel": error,
                           "reason": "native input contains an Excel error"}]


def test_exact_case_formula_trace_replaces_saved_scenario_members(tmp_path: Path) -> None:
    trace = tmp_path / "case-trace.json"
    trace.write_text(json.dumps({"source_sha256": "source", "cells": [
        {"address": "Premium!F20", "role": "calculated_formula", "formula": "=A1+1"},
        {"address": "Premium!G20", "role": "calculated_array_formula", "formula": "=SUM(A1:A2)"},
    ]}), encoding="utf-8")
    report = {"source_sha256": "source", "active_trace": {"path": str(tmp_path / "missing.json")}}
    manifest = {"active_formula_addresses": ["Premium!A1"]}
    ref = {"path": str(trace), "sha256": hash_file(trace)}
    addresses, formulas = _active_formula_details(report, manifest, case_trace=ref)
    assert addresses == ["Premium!F20", "Premium!G20"]
    assert set(formulas) == {"premium!F20", "premium!G20"}
    assert step5_workflow._case_formula_ranges(json.loads(trace.read_text())) == ["Premium!F20:G20"]
    with pytest.raises(ValueError, match="changed"):
        _active_formula_details(report, manifest, case_trace={**ref, "sha256": "stale"})


def _synthetic_receipt_set(tmp_path: Path, monkeypatch, *, count: int = 32,
                           source_sha: str = "source") -> tuple[dict, list[Path]]:
    """Small synthetic receipt set; no workbook or real acceptance evidence."""
    root = tmp_path / "workflow"
    cases, variants, reports = [], [], []
    by_input = {}

    def put(path: Path, value: dict) -> Path:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(value), encoding="utf-8")
        return path

    for index in range(count):
        case_id = f"case-{index:02d}"
        raw = {"main!C3": index}
        overrides = [{"qualified_address": "Main!C3", "value": index}]
        request_data = {"inputs": {"X": {"axes": [], "values": index}}, "external_data": {}}
        input_sha = _canonical_hash(request_data["inputs"])
        dependency_sha = _canonical_hash(request_data["external_data"])
        formula_address = f"Premium!A{index + 1}"
        trace = {"case_id": case_id, "cells": [
            {"address": formula_address, "role": "calculated_formula", "formula": "=1+1"},
            {"address": "Main!C3", "role": "source_value"},
        ]}
        case_root = tmp_path / "source-cases" / case_id
        refs = {}
        for label in ("trace", "raw_request", "public_request", "producer", "profile", "plan"):
            value = {"trace": trace, "raw_request": {"input_overrides": overrides},
                     "public_request": request_data}.get(label, {"case_id": case_id})
            path = put(case_root / f"{label}.json", value)
            refs[label] = {"path": str(path), "sha256": hash_file(path)}
        nested_refs = {}
        for label in ("semantic_map", "case_manifest", "inventory"):
            path = put(case_root / f"{label}.json", {"case_id": case_id})
            nested_refs[label] = {"path": str(path), "sha256": hash_file(path)}
        plan_path = Path(refs["plan"]["path"])
        put(plan_path, {"case_identity": {"case_id": case_id,
                                          "case_manifest": nested_refs["case_manifest"]},
                        "semantic_map_input": nested_refs["semantic_map"]})
        refs["plan"]["sha256"] = hash_file(plan_path)
        profile_path = Path(refs["profile"]["path"])
        put(profile_path, {"case_id": case_id, "inventory": nested_refs["inventory"]})
        refs["profile"]["sha256"] = hash_file(profile_path)
        cases.append(refs)
        variant = {"input_sha256": input_sha, "dependency_sha256": dependency_sha,
                   "trace_sha256": refs["trace"]["sha256"]}
        variants.append(variant)
        by_input[input_sha] = (case_id, refs, variant, trace)
        execution = root / "stage5" / "execution" / case_id
        request = put(execution / "input_request.json", request_data)
        model = put(execution / "model_result.json", {"status": "pass", "input_sha256": input_sha,
                                                      "dependency_sha256": dependency_sha,
                                                      "cells": {formula_address: 2}, "targets": {"GP": 7},
                                                      "raw_inputs": raw})
        validation = put(execution / "execution_validation.json", {
            "schema_version": "step5.execution_validation.v1", "status": "pass",
            "compile_pass": True, "standalone_run_pass": True, "source_sha256": source_sha,
            "stage4_artifact_sha256": "stage4", "input_sha256": input_sha,
            "dependency_sha256": dependency_sha, "request_sha256": hash_file(request),
            "bundle_files": {"model.py": "synthetic-hash"},
            "result_path": str(model), "result_sha256": hash_file(model),
        })
        oracle = put(root / "stage5" / "oracle" / case_id / "excel_oracle.json", {
            "schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
            "engine": "Microsoft Excel", "source_copy_sha256": source_sha, "source_sha256": source_sha,
            "stage4_artifact_sha256": "stage4", "calculation_state": 0,
            "input_sha256": input_sha, "scenario_id": input_sha, "input_overrides": overrides,
            "applied_inputs": {"Main!C3": {"value": index, "excel_error": None}},
            "macros_executed": False, "validation_sha256": hash_file(validation),
            "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
            "named_targets": {"GP": {"value": 7}},
            "ranges": {formula_address: {"qualified_address": formula_address,
                                        "values": [[2]], "formulas": [["=1+1"]],
                                        "excel_errors": [[None]]}},
        })
        report = put(root / "stage5" / "cases" / case_id / "case_report.json", {
            "schema_version": "step5.validation_report.v1", "execution_mode": "variable_input",
            "status": "ready_for_review", "native_verified_exact_input": True,
            "mismatch_count": 0, "source_sha256": source_sha,
            "stage4_artifact_sha256": "stage4", "stage4_bundle_manifest_sha256": "manifest",
            "stage3_design_sha256": "design", "input_sha256": input_sha,
            "dependency_sha256": dependency_sha, "tolerances": {"absolute": 1e-12, "relative": 1e-12},
            "formula_cache_inputs": False, "standalone_project_imports": False,
            "exact_case": {"case_id": case_id, "references": refs, "variant": variant,
                           "formula_member_count": 1},
            "compared": {"comparison_addresses": [formula_address], "active_formula_members": 1,
                         "primary_inputs": 1, "required_primary_inputs": 1,
                         "active_formula_identity_matches": 1, "named_targets": 1, "required_targets": 1},
            "target_results": {"GP": {"model": 7, "excel": 7, "matched": True}},
            "standalone_validation": {"path": str(validation), "sha256": hash_file(validation),
                                      "result_sha256": hash_file(model)},
            "oracle": {"path": str(oracle), "sha256": hash_file(oracle)},
        })
        reports.append(report)
    monkeypatch.setattr(step5_workflow, "_current_exact_case",
                        lambda _contract, validation, _source: by_input[validation["input_sha256"]])
    contract = {"design": {"artifact": {"json_sha256": "design"}},
                "support_domain": {"cases": cases, "status": "exact_cases",
                                   "tolerances": {"absolute": 1e-12, "relative": 1e-12}},
                "verified_cases": variants}
    return contract, reports


def test_exact_case_finalization_requires_all_current_distinct_receipts(tmp_path: Path, monkeypatch) -> None:
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch)
    root = tmp_path / "workflow"
    records, inputs = step5_workflow._verify_case_receipts(
        root, reports, contract, "source", "stage4", "manifest", ["GP"],
        {"model.py": "synthetic-hash"})
    assert len(records) == 32 and len({record["trace_sha256"] for record in records}) == 32
    assert len([name for name in inputs if name.endswith("_native_oracle")]) == 32
    for bad in (reports[:-1], [*reports[:-1], reports[0]]):
        with pytest.raises(ValueError, match="32|duplicate"):
            step5_workflow._verify_case_receipts(root, bad, contract, "source", "stage4", "manifest", ["GP"],
                                                 {"model.py": "synthetic-hash"})
    first = json.loads(reports[0].read_text())
    first["compared"]["comparison_addresses"] = ["Premium!B1"]
    reports[0].write_text(json.dumps(first), encoding="utf-8")
    with pytest.raises(ValueError, match="complete formula set"):
        step5_workflow._verify_case_receipts(root, reports, contract, "source", "stage4", "manifest", ["GP"],
                                             {"model.py": "synthetic-hash"})
    first["compared"]["comparison_addresses"] = ["Premium!A1"]
    first["tolerances"]["absolute"] = 0
    reports[0].write_text(json.dumps(first), encoding="utf-8")
    with pytest.raises(ValueError, match="complete formula set"):
        step5_workflow._verify_case_receipts(root, reports, contract, "source", "stage4", "manifest", ["GP"],
                                             {"model.py": "synthetic-hash"})
    first["tolerances"]["absolute"] = 1e-12
    first["exact_case"]["references"] = contract["support_domain"]["cases"][1]
    reports[0].write_text(json.dumps(first), encoding="utf-8")
    with pytest.raises(ValueError, match="complete formula set"):
        step5_workflow._verify_case_receipts(root, reports, contract, "source", "stage4", "manifest", ["GP"],
                                             {"model.py": "synthetic-hash"})
    first["exact_case"]["references"] = contract["support_domain"]["cases"][0]
    oracle_path = Path(first["oracle"]["path"])
    oracle = json.loads(oracle_path.read_text())
    oracle["ranges"]["Premium!A1"]["values"] = [[3]]
    oracle_path.write_text(json.dumps(oracle), encoding="utf-8")
    first["oracle"]["sha256"] = hash_file(oracle_path)
    reports[0].write_text(json.dumps(first), encoding="utf-8")
    with pytest.raises(ValueError, match="do not reconcile"):
        step5_workflow._verify_case_receipts(root, reports, contract, "source", "stage4", "manifest", ["GP"],
                                             {"model.py": "synthetic-hash"})


def test_exact_case_finalization_rejects_changed_package_file_ledger(tmp_path: Path, monkeypatch) -> None:
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch)
    root = tmp_path / "workflow"
    with pytest.raises(ValueError, match="package result or exact request"):
        step5_workflow._verify_case_receipts(root, reports, contract, "source", "stage4", "manifest", ["GP"],
                                             {"model.py": "different-package-hash"})


def test_exact_case_receipts_recheck_actual_input_readback(tmp_path: Path, monkeypatch) -> None:
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch, count=3)
    root = tmp_path / "workflow"
    verified, _ = step5_workflow._verify_case_receipts(
        root, reports, contract, "source", "stage4", "manifest", ["GP"], {"model.py": "synthetic-hash"})
    assert len(verified) == 3
    receipt = json.loads(reports[0].read_text())
    oracle_path = Path(receipt["oracle"]["path"])
    oracle = json.loads(oracle_path.read_text())
    oracle["applied_inputs"]["Main!C3"]["value"] = 8
    oracle_path.write_text(json.dumps(oracle), encoding="utf-8")
    receipt["oracle"]["sha256"] = hash_file(oracle_path)
    reports[0].write_text(json.dumps(receipt), encoding="utf-8")
    with pytest.raises(ValueError, match="case-00: required inputs did not reconcile"):
        step5_workflow._verify_case_receipts(
            root, reports, contract, "source", "stage4", "manifest", ["GP"], {"model.py": "synthetic-hash"})


@pytest.mark.parametrize("failure", [None, "validate", "oracle", "reconcile"])
def test_run_variations_uses_approved_cases_and_tolerances(tmp_path: Path, monkeypatch, failure) -> None:
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch, count=3)
    root = tmp_path / "workflow"
    create_native_workflow(root, {"workbook_sha256": "source", "workbook_path": str(tmp_path / "source.xlsx")})
    bundle = tmp_path / "bundle"
    bundle.mkdir()
    domain = contract["support_domain"]
    domain["tolerances"] = {"absolute": 1e-9, "relative": 1e-8}
    (bundle / "input_layout.json").write_text(json.dumps({"variable_contract": contract,
        "branch_catalog": {"sites": {}, "exclusions": {}}}), encoding="utf-8")
    monkeypatch.setattr(step5_workflow, "_stage4", lambda _root: ({}, {}, {}, bundle))
    events = []
    request_paths = [Path(case["public_request"]["path"]) for case in domain["cases"]]
    checks = []

    def validate(workflow, *, request_path, python_checks):
        assert workflow == root and request_path in request_paths
        assert python_checks is checks[0] if checks else python_checks == set()
        checks.append(python_checks)
        case = request_path.parent.name
        events.append((case, "validate"))
        if failure == "validate" and case == "case-01":
            return {"status": "blocked", "reason": "isolated run failed"}
        return {"status": "pass", "validation": str(tmp_path / case / "validation.json")}

    def oracle(workflow, *, validation_path):
        assert workflow == root and validation_path.name == "validation.json"
        case = validation_path.parent.name
        events.append((case, "oracle"))
        if failure == "oracle" and case == "case-01":
            return {"status": "blocked", "reason": "native capture failed"}
        return {"status": "pass", "artifact": str(tmp_path / case / "oracle.json")}

    def reconcile_case(workflow, validation, oracle_path, *, abs_tol, rel_tol):
        assert workflow == root and validation.parent == oracle_path.parent
        assert (abs_tol, rel_tol) == (1e-9, 1e-8)
        case = validation.parent.name
        events.append((case, "reconcile"))
        report = str(next(path for path in reports if path.parent.name == case))
        if failure == "reconcile" and case == "case-01":
            return {"status": "fail", "artifact": report, "mismatch_count": 1}
        return {"status": "pass", "artifact": report}

    def finalize(workflow, case_reports, *, exception_reports):
        assert workflow == root and case_reports == reports
        assert exception_reports == [first, second]
        events.append((None, "finalize"))
        return {"status": "pass", "case_count": len(case_reports)}

    monkeypatch.setattr(step5_workflow, "validate_generated", validate)
    monkeypatch.setattr(step5_workflow, "capture_oracle", oracle)
    monkeypatch.setattr(step5_workflow, "reconcile", reconcile_case)
    monkeypatch.setattr(step5_workflow, "finalize_cases", finalize)

    first, second = (tmp_path / key / "fault.json" for key in ("a", "b"))
    for probe in (first, second):
        probe.parent.mkdir()
        probe.write_text("{}", encoding="utf-8")
    invocation = CliRunner().invoke(app, ["step5", "run-variations", "--workflow", str(root),
                                         "--exception-report", str(first), "--exception-report", str(second)])
    assert invocation.exit_code == int(failure is not None), invocation.exception
    result = json.loads(invocation.stdout)
    stages = ("validate", "oracle", "reconcile")
    assert result["tool"] == "step5.run-variations"
    if failure:
        assert result["case_id"] == "case-01" and result["stage"] == failure
        assert result["completed_case_count"] == 1 and result["reason"]
        assert result["evidence"]["request"] == str(request_paths[1])
        assert events == [("case-00", stage) for stage in stages] + [
            ("case-01", stage) for stage in stages[:stages.index(failure) + 1]]
        if failure == "reconcile":
            assert result["evidence"]["case_report"] == str(reports[1])
    else:
        assert result["case_count"] == 3
        assert events == [(path.parent.name, stage) for path in request_paths for stage in stages] + [
            (None, "finalize")]
        (bundle / "input_layout.json").write_text("{}", encoding="utf-8")
        blocked = step5_workflow.run_variations(root)
        assert blocked["status"] == "blocked" and blocked["stage"] == "preflight"
        assert "Return to Step 3" in blocked["reason"]
        assert events.count((None, "finalize")) == 1


@pytest.mark.parametrize("with_faults", [False, True])
def test_formal_report_and_step6_recheck_variation_coverage(tmp_path: Path, monkeypatch, with_faults) -> None:
    source = tmp_path / "source.xlsx"
    source.write_bytes(b"synthetic workbook identity")
    source_sha = hash_file(source)
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch, count=3, source_sha=source_sha)
    contract["external_source_mode"] = "rate_file"
    root = tmp_path / "workflow"
    create_native_workflow(root, {"workbook_sha256": source_sha, "workbook_path": str(source)})
    bundle = root / "stage4" / "bundles" / "revision-0001" / "bundle"
    bundle.mkdir(parents=True)
    layout = bundle / "input_layout.json"
    catalog = {"sites": {"x:1:if": {"arms": ["true", "false"], "origin": "S!D1"}}, "exclusions": {}}
    handlers = {}
    if with_faults:
        for col in ("B", "C"):
            key = f"{col}:1:iferror"
            catalog["sites"][key] = dict(arms=["normal", "fallback"], origin=f"S!{col}1", formula="=IFERROR(A1,0)")
            handlers[key + "/fallback"] = dict(reason="Upstream error", case_id="case-00", forced_cell="S!A1",
                                                forced_value={"excel_error": "#N/A"}, expected=0)
        catalog["exception_tests"] = handlers
    layout.write_text(json.dumps({"variable_contract": contract, "branch_catalog": catalog}), encoding="utf-8")
    model = bundle / "model_manifest.json"
    files = {"input_layout.json": hash_file(layout)}
    model.write_text(json.dumps({"files": files, "target_names": ["GP"],
                                 "support_certificate_sha256": "support",
                                 "variable_input_contract_sha256": "contract"}), encoding="utf-8")
    files["model_manifest.json"] = hash_file(model)
    probes = []
    for arm, rule in handlers.items():
        site = arm.rsplit("/", 1)[0]
        cell = catalog["sites"][site]["origin"]
        path = tmp_path / site[0] / "fault.json"
        path.parent.mkdir()
        probe = dict(source_sha256=source_sha, bundle_manifest_sha256=hash_file(model), arm=arm, cell=cell,
                     original_formula="=IFERROR(A1,0)", control={"S!A1": 2, cell: 2}, excel=0, python=0,
                     branch_hits={site: 2}, match=True, included_in_coverage=False, **rule)
        path.write_text(json.dumps(probe), encoding="utf-8")
        probes.append(path)
    monkeypatch.setattr(step5_workflow, "_stage4", lambda _root: (
        {}, {"artifact": {"json_sha256": "stage4"}}, {"target_names": ["GP"], "bundle": {
            "files": files, "path": str(bundle), "manifest_path": str(model),
        }}, bundle))
    records = [{"case_id": f"case-{index:02d}", "report": {"path": str(path)}, "formula_member_count": 1}
               for index, path in enumerate(reports)]
    for i, record in enumerate(records):
        evidence = tmp_path / f"branches-{i}.json"
        normal = {"branch_hits": dict.fromkeys(catalog["sites"], 1), "cells": {"s!A1": 2, "s!B1": 2, "s!C1": 2}}
        evidence.write_text(json.dumps(normal), encoding="utf-8")
        record["model_result"] = {"path": str(evidence), "sha256": hash_file(evidence)}

    def verify(actual_root, paths, approved, *_args, **_kwargs):
        assert actual_root == root and paths == reports and approved == contract
        return records, {}

    def append(_root, _stage, _name, payload, markdown, **_kwargs):
        assert "2 formula positions" in markdown
        assert "| `case-02` | single | X |" in markdown
        assert "Single-input comparisons across the matrix" in markdown
        assert "## Exception branch tests" in markdown
        faults = payload["exception_branch_tests"]
        assert faults["status"] == ("pass" if with_faults else "not_applicable")
        assert len(faults["probes"]) == len(handlers)
        for item in faults["probes"]:
            file = _kwargs["input_files"]["exception:" + item["arm"]]
            assert file == Path(item["path"]) and hash_file(file) == item["sha256"] in markdown
        report_path.write_text(json.dumps(payload), encoding="utf-8")
        return {"revision": 1, "artifact": {"json": str(report_path)}}

    report_path = root / "stage5" / "formal.json"
    gaps_path = root / "stage5" / "branch-gaps.json"
    monkeypatch.setattr(step5_workflow, "_verify_case_receipts", verify)
    monkeypatch.setattr(seven_stage, "_verify_case_receipts", verify)
    monkeypatch.setattr(step5_workflow, "append_stage_artifact", append)
    if with_faults:
        missing = step5_workflow.finalize_cases(root, reports, probes[:1])
        assert missing["status"] == "blocked" and "C:1:iferror/fallback" in missing["reason"]
        assert not gaps_path.exists()
    original_source = source.read_bytes()
    source.write_bytes(b"changed workbook identity")
    changed = step5_workflow.finalize_cases(root, reports, probes)
    assert changed["status"] == "blocked" and "source workbook changed" in changed["reason"]
    assert not gaps_path.exists()
    source.write_bytes(original_source)
    blocked = step5_workflow.finalize_cases(root, reports, probes)
    assert blocked["status"] == "blocked" and "x:1:if/false" in blocked["reason"]
    assert not report_path.exists()
    assert json.loads(gaps_path.read_bytes()) == {
        "schema_version": "step5.branch_gaps.v1", "stage4_artifact_sha256": "stage4",
        "source_sha256": source_sha, "cases": 3, "outputs": 3, "formulas": 3, "differences": 0,
        "covered": 1 + len(handlers), "outcomes": 2 + 2 * len(handlers), "exceptions": len(handlers),
        "gaps": [{"arm": "x:1:if/false", "cell": "S!D1"}],
    }
    normal["branch_hits"]["x:1:if"] = 2
    evidence.write_text(json.dumps(normal), encoding="utf-8")
    records[-1]["model_result"]["sha256"] = hash_file(evidence)
    result = step5_workflow.finalize_cases(root, reports, probes)
    assert result["status"] == "pass", result
    report = json.loads(report_path.read_text())
    assert report["case_count"] == 3 and report["variation_coverage"]["single_count"] == 2
    seven_stage._require_stage5(report, source_sha, "stage4")
    assert report["branch_coverage"]["covered"] == 2 + len(handlers)
    if with_faults:
        assert report["branch_coverage"]["exception_verified"] == sorted(handlers)
        for path in probes:
            original = path.read_bytes()
            path.write_bytes(original + b"\n")
            with pytest.raises(ValueError, match="exception evidence differs"):
                seven_stage._require_stage5(report, source_sha, "stage4")
            path.write_bytes(original)
        with pytest.raises(ValueError, match="missing for"):
            seven_stage._require_stage5({**report, "exception_branch_tests": None}, source_sha, "stage4")
    report["branch_coverage"]["covered"] = 1
    with pytest.raises(ValueError, match="branch coverage differs"):
        seven_stage._require_stage5(report, source_sha, "stage4")
    report["branch_coverage"]["covered"] = 2 + len(handlers)
    pairs = report["variation_coverage"]["single_input_pairs"]
    pairs["X"] = ["case-01", "case-01"]
    with pytest.raises(ValueError, match="variation coverage differs"):
        seven_stage._require_stage5(report, source_sha, "stage4")
    del report["variation_coverage"]["single_input_pairs"]
    seven_stage._require_stage5(report, source_sha, "stage4")
    report["variation_coverage"]["single_count"] = 1
    with pytest.raises(ValueError, match="variation coverage differs"):
        seven_stage._require_stage5(report, source_sha, "stage4")
    if with_faults:
        _check_output_scope_cli_probes(monkeypatch, root, reports, probes, catalog, source_sha, contract)


def _check_output_scope_cli_probes(monkeypatch, root, reports, probes, catalog, source_sha, contract):
    from excel_to_act.steps.step5 import output_scope, supplement
    from excel_to_act.views import studio_probes

    scope = SimpleNamespace(expected=dict.fromkeys(catalog["sites"], 1), targets={"GP": "S!D1"},
                            summary=lambda _: {})
    monkeypatch.setattr(output_scope, "load_scope", lambda *_: scope)
    monkeypatch.setattr(output_scope, "scope_markdown", lambda _: "")
    monkeypatch.setattr(supplement, "run_supplement", lambda *_args, **_kwargs: {
        "schema_version": "step5.supplement.v1", "scope": "exploratory", "updates_formal_support": False,
        "source_sha256": source_sha, "stage4_artifact_sha256": "stage4", "status": "not_run", "results": [],
    })
    request_paths = [Path(case["public_request"]["path"]) for case in contract["support_domain"]["cases"]]
    monkeypatch.setattr(step5_workflow, "validate_generated", lambda _root, *, request_path, **_kwargs: {
        "status": "pass", "validation": str(reports[request_paths.index(request_path)]),
    })
    monkeypatch.setattr(step5_workflow, "capture_oracle",
                        lambda _root, *, validation_path: {"status": "pass", "artifact": str(validation_path)})
    monkeypatch.setattr(step5_workflow, "reconcile",
                        lambda _root, report, *_args, **_kwargs: {"status": "pass", "artifact": str(report)})
    calls = []

    def ensure(actual_root, _stage4, existing, log):
        assert actual_root == root and not existing and (root / "studio-work").is_dir()
        calls.append(actual_root)
        log("Probe status should not be printed to the CLI JSON stream")
        return probes

    monkeypatch.setattr(studio_probes, "ensure_probes", ensure)
    invalid = root / "invalid_probe.json"
    invalid.write_text(json.dumps({**json.loads(probes[0].read_bytes()), "match": False}), encoding="utf-8")
    for name in ("run-variations", "finalize-cases"):
        args = ["step5", name, "--workflow", str(root)]
        if name == "finalize-cases":
            args += [item for path in reports for item in ("--case-report", str(path))]
        before = len(calls)
        passed = CliRunner().invoke(app, [*args, "--output-scope"])
        assert passed.exit_code == 0, passed.stdout
        assert len(json.loads(passed.stdout)["exception_branch_tests"]["probes"]) == 2
        assert len(calls) == before + 1
        explicit = CliRunner().invoke(app, [*args, "--output-scope", *(
            item for path in probes for item in ("--exception-report", str(path)))])
        assert explicit.exit_code == 0, explicit.stdout
        for options, reason in ((["--output-scope", "--exception-report", str(invalid)], "inconsistent match"),
                                (["--output-scope", "--exception-report", str(probes[0])], "tests missing"),
                                ([], "tests missing")):
            blocked = CliRunner().invoke(app, [*args, *options])
            assert blocked.exit_code == 1 and reason in json.loads(blocked.stdout)["reason"]
        assert len(calls) == before + 1


def test_saved_reconciliation_cannot_replace_the_formal_variation_report(tmp_path: Path, monkeypatch) -> None:
    _, workflow = create_native_workflow(tmp_path, {"workbook_sha256": "source"})
    bundle = tmp_path / "stage4" / "bundle"
    bundle.mkdir(parents=True)
    (bundle / "input_layout.json").write_text(json.dumps({
        "variable_contract": {"support_domain": {"status": "exact_cases"}},
    }), encoding="utf-8")
    monkeypatch.setattr(step5_workflow, "_stage4", lambda _root: (
        workflow, {"artifact": {"json_sha256": "stage4"}}, {}, bundle))
    revision_dir = tmp_path / "stage5" / "revision-0001"
    revision_dir.mkdir(parents=True)
    formal = revision_dir / "validation_report.json"
    formal.write_text('{"execution_mode":"exact_cases","stage4_artifact_sha256":"stage4"}', encoding="utf-8")
    manifest = workflow["stages"]["5"]
    manifest["current_revision"] = 1
    manifest["revisions"].append({"revision": 1, "artifact": {"json": str(formal.relative_to(tmp_path))}})
    _write_manifest(tmp_path, workflow)
    validation = tmp_path / "stage5" / "execution_validation.json"
    validation.write_text(json.dumps({"schema_version": "step5.execution_validation.v1", "status": "pass",
                                      "stage4_artifact_sha256": "stage4", "source_sha256": "source",
                                      "execution_mode": "saved_scenario"}), encoding="utf-8")
    before = (tmp_path / "workflow.json").read_bytes()
    result = reconcile(tmp_path, validation, tmp_path / "stage5" / "oracle.json")
    assert result["status"] == "blocked" and "step5 run-variations" in result["reason"]
    assert (tmp_path / "workflow.json").read_bytes() == before


def test_step5_evidence_directories_are_reserved_exclusively(tmp_path: Path) -> None:
    for parent, prefix in ((tmp_path / "stage5" / "execution", "attempt-"),
                           (tmp_path / "stage5", "oracle-attempt-"),
                           (tmp_path / "stage5" / "cases", f"{'a' * 64}-")):
        parent.mkdir(parents=True, exist_ok=True)
        existing = parent / f"{prefix}0001"
        existing.mkdir()
        (existing / "receipt.json").write_text("preserve", encoding="utf-8")
        barrier = Barrier(8)

        def reserve(_index: int) -> Path:
            barrier.wait(timeout=10)
            return step5_workflow._reserve_evidence_dir(parent, prefix)

        with ThreadPoolExecutor(max_workers=8) as pool:
            reserved = list(pool.map(reserve, range(8)))
        assert {path.name for path in reserved} == {f"{prefix}{index:04d}" for index in range(2, 10)}
        assert all(path.is_dir() for path in reserved)
        assert (existing / "receipt.json").read_text(encoding="utf-8") == "preserve"


def test_stage5_reconciles_declared_vector_and_table_values_recursively() -> None:
    specs = {
        "Scalar": {"shape": []},
        "Vector": {"shape": [2], "result_kind": "vector"},
        "Matrix": {"shape": [2, 2], "result_kind": "table"},
        "Singleton": {"shape": [1], "result_kind": "vector"},
        "RowTable": {"shape": [1, 2], "result_kind": "table"},
        "ColumnTable": {"shape": [2, 1], "result_kind": "table"},
        "BadShape": {"shape": [2, 2], "result_kind": "table"},
    }
    model = {
        "Scalar": 5,
        "Vector": [1.0000000001, {"excel_error": "#N/A"}],
        "Matrix": [[1.0, 2.0], [3.0, 4.0]],
        "Singleton": [False],
        "RowTable": [[None, 2]],
        "ColumnTable": [[3], [4]],
        "BadShape": [[1, 2]],
    }
    native = {
        "Scalar": {"value": 5},
        "Vector": {"shape": [2], "value": [1.0, None], "excel_errors": [None, "#N/A"]},
        "Matrix": {"shape": [2, 2], "value": [[1.0, 2.0000000001], [3.0, 4.0]],
                   "excel_errors": [[None, None], [None, None]]},
        "Singleton": {"shape": [1], "value": [False], "excel_errors": [None]},
        "RowTable": {"shape": [1, 2], "value": [[None, 2]], "excel_errors": [[None, None]]},
        "ColumnTable": {"shape": [2, 1], "value": [[3], [4]], "excel_errors": [[None], [None]]},
        "BadShape": {"shape": [2, 2], "value": [[1, 2], [3, 4]],
                     "excel_errors": [[None, None], [None, None]]},
    }

    results, mismatches, compared = _compare_named_targets(
        set(specs), model, native, specs, abs_tol=1e-9, rel_tol=0.0)

    assert compared == len(specs)
    assert {name for name, record in results.items() if record["matched"]} == {
        "Scalar", "Vector", "Matrix", "Singleton", "RowTable", "ColumnTable",
    }
    assert results["Vector"]["excel"] == [1.0, {"excel_error": "#N/A"}]
    assert [item["kind"] for item in mismatches] == ["target_shape"]
    assert _matches([[1.0, 2.0000000001], [3.0, 4.0]], [[1, 2], [3, 4]], 1e-9, 0)
    assert not _matches([[1.0, 2.1]], [[1.0], [2.1]], 0.5, 0)
    assert not _matches([True], [1], 1.0, 0.0)
    assert _matches([None], [None], 0.0, 0.0)
    assert not _matches({"excel_error": "#N/A"}, "#N/A", 0, 0)
    assert _matches({"excel_error": "#N/A"}, {"excel_error": "#N/A"}, 0, 0)
    assert not _matches("", None, 0, 0)
    assert not _matches(0, False, 0, 0)
    error_target, error_mismatches, _ = _compare_named_targets(
        {"Error"}, {"Error": {"excel_error": "#N/A"}},
        {"Error": {"value": None, "excel_error": "#N/A"}}, {"Error": {"shape": []}}, 0, 0)
    assert error_target["Error"]["matched"] and not error_mismatches
    string_target, string_mismatches, _ = _compare_named_targets(
        {"Error"}, {"Error": "#N/A"},
        {"Error": {"value": None, "excel_error": "#N/A"}}, {"Error": {"shape": []}}, 0, 0)
    assert not string_target["Error"]["matched"] and string_mismatches
    assert _value_has_shape([[3], [4]], [2, 1])
    assert not _value_has_shape([[3, 4]], [2, 1])


def test_step5_reads_target_shapes_only_from_the_stage3_pair_bound_by_stage4(tmp_path: Path) -> None:
    root = tmp_path / "workflow"
    source = root / "source.xlsx"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"synthetic source")
    create_workflow(root, {"workbook_sha256": hash_file(source), "workbook_path": str(source),
                           "run_id": "synthetic-run"})
    stage3 = append_stage_artifact(
        root, 3, "analysis_design.json",
        {"schema_version": "step3.analysis_design.v1", "design": {
            "targets": [{"selector": "Vector", "result_order": 0, "shape": [2], "result_kind": "vector"},
                        {"selector": "Scalar", "result_order": 1, "shape": [], "result_kind": "scalar"}],
        }},
        "Synthetic design.",
    )
    stage4 = append_stage_artifact(
        root, 4, "generation_report.json", {"schema_version": "step4.generation_report.v1"},
        "Synthetic generation.", input_stages={3: stage3["artifact"]["json_sha256"]},
    )
    _root, manifest = load_workflow(root)

    design = _bound_stage3_design(root, manifest, stage4)

    assert _target_shapes(design) == {"Vector": [2], "Scalar": []}


def test_reconciliation_target_names_include_resolved_validation_plan_names(tmp_path: Path) -> None:
    trace_path = tmp_path / "trace.json"
    trace_path.write_text(json.dumps({"source_sha256": "source", "cells": [],
                                      "names": [{"name": "CheckNamed"}]}), encoding="utf-8")
    design = {"targets": [{"selector": "Main!H2"}, {"selector": "GP"}],
              "validation_plan": [{"compare": ["checknamed", "MissingName", "Main!A1:B2"]}]}
    report = {"target_names": ["checknamed", "GP", "Main!H2"], "source_sha256": "source",
              "active_trace": {"path": str(trace_path), "sha256": hash_file(trace_path)}}
    expected, _specs = step5_workflow._reconciliation_targets(report, design)
    assert expected == {"GP", "Main!H2", "checknamed"}
    report["target_names"].append("Unexpected")
    with pytest.raises(ValueError, match=r"unexpected: \['Unexpected'\]"):
        step5_workflow._reconciliation_targets(report, design)


def test_step5_capture_passes_bound_design_shapes_to_native_oracle(tmp_path: Path, monkeypatch) -> None:
    root = tmp_path / "workflow"
    source = root / "source.xlsx"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"synthetic source")
    create_workflow(root, {"workbook_sha256": hash_file(source), "workbook_path": str(source),
                           "run_id": "synthetic-run"})
    stage3 = append_stage_artifact(
        root, 3, "analysis_design.json",
        {"schema_version": "step3.analysis_design.v1", "design": {
            "targets": [{"selector": "Vector", "result_order": 0, "shape": [2]}],
        }},
        "Synthetic design.",
    )
    stage4 = append_stage_artifact(
        root, 4, "generation_report.json", {"schema_version": "step4.generation_report.v1"},
        "Synthetic generation.", input_stages={3: stage3["artifact"]["json_sha256"]},
    )
    _root, manifest = load_workflow(root)
    captured = {}

    def fake_capture(_source, output_dir, *, targets, ranges, target_shapes):
        captured.update(targets=targets, ranges=ranges, target_shapes=target_shapes)
        output_dir.mkdir(parents=True, exist_ok=True)
        (output_dir / "excel_oracle.json").write_text(json.dumps({"status": "pass"}), encoding="utf-8")
        return {"status": "pass", "tool": "step5.oracle"}

    report = {"target_names": ["Vector"], "oracle_ranges": [
        "Sheet1!$B$2:B30001", "'SHEET1'!b2:$B$30001", "Sheet1!A1", "sheet1!$A$1:A1",
        "Sheet1!B2:B2", "Sheet2!A1",
    ]}
    monkeypatch.setattr(step5_workflow, "_stage4", lambda _root: (
        manifest, stage4, report, root / "stage4" / "bundle"))
    monkeypatch.setattr(step5_workflow, "capture_excel_oracle", fake_capture)

    result = step5_workflow.capture_oracle(root)

    assert result["status"] == "pass", result
    assert captured == {"targets": ["Vector"], "target_shapes": {"Vector": [2]}, "ranges": [
        "Sheet1!$B$2:B30001", "Sheet1!A1", "Sheet1!B2:B2", "Sheet2!A1",
    ]}


def _canonical_hash(value: object) -> str:
    return hashlib.sha256((json.dumps(value, sort_keys=True, ensure_ascii=False, separators=(",", ":")) + "\n")
                           .encode("utf-8")).hexdigest()


@pytest.mark.parametrize("explicit_ranges", [None, ["Explicit!C5"]])
def test_capture_exact_case_uses_its_formulas_and_shared_external_ranges(
    tmp_path: Path, monkeypatch, explicit_ranges,
) -> None:
    root = tmp_path / "workflow"
    source = {"workbook_sha256": "source", "workbook_path": str(tmp_path / "source.xlsx")}
    create_native_workflow(root, source)
    bundle = root / "stage4" / "bundle"
    bundle.mkdir(parents=True)
    contract = {"support_domain": {"status": "exact_cases"}, "mutable": {
        "X": {"bindings": [{"address": "Inputs!A1"}]},
    }}
    (bundle / "input_layout.json").write_text(json.dumps({"variable_contract": contract}), encoding="utf-8")
    (bundle / "model_manifest.json").write_text(json.dumps({
        "external_input_ranges": ["Rates!B2:B30"], "external_age_axis": {"source_range": "Rates!A2:A30"},
    }), encoding="utf-8")
    validation_dir = root / "stage5" / "execution"
    validation_dir.mkdir(parents=True)
    result, request, validation = (validation_dir / name for name in ("result.json", "input_request.json", "receipt.json"))
    digest = "a" * 64
    result.write_text(json.dumps({"input_sha256": digest, "raw_inputs": {"Inputs!A1": 3}, "external_inputs": {}}),
                      encoding="utf-8")
    request.write_text('{"external_data": {}}', encoding="utf-8")
    validation.write_text(json.dumps({"status": "pass", "execution_mode": "variable_input",
        "stage4_artifact_sha256": "generation", "result_path": str(result), "result_sha256": hash_file(result),
        "input_sha256": digest, "request_sha256": hash_file(request),
    }), encoding="utf-8")
    targets = ["GP", "NP", "PV", "Reserve"]
    report = {"target_names": targets, "oracle_ranges": ["Baseline!A1:A30000"]}
    trace = {"cells": [
        {"role": "calculated_formula", "address": "Variant!A1"},
        {"role": "calculated_array_formula", "address": "Variant!A30000"},
    ]}
    monkeypatch.setattr(step5_workflow, "_stage4", lambda _: (
        {"source": source}, {"artifact": {"json_sha256": "generation"}}, report, bundle))
    monkeypatch.setattr(step5_workflow, "_current_exact_case", lambda *_: ("case", {}, {}, trace))
    monkeypatch.setattr(step5_workflow, "validate_same_request_external_data", lambda *_: {})

    def fake_capture(_source, output_dir, **kwargs):
        assert kwargs["targets"] == targets
        assert kwargs["input_overrides"] == [{"address": "Inputs!A1", "value": 3}]
        assert kwargs["ranges"] == (explicit_ranges or ["Variant!A1:A30000", "Rates!B2:B30", "Rates!A2:A30"])
        (output_dir / "excel_oracle.json").write_text("{}", encoding="utf-8")
        return {"status": "pass"}

    monkeypatch.setattr(step5_workflow, "capture_excel_oracle", fake_capture)
    captured = step5_workflow.capture_oracle(root, ranges=explicit_ranges, validation_path=validation)
    assert captured["status"] == "pass", captured


def test_stage5_compares_every_active_formula_across_ranges_and_preserves_errors() -> None:
    oracle = {"ranges": {
        "Premium!C1:D2": {
            "qualified_address": "Premium!C1:D2",
            "values": [[2.5, None], [None, None]],
            "formulas": [["=1+1.5", ""], ["", "=#N/A"]],
            "excel_errors": [[None, None], [None, "#N/A"]],
        },
        "Main!F34:F34": {
            "qualified_address": "Main!F34",
            "values": [[7]], "formulas": [["=3+4"]], "excel_errors": [[None]],
        },
    }}
    native, ranges = _oracle_range_cells(oracle)
    assert ranges == ["Main!F34", "Premium!C1:D2"]
    addresses = ["Premium!C1", "Premium!D2", "Main!F34"]
    model = {"premium!C1": 2.5000000000001, "premium!D2": {"excel_error": "#N/A"}, "main!F34": 7}
    expected_formulas = {"premium!C1": "=1+1.5", "premium!D2": "=#N/A",
                         "main!F34": "=SUM(3,\n 4)"}
    native["main!F34"]["formula"] = "=SUM(3,4)"

    compared, identity_matches, max_abs, matched_addresses, mismatches = _compare_active_formula_members(
        addresses, native, model, expected_formulas, 1e-12, 1e-12)
    assert compared == 3
    assert identity_matches == 3
    assert max_abs is not None and 0 < max_abs < 1e-12
    assert matched_addresses == {"premium!C1", "premium!D2", "main!F34"}
    assert mismatches == []

    changed_formula = dict(native)
    changed_formula["main!F34"] = {**native["main!F34"], "formula": "=SUM(2,5)"}
    compared, identity_matches, _max_abs, _matched, mismatches = _compare_active_formula_members(
        addresses, changed_formula, model, expected_formulas, 1e-12, 1e-12)
    assert compared == 3
    assert identity_matches == 2
    assert any(item["kind"] == "active_formula_identity" and item["address"] == "Main!F34"
               for item in mismatches)
    assert not any(item["kind"] == "formula_value" and item["address"] == "Main!F34"
                   for item in mismatches)

    missing_formula = dict(native)
    missing_formula["main!F34"] = {**native["main!F34"], "formula": ""}
    compared, identity_matches, _max_abs, _matched, mismatches = _compare_active_formula_members(
        addresses, missing_formula, model, expected_formulas, 1e-12, 1e-12)
    assert compared == 3
    assert identity_matches == 2
    assert any(item["kind"] == "active_formula_identity" and item["address"] == "Main!F34"
               for item in mismatches)

    compared, _identity_matches, _max_abs, _matched_addresses, mismatches = _compare_active_formula_members(
        addresses, native, {"premium!C1": 2.5}, expected_formulas, 1e-12, 1e-12)
    assert compared == 1
    assert [item["kind"] for item in mismatches] == [
        "active_formula_missing_from_model", "active_formula_missing_from_model"]


def test_step5_oracle_requires_completed_native_calculation_state() -> None:
    oracle = {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
              "engine": "Microsoft Excel", "source_sha256": "source", "source_copy_sha256": "source",
              "stage4_artifact_sha256": "stage4", "macros_executed": False, "input_overrides": [],
              "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
              "primary_inputs": {address: {"value": 1} for address in
                                 ("C3", "C4", "C6", "C7", "C8", "J48", "O26")}}
    _preflight_oracle({**oracle, "calculation_state": 0}, "source", "stage4")
    varied = {**oracle, "calculation_state": 0, "primary_inputs": {},
              "input_overrides": [{"qualified_address": "Main!C3", "value": 7}],
              "applied_inputs": {"Main!C3": {"value": 7}},
              "input_sha256": "a" * 64, "scenario_id": "a" * 64}
    _preflight_oracle(varied, "source", "stage4", "a" * 64)
    try:
        _preflight_oracle(varied, "source", "stage4", "b" * 64)
    except ValueError as exc:
        assert "exact input" in str(exc)
    else:
        raise AssertionError("oracle for input A must not serve input B")
    for state in (None, 1, 2):
        try:
            _preflight_oracle({**oracle, "calculation_state": state}, "source", "stage4")
        except ValueError as exc:
            assert "calculation must be complete" in str(exc)
        else:
            raise AssertionError(f"native calculation state {state!r} must block reconciliation")


def test_stage5_active_member_set_comes_from_the_bound_trace(tmp_path: Path) -> None:
    trace_path = tmp_path / "active_trace.json"
    trace = {"source_sha256": "source-hash", "cells": [
        {"address": "Premium!J1", "role": "calculated_formula", "formula": "=1+1"},
        {"address": "CI_MaleChoosen!F9", "role": "calculated_array_formula", "formula": "=A1+1"},
        {"address": "Main!C3", "role": "source_value"},
    ]}
    trace_path.write_text(json.dumps(trace), encoding="utf-8")
    report = {"source_sha256": "source-hash",
              "active_trace": {"path": str(trace_path), "sha256": hash_file(trace_path)}}
    manifest = {"active_formula_addresses": ["Premium!J1", "CI_MaleChoosen!F9"]}

    assert _active_formula_addresses(report, manifest) == ["Premium!J1", "CI_MaleChoosen!F9"]
    stale = {**manifest, "active_formula_addresses": ["Premium!J1"]}
    try:
        _active_formula_addresses(report, stale)
    except ValueError as exc:
        assert "differ from the bound trace" in str(exc)
    else:
        raise AssertionError("a manifest that omits an active array follower must be rejected")


def test_legacy_formula_addresses_are_bound_to_formula_mode_source(tmp_path: Path) -> None:
    source_path = tmp_path / "legacy_source.xlsx"
    workbook = Workbook()
    workbook.active.title = "Main"
    workbook.active["A1"] = "=1+1"
    workbook.save(source_path)
    workbook.close()
    source_hash = hash_file(source_path)
    addresses, formulas = _active_formula_details(
        {}, {"active_formula_addresses": ["Main!A1"]}, source_path, source_hash)
    assert addresses == ["Main!A1"]
    assert formulas == {"main!A1": "=1+1"}

    try:
        _active_formula_details({}, {"active_formula_addresses": ["Main!A1"]}, source_path, "stale")
    except ValueError as exc:
        assert "differs from the bound workbook" in str(exc)
    else:
        raise AssertionError("a legacy formula address set must not detach from its source workbook")


def test_overlapping_native_ranges_must_agree_on_values_and_errors() -> None:
    base = {"qualified_address": "Premium!C1", "values": [[None]],
            "formulas": [["=#N/A"]], "excel_errors": [["#N/A"]]}
    oracle = {"ranges": {"Premium!C1": base, "Premium!C1:C1": dict(base)}}
    cells, _ranges = _oracle_range_cells(oracle)
    assert cells["premium!C1"]["value"] == {"excel_error": "#N/A"}

    conflicting = {"ranges": {"Premium!C1": base,
                               "Premium!C1:C1": {**base, "excel_errors": [[None]]}}}
    try:
        _oracle_range_cells(conflicting)
    except ValueError as exc:
        assert "overlapping native oracle ranges disagree" in str(exc)
    else:
        raise AssertionError("overlapping native ranges with different error semantics must be rejected")


def test_stage5_compares_producer_shaped_external_cuts_and_literal_native_axis(tmp_path: Path) -> None:
    bundle = tmp_path / "bundle"
    bundle.mkdir()
    values = {"external.rate": [0.1, 0.2]}
    age_values = [0, 1]
    formulas = ["=A1*0+0.1", "=A2*0+0.2"]
    source_path = tmp_path / "source.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Rates"
    worksheet["A1"], worksheet["A2"] = age_values
    worksheet["B1"], worksheet["B2"] = formulas
    workbook.save(source_path)
    workbook.close()
    source_hash = hash_file(source_path)
    # This matches the Step 4 producer: source identity is bound at payload level;
    # each cut member carries its own exact formula text and formula hash.
    members = [{"address": f"Rates!B{row}", "boundary_variable_id": "external.rate",
                "formula": formula,
                "formula_sha256": hashlib.sha256(formula.encode("utf-8")).hexdigest()}
               for row, formula in zip((1, 2), formulas)]
    values_hash, age_hash = _canonical_hash(values), _canonical_hash(age_values)
    external_payload = {
        "schema_version": "step4.external_values.v1", "source_sha256": source_hash,
        "capture_sha256": "capture-hash", "values_sha256": values_hash, "values": values,
        "boundaries": [{"boundary_variable_id": "external.rate", "source_range": "Rates!B1:B2",
                        "shape": [2]}],
        "formula_cut_members": members, "formula_cut_member_count": 2,
        "formula_cut_formula_set_sha256": "cut-set-hash",
        # The native producer does not duplicate the generated metadata-group binding.
        "age_axis": {"source_range": "Rates!A1:A2", "values": age_values, "value_sha256": age_hash},
    }
    (bundle / "external_values.json").write_text(json.dumps(external_payload), encoding="utf-8")
    (bundle / "input_layout.json").write_text(json.dumps({
        "external_bindings": [{"variable_id": "external.rate"}],
        "external_capture": {"age_axis": {"source_range": "Rates!A1:A2", "metadata_group": "axis.age"}},
    }), encoding="utf-8")
    (bundle / "adapter_metadata.json").write_text(json.dumps({"groups": {
        "axis.age": {"addresses": ["rates!A1", "rates!A2"], "values": age_values},
    }}), encoding="utf-8")
    manifest = {
        "source_sha256": source_hash, "external_bindings": [{"variable_id": "external.rate"}],
        "external_input_addresses": ["rates!B1", "rates!B2"], "external_input_count": 2,
        "external_capture_sha256": "capture-hash", "external_values_sha256": values_hash,
        "external_formula_cut_formula_set_sha256": "cut-set-hash",
        "external_formula_cut_member_count": 2, "external_age_axis_sha256": age_hash,
        "external_age_axis": {"source_range": "Rates!A1:A2", "values_sha256": age_hash,
                              "metadata_group": "axis.age"},
    }
    native = {
        # Excel COM returns literal constants through Range.Formula, e.g. "0"/"1".
        "rates!A1": {"address": "Rates!A1", "value": 0, "formula": "0"},
        "rates!A2": {"address": "Rates!A2", "value": 1, "formula": "1"},
        "rates!B1": {"address": "Rates!B1", "value": 0.1, "formula": formulas[0]},
        "rates!B2": {"address": "Rates!B2", "value": 0.2, "formula": formulas[1]},
    }
    model = {"external_inputs": values, "external_age_axis": age_values}
    metrics, mismatches = _compare_external_boundary(
        manifest, bundle, model, native, 1e-12, 1e-12, source_path)
    assert metrics == {"external_input_coordinates": 2, "external_age_axis_keys": 2,
                       "external_formula_cut_members": 2}
    assert mismatches == []

    rate_manifest = {**manifest, "external_source_mode": "rate_file"}
    layout_path = bundle / "input_layout.json"
    layout_record = json.loads(layout_path.read_text(encoding="utf-8"))
    rate_layout = {**layout_record, "external_capture": {
        **layout_record["external_capture"], "source_mode": "rate_file"}}
    layout_path.write_text(json.dumps(rate_layout), encoding="utf-8")
    substitutions = step5_workflow._bound_rate_overrides(bundle, rate_manifest)
    assert substitutions == [
        {"address": f"Rates!B{row}", "source_formula": formula, "value": supplied}
        for row, formula, supplied in zip((1, 2), formulas, values["external.rate"])
    ]
    replaced_native = {**native, "rates!B1": {**native["rates!B1"], "formula": "0.1"},
                       "rates!B2": {**native["rates!B2"], "formula": "0.2"}}
    readback = {f"rates!B{row}": {"original_formula": formula}
                for row, formula in zip((1, 2), formulas)}
    metrics, mismatches = _compare_external_boundary(
        rate_manifest, bundle, model, replaced_native, 1e-12, 1e-12, source_path, rate_readback=readback)
    assert metrics == {"external_input_coordinates": 2, "external_age_axis_keys": 2,
                       "external_formula_cut_members": 2}
    assert mismatches == []
    replaced_native["rates!B2"]["formula"] = formulas[1]
    _metrics, mismatches = _compare_external_boundary(
        rate_manifest, bundle, model, replaced_native, 1e-12, 1e-12, source_path, rate_readback=readback)
    assert any(item["kind"] == "external_rate_readback" for item in mismatches)
    layout_path.write_text(json.dumps({**rate_layout, "variable_contract": {"external_source_mode": "rate_file"}}),
                           encoding="utf-8")
    varied = {"external.rate": [0.11, 0.22]}
    substitutions = step5_workflow._bound_rate_overrides(bundle, rate_manifest, varied)
    assert [item["value"] for item in substitutions] == varied["external.rate"]
    varied_native = dict(native)
    varied_model = {**model, "external_inputs": varied}
    oracle = {"rate_overrides": [], "rate_readback": {}}
    for item in substitutions:
        address = item["address"]
        oracle["rate_overrides"].append({**item, "qualified_address": address})
        oracle["rate_readback"][address] = {"value": item["value"], "has_formula": False,
                                             "original_formula": item["source_formula"]}
        varied_native[address.replace("Rates!", "rates!")] = {
            "address": address, "formula": str(item["value"]), "value": item["value"]}
    varied_check = step5_workflow._check_direct_rates(bundle, rate_manifest, oracle, varied_model, True)
    _, mismatches = _compare_external_boundary(rate_manifest, bundle, varied_model, varied_native,
                                                1e-12, 1e-12, source_path, True, rate_readback=varied_check)
    assert not mismatches
    with pytest.raises(ValueError, match="native rate override or readback mismatch"):
        step5_workflow._check_direct_rates(bundle, rate_manifest, oracle, model, True)
    layout_path.write_text(json.dumps(layout_record), encoding="utf-8")

    wrong_source_manifest = {**manifest, "source_sha256": "b" * 64}
    _metrics, mismatches = _compare_external_boundary(
        wrong_source_manifest, bundle, model, native, 1e-12, 1e-12, source_path)
    assert any(item["kind"] == "external_boundary_binding" for item in mismatches)

    wrong_layout = json.loads(json.dumps(layout_record))
    wrong_layout["external_capture"]["age_axis"]["metadata_group"] = "axis.wrong"
    layout_path.write_text(json.dumps(wrong_layout), encoding="utf-8")
    _metrics, mismatches = _compare_external_boundary(
        manifest, bundle, model, native, 1e-12, 1e-12, source_path)
    assert any(item["kind"] == "external_age_axis_binding" for item in mismatches)
    layout_path.write_text(json.dumps(layout_record), encoding="utf-8")

    metadata_path = bundle / "adapter_metadata.json"
    metadata_record = json.loads(metadata_path.read_text(encoding="utf-8"))
    metadata_record["groups"]["axis.age"]["addresses"].reverse()
    metadata_path.write_text(json.dumps(metadata_record), encoding="utf-8")
    _metrics, mismatches = _compare_external_boundary(
        manifest, bundle, model, native, 1e-12, 1e-12, source_path)
    assert any(item["kind"] == "external_age_axis_bundle_value" for item in mismatches)
    metadata_record["groups"]["axis.age"]["addresses"].reverse()
    metadata_path.write_text(json.dumps(metadata_record), encoding="utf-8")

    changed_native = dict(native)
    changed_native["rates!B2"] = {**native["rates!B2"], "formula": "=A2/200"}
    metrics, mismatches = _compare_external_boundary(
        manifest, bundle, model, changed_native, 1e-12, 1e-12, source_path)
    assert any(item["kind"] == "external_formula_cut_changed" for item in mismatches)

    # A value in the source range that is actually a formula remains invalid, even
    # when Excel's calculated value matches the captured age key.
    formula_source_path = tmp_path / "formula_source.xlsx"
    formula_workbook = Workbook()
    formula_sheet = formula_workbook.active
    formula_sheet.title = "Rates"
    formula_sheet["A1"], formula_sheet["A2"] = 0, "=1"
    formula_sheet["B1"], formula_sheet["B2"] = formulas
    formula_workbook.save(formula_source_path)
    formula_workbook.close()
    changed_source_hash = hash_file(formula_source_path)
    external_payload["source_sha256"] = changed_source_hash
    (bundle / "external_values.json").write_text(
        json.dumps(external_payload), encoding="utf-8")
    manifest["source_sha256"] = changed_source_hash
    changed_native["rates!A2"] = {**native["rates!A2"], "formula": "=1"}
    _metrics, mismatches = _compare_external_boundary(
        manifest, bundle, model, changed_native, 1e-12, 1e-12, formula_source_path)
    assert any(item["kind"] == "external_age_axis_source_formula" for item in mismatches)


def test_step5_report_states_all_member_coverage_and_delegated_reviewer_pair() -> None:
    payload = {"status": "ready_for_review", "source_sha256": "source", "stage4_artifact_sha256": "stage4",
               "oracle": {"engine": "Microsoft Excel", "source_copy_sha256": "source",
                          "macros_executed": False, "input_overrides": []},
               "compared": {"primary_inputs": 7, "named_targets": 4, "required_targets": 4,
                            "active_formula_members": 23098, "required_active_formula_members": 23098,
                            "active_formula_identity_matches": 23098,
                            "required_active_formula_identities": 23098,
                            "active_formula_max_abs_difference": 2.22e-16,
                            "active_premium_formula_cells": 7767},
               "tolerances": {"absolute": 1e-12, "relative": 1e-12},
               "mismatch_count": 0, "mismatch_examples": [], "target_results": {},
               "path_coverage": {"implemented_path_ids": [], "numerical_path_ids": [],
                                 "runtime_verified_path_ids": [], "condition_only_path_ids": [],
                                 "runtime_evidence": [], "condition_evidence": []},
               "review_policy": {"required_reviewer_pair": ["agent", "typesafe"],
                                 "delegation": {"stages": [3, 4, 5, 6],
                                                "requested_model": "jev-latest",
                                                "authorization_sha256": "auth-sha"}}}

    markdown = _reconciliation_markdown(payload)
    assert markdown.startswith("# Validation and Reconciliation\n") and "### Original reconciliation details" in markdown
    assert "Active source formula members compared: 23098 / 23098" in markdown
    assert "Active source formula identities matched: 23098 / 23098" in markdown
    assert "Maximum absolute difference across numeric active formula values: 2.22e-16" in markdown
    assert "Agent and delegated TypeSafe confirmation are pending." in markdown
    assert "Agent and human confirmation are pending." not in markdown
    assert "TypeSafe delegation: stages [3, 4, 5, 6]" in markdown


def test_step5_reader_front_orders_requested_result_before_diagnostics_and_shows_tolerances() -> None:
    from excel_to_act.steps.step5.workflow import _reconciliation_markdown

    payload = {
        "status": "ready_for_review",
        "source_sha256": "source-hash",
        "stage4_artifact_sha256": "stage4-hash",
        "oracle": {"engine": "Fixture", "source_copy_sha256": "source-hash",
                   "macros_executed": False, "input_overrides": []},
        "compared": {"primary_inputs": 7, "named_targets": 2, "required_targets": 2,
                      "active_formula_members": 4, "required_active_formula_members": 4,
                      "active_formula_identity_matches": 4, "required_active_formula_identities": 4,
                      "active_formula_max_abs_difference": 0.0, "active_premium_formula_cells": 4,
                      "external_input_coordinates": 0, "required_external_input_coordinates": 0,
                      "external_formula_cut_members": 0, "required_external_formula_cut_members": 0},
        "mismatch_count": 0,
        "mismatch_examples": [],
        "tolerances": {"absolute": 1e-12, "relative": 2e-12},
        "target_results": {
            "PVFB": {"model": 14.7, "excel": 14.7, "matched": True},
            "GP": {"model": 2.7, "excel": 2.8, "matched": False},
        },
        "path_coverage": {"numerical_path_ids": [], "runtime_verified_path_ids": [],
                          "condition_only_path_ids": [], "condition_evidence": [],
                          "runtime_evidence": []},
        "review_policy": {"required_reviewer_pair": ["agent", "human"]},
    }
    design = {"targets": [{"selector": "GP", "result_order": 0,
                            "diagnostic_intermediates": ["PVFB"]}]}

    front = _reconciliation_markdown(payload, design=design).split("## Detailed comparison evidence", 1)[0]

    assert "| GP | Requested target | Not recorded | Not recorded | Not recorded | Not recorded | 2.7 | 2.8 | False |" in front
    assert "| PVFB | Diagnostic | Not recorded | Not recorded | Not recorded | Not recorded | 14.7 | 14.7 | True |" in front
    assert front.index("| GP | Requested target") < front.index("| PVFB | Diagnostic")
    assert "absolute=1e-12, relative=2e-12" in front
    assert "explicit user authorization for this native production run and Stage 5" in _reconciliation_markdown(payload)



def test_step5_reader_shows_declared_shapes_ordered_array_values_and_unknowns_without_mutation() -> None:
    import copy

    payload = {
        "status": "ready_for_review", "source_sha256": "source-fixture",
        "stage4_artifact_sha256": "stage4-fixture", "mismatch_count": None,
        "oracle": {"engine": "fixture", "source_copy_sha256": "copy-fixture",
                   "macros_executed": False, "input_overrides": []},
        "compared": {"primary_inputs": 0, "named_targets": 3, "required_targets": 3,
                     "active_formula_members": 0, "required_active_formula_members": 0,
                     "active_formula_identity_matches": False, "required_active_formula_identities": None,
                     "active_formula_max_abs_difference": None, "active_premium_formula_cells": 0,
                     "external_input_coordinates": 0, "required_external_input_coordinates": 0,
                     "external_formula_cut_members": 0, "required_external_formula_cut_members": 0,
                     "external_age_axis_keys": 0, "required_external_age_axis_keys": 0},
        "tolerances": {"absolute": None, "relative": 0}, "mismatch_examples": [],
        "target_results": {
            "Diagnostic": {"model": [5, 6], "excel": [5, 6], "matched": True},
            "Matrix": {"model": [[1, 2], [3, 4]], "excel": [[1, 2], [3, 0]], "matched": False},
            "Scalar": {"model": False, "excel": False, "matched": None},
            "Vector": {"model": [0, False, None], "excel": [0, False, 8], "matched": True},
        },
        "path_coverage": {"numerical_path_ids": [], "runtime_verified_path_ids": [],
                          "condition_only_path_ids": [], "condition_evidence": []},
        "review_policy": {"required_reviewer_pair": ["agent", "human"]},
    }
    original = copy.deepcopy(payload)
    design = {
        "targets": [
            {"selector": "Scalar", "result_order": 2, "shape": [], "result_kind": None, "units": None},
            {"selector": "Vector", "result_order": 0, "shape": [3], "result_kind": "vector", "units": "USD",
             "axes": [{"name": "duration", "role": "projection", "keys": ["None", 0, False]}]},
            {"selector": "Matrix", "result_order": 1, "shape": [2, 2], "result_kind": "table", "units": "count",
             "axes": []},
            {"selector": "Other", "result_order": 3, "shape": None, "diagnostic_intermediates": ["Diagnostic"]},
        ],
        "open_questions": [
            {"question_id": "Q_CAPTURE", "question": "A capture was required before execution.",
             "answer": "Capture is recorded in the current run.", "status": "captured", "disposition": "execution prerequisite"},
            {"question_id": "Q_MEANING", "question": "What does the selected axis mean?",
             "answer": None, "status": None, "disposition": None},
        ],
    }
    front = _reconciliation_markdown(payload, design=design, machine_link="validation.json").split(
        "## Detailed comparison evidence", 1)[0]

    assert front.index("| Vector | Requested target") < front.index("| Matrix | Requested target") < front.index("| Scalar | Requested target")
    assert front.index("| Scalar | Requested target") < front.index("| Diagnostic | Diagnostic")
    assert "| Vector | Requested target | vector | [3] | USD |" in front
    assert "keys: position [0] = None" in front and "position [2] = False" in front
    assert "position [0] = 0" in front and "position [2] = Not recorded" in front
    assert "position [2] = 8" in front and "| True |" in front
    assert "| Scalar | Requested target | Not recorded | [] | Not recorded | Not recorded | False | False | Not recorded |" in front
    assert "position [0, 0] = 1" in front and "position [1, 1] = 4" in front
    assert "position [1, 0] = 3" in front and "position [1, 1] = 0" in front
    assert "Mismatch count: Not recorded" in front
    assert "Primary inputs matched: 0 / Not recorded" in front and "absolute=Not recorded, relative=0" in front
    assert "Recorded answer: Capture is recorded in the current run." in front
    assert "execution prerequisite" in front and "**Q_MEANING**" in front
    assert "status: Not recorded; disposition: Not recorded" in front
    assert "Position labels do not imply a quarter, year, or other business-axis origin" in front
    assert "[validation_report.json](<validation.json>)" in front
    assert "[[1, 2], [3, 4]]" not in front and "[0, False, None]" not in front
    assert payload == original

def test_step5_accepts_modular_runtime_but_keeps_legacy_runtime_contract(tmp_path: Path) -> None:
    bundle = tmp_path / "bundle"
    bundle.mkdir()
    (bundle / "model.py").write_text("def main(): pass\n", encoding="utf-8")
    (bundle / "source_values.json").write_text("{}\n", encoding="utf-8")
    (bundle / "modular_runtime.py").write_text("VALUE = 1\n", encoding="utf-8")
    (bundle / "input_layout.json").write_text('{"external_bindings": []}\n', encoding="utf-8")
    (bundle / "input_adapter.py").write_text(
        "import hashlib\n"
        "def content_hash(payload):\n"
        "    return hashlib.sha256(payload).hexdigest()\n",
        encoding="utf-8",
    )
    modular_files = {path.name: hash_file(path) for path in bundle.iterdir()}
    modular_manifest = {
        "schema_version": "step4.modular_model.v1", "execution_kind": "modular",
        "files": modular_files, "raw_input_addresses": [], "formula_addresses": [],
        "formula_cache_inputs": False,
    }
    assert _verify_python(bundle, modular_manifest) == []

    legacy_manifest = {**modular_manifest, "schema_version": "step4.generated_model.v1",
                       "execution_kind": "legacy"}
    assert "generated bundle is missing runtime.py" in _verify_python(bundle, legacy_manifest)


def test_step5_reuses_only_matching_successful_source_checks(tmp_path: Path, monkeypatch) -> None:
    model = tmp_path / "model.py"
    runtime = tmp_path / "runtime.py"
    values = tmp_path / "source_values.json"
    model.write_text("import math\n", encoding="utf-8")
    runtime.touch()
    values.write_text("{}", encoding="utf-8")
    files = {path.name: hash_file(path) for path in (model, runtime, values)}
    manifest = {"files": files, "formula_cache_inputs": False}
    checks = set()
    assert _verify_python(tmp_path, manifest, checks) == []
    assert len(checks) == 2
    with monkeypatch.context() as context:
        def unexpected_parse(*args, **kwargs):
            pytest.fail("unchanged source was parsed again")

        context.setattr(step5_workflow.ast, "parse", unexpected_parse)
        assert _verify_python(tmp_path, manifest, checks) == []

    model.write_text("import local_helper\n", encoding="utf-8")
    assert _verify_python(tmp_path, manifest, checks) == ["generated bundle file changed or is missing: model.py"]
    files[model.name] = hash_file(model)
    for _ in range(2):
        assert _verify_python(tmp_path, manifest, checks) == ["model.py imports unsupported module local_helper"]
        assert len(checks) == 2

    helper = tmp_path / "local_helper.py"
    helper.touch()
    files[helper.name] = hash_file(helper)
    assert _verify_python(tmp_path, manifest, checks) == []
    files.pop(helper.name)
    assert _verify_python(tmp_path, manifest, checks) == ["model.py imports unsupported module local_helper"]

    files[helper.name] = hash_file(helper)
    values.write_text("[]", encoding="utf-8")
    files[values.name] = hash_file(values)
    assert _verify_python(tmp_path, manifest, checks) == ["source_values.json is not an object"]


def test_step5_allows_only_generated_dynamic_variant_imports(tmp_path: Path) -> None:
    from excel_to_act.steps.step4.modular_bundle import _model_source

    contents = {"model.py": _model_source([], "scenario", "metadata"), "modular_runtime.py": "",
                "input_adapter.py": "", "pricing.py": "", "formula_families.py": "",
                "source_values.json": "{}", "formula_families_v0001.py": "", "pricing_v0001.py": "",
                "variant_v0001.json": "{}", "input_layout.json": json.dumps({
                    "variable_contract": {"verified_cases": [{"variant_id": "v0001"}]}})}
    files = {}
    for name, source in contents.items():
        (tmp_path / name).write_text(source, encoding="utf-8")
        files[name] = hash_file(tmp_path / name)
    manifest = {"schema_version": "step4.modular_model.v1", "files": files, "formula_cache_inputs": False}
    assert _verify_python(tmp_path, manifest) == []

    driver_sha = files.pop("pricing_v0001.py")
    assert any("invalid or incomplete formula variant" in failure for failure in _verify_python(tmp_path, manifest))
    files["pricing_v0001.py"] = driver_sha
    for source in ("import importlib\nimportlib.import_module('email')\n",
                   "from importlib import import_module\nimport_module('email')\n",
                   "__import__('email')\n"):
        model_path = tmp_path / "model.py"
        model_path.write_text(source, encoding="utf-8")
        files["model.py"] = hash_file(model_path)
        assert any("unsupported" in failure for failure in _verify_python(tmp_path, manifest))


def test_step5_validates_separate_external_ledger_and_disallows_overlap(tmp_path: Path) -> None:
    bundle = tmp_path / "external-bundle"
    bundle.mkdir()
    values = {"rates.external": [0.1, 0.2]}
    values_sha = _canonical_hash(values)
    layout = {
        "external_bindings": [{"variable_id": "rates.external", "source_range": "Rates!B1:B2",
                               "shape": [2], "addresses": ["rates!B1", "rates!B2"],
                               "indices": [[0], [1]]}],
        "external_capture": {"artifact_sha256": "artifact-sha", "capture_sha256": "capture-sha",
                             "values_sha256": values_sha},
    }
    external = {"schema_version": "step4.external_values.v1", "source_sha256": "source-sha",
                "capture_artifact_sha256": "artifact-sha", "capture_sha256": "capture-sha",
                "values_sha256": values_sha, "values": values}
    contents = {"model.py": "def main(): pass\n", "modular_runtime.py": "VALUE = 1\n",
                "source_values.json": "{}\n", "input_layout.json": json.dumps(layout),
                "external_values.json": json.dumps(external)}
    for name, content in contents.items():
        (bundle / name).write_text(content, encoding="utf-8")
    manifest = {
        "schema_version": "step4.modular_model.v1", "execution_kind": "modular",
        "source_sha256": "source-sha", "files": {name: hash_file(bundle / name) for name in contents},
        "raw_input_addresses": [], "formula_addresses": [],
        "external_input_addresses": ["Rates!B1", "Rates!B2"], "external_input_count": 2,
        "external_capture_artifact_sha256": "artifact-sha", "external_capture_sha256": "capture-sha",
        "external_values_sha256": values_sha, "formula_cache_inputs": False,
    }
    assert _verify_python(bundle, manifest) == []

    overlap = {**manifest, "formula_addresses": ["rates!B2"]}
    assert any("overlaps a raw or calculated formula address" in failure
               for failure in _verify_python(bundle, overlap))
    stale = {**manifest, "external_capture_artifact_sha256": "stale-artifact"}
    assert any("external_values.json is stale" in failure for failure in _verify_python(bundle, stale))


def test_first_divergence_uses_active_range_and_all_mismatches() -> None:
    cells = [
        {"address": "Rates!Z9", "formula": "=1+1"},
        {"address": "Rates!Z10", "formula": None},
        {"address": "Summary!A1", "formula": "=SUM(Rates!Z9:Z10)"},
        {"address": "Summary!A2", "formula": "=A1*2"},
    ]
    trace = {"cells": cells, "edges": [
        {"consumer": "Summary!A1", "prerequisite": "Rates!Z9:Z10", "relationship": "range_read"},
        {"consumer": "Summary!A2", "prerequisite": "Summary!A1", "relationship": "cell_reference"},
    ]}
    mismatches = [{"kind": "target_value", "target": f"Result{i}"} for i in range(51)]
    mismatches += [
        {"kind": "formula_value", "address": "Summary!A2", "model": 7, "excel": 9},
        {"kind": "formula_value", "address": "Summary!A1", "model": 3, "excel": 4},
        {"kind": "formula_value", "address": "Rates!Z9", "model": 2, "excel": 3},
    ]
    paths = [{"path_id": "result", **cells[-1], "source_formula": cells[-1]["formula"]}]
    native = {"rates!Z9": {"value": 3, "formula": "=1+1"}}
    diagnostic = step5_workflow._first_divergence(mismatches, trace, paths, {}, native)
    assert diagnostic["status"] == "located"
    assert diagnostic["address"] == "Rates!Z9"
    assert (diagnostic["model"], diagnostic["excel"]) == (2, 3)
    assert diagnostic["source_formula"] == diagnostic["excel_formula"] == "=1+1"
    assert diagnostic["affected_path_ids"] == ["result"]

    without_edges = step5_workflow._first_divergence(mismatches, {"cells": cells}, paths, {}, native)
    assert without_edges["status"] == "unresolved"
    assert without_edges["affected_path_ids"] == []
    target_only = step5_workflow._first_divergence(mismatches[:1], trace, paths, {}, native)
    assert target_only == {"status": "unresolved", "reason": "No mismatch has a source cell coordinate.",
                           "mismatch": mismatches[0]}


@pytest.mark.parametrize(("mode", "row", "expected"), [
    ("exact", 1, {"rates!A1", "rates!B1"}),
    ("exact", 2, {"rates!A1", "rates!A2", "rates!B2"}),
    ("exact", None, {"rates!A1", "rates!A2"}),
    ("approximate", 1, {"rates!A1", "rates!A2", "rates!B1"}),
    ("approximate", None, {"rates!A1", "rates!A2"}),
])
def test_lookup_is_linked_to_keys_and_the_selected_return_cell(
    mode: str, row: int | None, expected: set[str],
) -> None:
    cells = {f"rates!{address}": {} for address in ("A1", "A2", "B1", "B2")}
    cells["summary!A1"] = {}
    trace = {
        "edges": [{"consumer": "Summary!A1", "prerequisite": "Rates!A1:B2", "relationship": "lookup_table"}],
        "lookups": [{"formula_cell": "Summary!A1", "table_range": "Rates!A1:B2", "function": "VLOOKUP",
                     "return_column": 2, "match_mode": mode, "matched_row": row}],
    }
    graph = step5_workflow._active_dependency_graph(trace, cells)
    assert graph["summary!A1"] == expected


@pytest.mark.parametrize(("record", "expected_formula"), [
    ({"value": 2, "has_formula": True, "formula": "=1+1"}, "=1+1"),
    ({"value": "=literal", "has_formula": False, "formula": "=literal"}, None),
])
def test_first_divergence_uses_explicit_primary_input_formula_evidence(
    record: dict, expected_formula: str | None,
) -> None:
    key = "inputs!A1"
    oracle = {"primary_inputs": {key: record}}
    differences = [{"kind": "primary_input", **difference} for difference in
                   step5_workflow._compare_saved_primary_inputs(oracle, {key: 1}, legacy=False)]
    diagnostic = step5_workflow._first_divergence(differences, {}, [], {}, {key: record})
    assert diagnostic["excel_formula"] == expected_formula


@pytest.mark.parametrize(("formula", "key", "expected", "first", "dependencies"), [
    ("=VLOOKUP(1,rates!A1:B2,2,FALSE)", 1, 2, "Rates!B1", {"rates!A1", "rates!B1"}),
    ("=VLOOKUP(1,Rates!A1:B2,2,TRUE)", "=1/0", {"excel_error": "#DIV/0!"}, "Rates!A1",
     {"rates!A1", "rates!A2"}),
])
def test_first_divergence_uses_only_looked_up_cells(
    tmp_path: Path, formula: str, key: int | str, expected: int | dict[str, str], first: str,
    dependencies: set[str],
) -> None:
    workbook = Workbook()
    workbook.active.title = "Main"
    workbook["Main"]["A1"] = formula
    rates = workbook.create_sheet("Rates")
    for address, value in {"A1": key, "A2": 2, "B1": "=1+1", "B2": "=2+2"}.items():
        rates[address] = value
    source = tmp_path / "lookup.xlsx"
    workbook.save(source)
    workbook.close()
    evaluator = FormulaEvaluator(source)
    try:
        evaluator.evaluate_cell("Main", 1, 1)
        if evaluator.lookups and evaluator.lookups[0]["match_mode"] == "exact":
            assert "Rates!A2" not in evaluator.cells
            evaluator.evaluate_cell("Rates", 2, 1)
        trace = {"cells": list(evaluator.cells.values()), "edges": list(evaluator.edges.values()),
                 "lookups": evaluator.lookups}
        assert evaluator.cells["Main!A1"]["value"] == expected
        assert evaluator.cells[first]["value"] == expected
    finally:
        evaluator.close()

    cells = {step5_workflow._address_key(cell["address"]): cell for cell in trace["cells"]}
    graph = step5_workflow._active_dependency_graph(trace, cells)
    assert graph["main!A1"] == dependencies
    differences = [{"kind": "formula_value", "address": address, "model": 0, "excel": expected}
                   for address in ("Main!A1", first)]
    diagnostic = step5_workflow._first_divergence(differences, trace, [], {}, {})
    assert diagnostic["status"] == "located"
    assert diagnostic["address"] == first

    if trace["lookups"] and trace["lookups"][0]["match_mode"] == "exact":
        assert "rates!A2" in cells
        paths = [{"path_id": "lookup_result", "address": "Main!A1", "source_formula": formula}]
        assert step5_workflow._first_divergence(differences, trace, paths, {}, {})["affected_path_ids"] == [
            "lookup_result",
        ]
        later_key = [{"kind": "primary_input", "address": "Rates!A2", "model_source": 2, "excel": 3}]
        diagnostic = step5_workflow._first_divergence(later_key, trace, paths, {}, {})
        assert diagnostic["address"] == "Rates!A2"
        assert diagnostic["affected_path_ids"] == []


@pytest.mark.parametrize("formula", [
    "=SUM(C1:D2)+VLOOKUP(1,C1:D2,2,FALSE)",
    "=VLOOKUP(1,C1:D2,2,FALSE)+SUM(C1:D2)",
])
def test_first_divergence_keeps_full_range_read_when_same_range_is_used_for_lookup(
    tmp_path: Path, formula: str,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    for address, value in {"A1": formula, "C1": 1, "C2": 2, "D1": 10, "D2": "=Z1+1", "Z1": 5}.items():
        sheet[address] = value
    source = tmp_path / "mixed-reads.xlsx"
    workbook.save(source)
    workbook.close()

    evaluator = FormulaEvaluator(source)
    try:
        assert evaluator.evaluate_cell("Main", 1, 1) == 29
        trace = {"cells": list(evaluator.cells.values()), "edges": list(evaluator.edges.values()),
                 "lookups": evaluator.lookups}
    finally:
        evaluator.close()
    differences = [
        {"kind": "formula_value", "address": "Main!A1", "model": 28, "excel": 29},
        {"kind": "formula_value", "address": "Main!D2", "model": 5, "excel": 6},
    ]
    diagnostic = step5_workflow._first_divergence(differences, trace, [], {}, {})
    assert diagnostic["status"] == "located"
    assert diagnostic["address"] == "Main!D2"
    assert diagnostic["source_formula"] == "=Z1+1"


def test_first_divergence_prefers_a_mismatch_linked_to_the_result(tmp_path: Path) -> None:
    workbook = Workbook()
    workbook.active.title = "Main"
    formula = "=VLOOKUP(1,Rates!A1:B2,2,FALSE)"
    workbook["Main"]["C3"] = formula
    rates = workbook.create_sheet("Rates")
    for address, value in {"A1": 1, "A2": "=2+0", "B1": "=Z1+1", "Z1": 1}.items():
        rates[address] = value
    source = tmp_path / "lookup-result.xlsx"
    workbook.save(source)
    workbook.close()
    evaluator = FormulaEvaluator(source)
    try:
        assert evaluator.evaluate_cell("Main", 3, 3) == 2
        trace = {"cells": list(evaluator.cells.values()), "edges": list(evaluator.edges.values()),
                 "lookups": evaluator.lookups}
    finally:
        evaluator.close()

    differences = [{"kind": "formula_value", "address": address, "model": 3, "excel": 2}
                   for address in ("Main!C3", "Rates!A2", "Rates!B1")]
    paths = [{"path_id": "lookup_result", "address": "Main!C3", "source_formula": formula}]
    diagnostic = step5_workflow._first_divergence(differences, trace, paths, {}, {})
    assert diagnostic["address"] == "Rates!B1"
    assert diagnostic["affected_path_ids"] == ["lookup_result"]
    assert len(differences) == 3


@pytest.mark.parametrize(
    ("native", "omit_target", "modern", "extra"),
    [
        (True, False, False, False),
        (False, False, False, False),
        (True, True, False, False),
        (True, False, True, False),
        (True, False, True, True),
        (True, False, False, True),
    ],
)
def test_step5_reconciles_synthetic_generation_and_separates_extra_capture(
    tmp_path: Path,
    monkeypatch,
    native,
    omit_target,
    modern,
    extra,
) -> None:
    root = tmp_path / "workflow"
    source = root / "source" / "fixture.xlsm"
    source.parent.mkdir(parents=True)
    source.write_bytes(b"synthetic source identity; not loaded by standalone validation")
    source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    create = create_native_workflow if native else create_workflow
    create(root, {"workbook_sha256": source_hash, "workbook_path": str(source),
                  "run_id": "synthetic-run", "source_id": "synthetic-source"})
    _, workflow = load_workflow(root)
    workflow["mode"] = "synthetic_fixture"
    _write_manifest(root, workflow)

    previous = None
    for stage in (1, 2, 3):
        stage_payload = {"status": "ready_for_review"}
        if stage == 3:
            stage_payload["design"] = {"targets": [
                {"selector": "GP", "result_order": 0, "shape": [], "result_kind": "scalar"},
            ]}
            if omit_target:
                stage_payload["design"]["targets"].append(
                    {"selector": "Main!H2", "result_order": 1, "shape": [], "result_kind": "scalar"})
        revision = append_stage_artifact(
            root, stage, f"stage{stage}.json", stage_payload,
            f"Synthetic stage {stage}.",
            input_stages={stage - 1: previous["artifact"]["json_sha256"]} if previous else None)
        for reviewer in ("agent", "human"):
            record_decision(root, stage, reviewer, "approve", f"Synthetic stage {stage} review.")
        previous = revision

    bundle = root / "stage4" / "bundles" / "revision-0001" / "bundle"
    bundle.mkdir(parents=True)
    contract = {"mutable": {"X": {"bindings": [{"address": "main!C3", "indices": []}]}},
                "support_domain": {"external_policy": {}, "tolerances": {"absolute": 1e-12, "relative": 1e-12}}}
    extra_targets = {"UNAPPROVED": 973} if extra else {}
    files = {
        "model.py": (
            "import argparse, hashlib, json\n"
            "from pathlib import Path\n"
            "def main():\n"
            "    parser = argparse.ArgumentParser()\n"
            "    parser.add_argument('--out', type=Path, default=Path('model_result.json'))\n"
            "    parser.add_argument('--inputs', type=Path)\n"
            "    parser.add_argument('--execution-paths', type=Path)\n"
            "    args = parser.parse_args()\n"
            "    if args.execution_paths: args.execution_paths.write_text('{}', encoding='utf-8')\n"
            "    request = json.loads(args.inputs.read_text()) if args.inputs else None\n"
            "    value = request['inputs']['X']['values'] if request else 1\n"
            "    effective = request['inputs'] if request else None\n"
            "    digest = hashlib.sha256((json.dumps(effective,sort_keys=True,separators=(',',':'))+'\\n').encode()).hexdigest() if request else None\n"
            f"    args.out.write_text(json.dumps({{'status':'pass','source_sha256':{source_hash!r},"
            f"'targets':{{'GP':value, **{extra_targets!r}}},"
            "'cells':{'Main!A1':value+1},'cell_count':1,'formula_count':1,"
            "'execution_mode':'variable_input' if request else 'saved_scenario',"
            "'input_sha256':digest,'raw_inputs':{'main!C3':value} if request else {},"
            "'external_inputs':{},'target_axes':{'GP':[]},"
            "'dependency_sha256':'dependency'}), encoding='utf-8')\n"
            "if __name__ == '__main__': main()\n"
        ),
        "modular_runtime.py": "VALUE = 1\n",
        "input_layout.json": json.dumps(
            {"external_bindings": [], "external_capture": None, "variable_contract": contract}
        )
        + "\n",
        "source_values.json": json.dumps(
            {f"main!{address}": 1 for address in ("C3", "C4", "C6", "C7", "C8", "J48", "O26")}
        )
        + "\n",
    }
    for name, content in files.items():
        (bundle / name).write_text(content, encoding="utf-8")
    bundle_files = {name: hash_file(bundle / name) for name in files}
    manifest = {
        "schema_version": "step4.modular_model.v1", "execution_kind": "modular",
        "source_sha256": source_hash, "files": bundle_files,
        "formula_count": 1, "array_member_count": 0, "array_instance_count": 0,
        "formula_addresses": ["Main!A1"],
        "raw_input_addresses": ["main!C3", "main!C4", "main!C6", "main!C7", "main!C8", "main!J48", "main!O26"],
        "active_formula_addresses": ["Main!A1"], "formula_cache_inputs": False,
    }
    if modern:
        manifest["execution_path_evidence"] = 1
    (bundle / "model_manifest.json").write_text(json.dumps(manifest), encoding="utf-8")
    report_files = {**bundle_files, "model_manifest.json": hash_file(bundle / "model_manifest.json")}
    trace_path = root / "stage4" / "active_trace.json"
    trace_path.parent.mkdir(parents=True, exist_ok=True)
    trace_path.write_text(
        json.dumps(
            {
                "source_sha256": source_hash,
                "execution_path_source": "independent-v4",
                "execution_paths": {},
                "cells": [
                    {"address": "Main!A1", "role": "calculated_formula", "formula": "=C3+1"},
                    {"address": "Main!C3", "role": "source_value"},
                ],
                "edges": [
                    {
                        "consumer": "Main!A1",
                        "prerequisite": "Main!C3",
                        "relationship": "cell_reference",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    append_stage_artifact(
        root, 4, "generation_report.json",
        {"schema_version": "step4.generation_report.v1", "status": "ready_for_review",
         "source_sha256": source_hash, "target_names": ["GP"], "oracle_ranges": ["Main!A1"],
         "active_trace": {"path": str(trace_path), "sha256": hash_file(trace_path)},
         "path_coverage": {"implementation_evidence": [
             {"path_id": "premium", "address": "Main!A1", "source_formula": "=C3+1"}]},
         "bundle": {"path": str(bundle), "files": report_files}},
        "Synthetic modular generation.", input_stages={3: previous["artifact"]["json_sha256"]})
    for reviewer in ("agent", "human"):
        record_decision(root, 4, reviewer, "approve", "Synthetic Stage 4 review.")

    result = validate_generated(root)
    assert result["status"] == "pass", result
    evidence = json.loads(Path(result["validation"]).read_text(encoding="utf-8"))
    assert evidence["status"] == "pass"
    assert evidence["result_summary"]["targets"] == {"GP": 1, **extra_targets}

    current_root, current_workflow = load_workflow(root)
    stage4_hash = current_workflow["stages"]["4"]["revisions"][-1]["artifact"]["json_sha256"]
    stage5_root = current_root / "stage5"
    incomplete_oracle_path = stage5_root / "oracle-incomplete.json"
    incomplete_oracle_path.write_text(json.dumps({
        "schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
        "engine": "Microsoft Excel", "source_sha256": source_hash, "source_copy_sha256": source_hash,
        "stage4_artifact_sha256": stage4_hash, "macros_executed": False, "input_overrides": [],
        "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
        "primary_inputs": {address: {"value": 1} for address in
                           ("C3", "C4", "C6", "C7", "C8", "J48", "O26")},
        # calculation_state intentionally omitted
    }), encoding="utf-8")
    revisions_before = len(current_workflow["stages"]["5"]["revisions"])
    blocked = reconcile(root, Path(result["validation"]), incomplete_oracle_path)
    assert blocked["status"] == "blocked"
    assert "calculation must be complete" in blocked["reason"]
    _current_root, after_workflow = load_workflow(root)
    assert len(after_workflow["stages"]["5"]["revisions"]) == revisions_before

    def fake_capture(_source, output_dir, *, targets, ranges, target_shapes):
        assert targets == ["GP", "ExtraTarget"]
        assert ranges == ["Main!A1", "Main!B1"]
        assert target_shapes == {"GP": []}
        range_records = {}
        for selector, value, formula in (("Main!A1", 2, "=C3+1"), ("Main!B1", 42, "=40+2")):
            range_records[selector] = {
                "qualified_address": selector, "values": [[value]], "formulas": [[formula]],
                "excel_errors": [[None]],
            }
        native = {
            "schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
            "engine": "Microsoft Excel", "calculation_state": 0,
            "source_sha256": source_hash, "source_copy_sha256": source_hash,
            "macros_executed": False, "input_overrides": [],
            "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
            "primary_inputs": {address: {"value": 1} for address in
                               ("C3", "C4", "C6", "C7", "C8", "J48", "O26")},
            "named_targets": {"GP": {"value": 1}, "ExtraTarget": {"value": 999}},
            "ranges": range_records,
        }
        output_dir.mkdir(parents=True, exist_ok=True)
        (output_dir / "excel_oracle.json").write_text(json.dumps(native), encoding="utf-8")
        return {"status": "pass", "tool": "step5.oracle"}

    monkeypatch.setattr(step5_workflow, "capture_excel_oracle", fake_capture)
    captured = step5_workflow.capture_oracle(
        root, targets=["GP", "ExtraTarget"], ranges=["Main!A1", "Main!B1"])
    assert captured["status"] == "pass", captured
    assert captured["stage_advanced"] is False

    reconciled = reconcile(root, Path(result["validation"]), Path(captured["artifact"]))
    if omit_target:
        assert reconciled["status"] == "blocked", reconciled
        assert "missing: ['Main!H2']" in reconciled["reason"]
        assert len(load_workflow(root)[1]["stages"]["5"]["revisions"]) == revisions_before
        return
    if modern and extra:
        assert reconciled["status"] == "fail", reconciled
        report = json.loads((root / reconciled["artifact"]["json"]).read_bytes())
        assert report["mismatch_examples"] == [
            {"kind": "target_outside_approved_scope", "target": "UNAPPROVED"}
        ]
        return
    assert reconciled["status"] == "pass", reconciled
    report_path = root / reconciled["artifact"]["json"]
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["status"] == "ready_for_review"
    expected_scope = "baseline_only" if native else None
    assert reconciled.get("acceptance_scope") == expected_scope
    assert report.get("acceptance_scope") == expected_scope
    assert report["first_divergence"] is None
    assert report["compared"]["named_targets"] == 1
    assert report["compared"]["active_formula_members"] == 1
    assert report["compared"]["comparison_addresses"] == ["Main!A1"]
    assert "comparison_ranges" not in report["compared"]
    assert report["captured"]["range_selectors"] == ["Main!A1", "Main!B1"]
    coverage = {item["selector"]: item for item in report["captured"]["active_formula_range_coverage"]}
    assert coverage["Main!A1"]["status"] == "contains_compared_active_formula_addresses"
    assert coverage["Main!A1"]["compared_active_formula_address_count"] == 1
    assert coverage["Main!B1"]["status"] == "captured_only_for_active_formula_comparison"
    assert coverage["Main!B1"]["compared_active_formula_address_count"] == 0
    markdown = (root / reconciled["artifact"]["md"]).read_text(encoding="utf-8")
    assert ("Baseline evidence only" in markdown) is native
    assert ("step5 run-variations --workflow DIR" in markdown) is native
    assert "Exact active formula addresses compared: 1 / 1" in markdown
    assert "Captured selector `Main!B1`: captured-only for active-formula comparison; no active formula address from this selector was compared." in markdown
    assert "The report lists named targets, primary inputs, external values, formula cuts, and age keys separately." in markdown
    assert "ExtraTarget" not in report["target_results"]
    if modern or extra:
        return

    fault_path = stage5_root / "oracle-with-input-divergence.json"
    fault_oracle = json.loads(Path(captured["artifact"]).read_bytes())
    fault_oracle["primary_inputs"]["C3"]["value"] = 2
    fault_oracle["ranges"]["Main!A1"]["values"] = [[3]]
    fault_oracle["ranges"]["Main!C3"] = {
        "qualified_address": "Main!C3", "values": [[2]], "formulas": [["2"]], "excel_errors": [[None]],
    }
    fault_oracle["named_targets"]["GP"]["value"] = 2
    fault_path.write_text(json.dumps(fault_oracle), encoding="utf-8")
    fault = reconcile(root, Path(result["validation"]), fault_path)
    assert fault["status"] == "fail", fault
    fault_report = json.loads((root / fault["artifact"]["json"]).read_bytes())
    assert fault["mismatch_count"] == 3
    assert fault_report["mismatch_examples"][0]["kind"] == "target_value"
    assert fault_report["first_divergence"] == fault["first_divergence"]
    assert fault["first_divergence"]["status"] == "located"
    assert fault["first_divergence"]["address"] == "Main!C3"
    assert (fault["first_divergence"]["model"], fault["first_divergence"]["excel"]) == (1, 2)
    assert fault["first_divergence"]["excel_formula"] is None
    assert fault["first_divergence"]["affected_path_ids"] == ["premium"]
    fault_markdown = (root / fault["artifact"]["md"]).read_text(encoding="utf-8")
    assert "Earliest mismatched cell in the active dependency order **Main!C3**." in fault_markdown
    assert "Excel formula" not in fault_markdown

    request_a = root / "request-a.json"
    request_a.write_text(json.dumps({"inputs": {"X": {"values": 7, "axes": []}},
                                     "external_data": {}}), encoding="utf-8")
    varied_a = validate_generated(root, request_a)
    assert varied_a["status"] == "pass" and varied_a["input_sha256"]

    def varied_capture(_source, output_dir, *, targets, ranges, target_shapes,
                       input_overrides, input_sha256, scenario_id):
        assert input_overrides == [{"address": "main!C3", "value": 7}]
        assert ranges == ["Main!A1"]
        assert scenario_id == input_sha256
        output_dir.mkdir(parents=True, exist_ok=True)
        (output_dir / "excel_oracle.json").write_text(json.dumps({
            "schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
            "engine": "Microsoft Excel", "calculation_state": 0,
            "source_sha256": source_hash, "source_copy_sha256": source_hash,
            "macros_executed": False, "input_overrides": [{"qualified_address": "Main!C3", "value": 7}],
            "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
            "input_sha256": input_sha256, "scenario_id": scenario_id,
            "applied_inputs": {"Main!C3": {"value": 7, "excel_error": None}},
            "named_targets": {"GP": {"value": 7}},
                "ranges": {"Main!A1": {"qualified_address": "Main!A1", "values": [[8]],
                                        "formulas": [["=C3+1"]], "excel_errors": [[None]]}},
        }), encoding="utf-8")
        return {"status": "pass", "tool": "step5.oracle"}

    monkeypatch.setattr(step5_workflow, "capture_excel_oracle", varied_capture)
    varied_oracle = step5_workflow.capture_oracle(root, validation_path=Path(varied_a["validation"]))
    assert varied_oracle["status"] == "pass", varied_oracle
    revisions_before = len(load_workflow(root)[1]["stages"]["5"]["revisions"])
    varied_case = reconcile(root, Path(varied_a["validation"]), Path(varied_oracle["artifact"]))
    assert varied_case["status"] == "pass" and varied_case["native_verified_exact_input"] is True, varied_case
    assert varied_case["input_sha256"] == varied_a["input_sha256"]
    case_markdown = Path(varied_case["artifact"]).with_suffix(".md").read_text(encoding="utf-8")
    assert "Primary inputs matched: 1 / 1" in case_markdown
    assert "[case_report.json](<case_report.json>)" in case_markdown
    assert len(load_workflow(root)[1]["stages"]["5"]["revisions"]) == revisions_before
    request_b = root / "request-b.json"
    request_b.write_text(json.dumps({"inputs": {"X": {"values": 8, "axes": []}},
                                     "external_data": {}}), encoding="utf-8")
    varied_b = validate_generated(root, request_b)
    assert varied_b["status"] == "pass" and varied_b["input_sha256"] != varied_a["input_sha256"]
    cross_input = reconcile(root, Path(varied_b["validation"]), Path(varied_oracle["artifact"]))
    assert cross_input["status"] == "blocked" and "exact input" in cross_input["reason"]


@pytest.mark.parametrize("fault", [None, "branch", "lookup", "index", "table"])
def test_execution_paths_compare_same_value_independently(tmp_path, monkeypatch, fault):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    formulas = {
        "D1": "=IF(TRUE,7,7)",
        "D2": "=VLOOKUP(1,A1:B2,2,FALSE)",
        "D3": "=INDEX(B1:B2,1)",
    }
    for address, value in {"A1": 1, "A2": 2, "B1": 7, "B2": 7, **formulas}.items():
        sheet[address] = value
    source = tmp_path / "source.xlsx"
    book.save(source)
    if fault == "branch":
        monkeypatch.setattr(runtime, "if_condition", lambda *_, **__: False)
    if fault == "lookup":

        def wrong_match(_needle, keys, *_):
            tuple(keys)
            return 2

        monkeypatch.setattr(runtime, "exact_match", wrong_match)
    if fault == "index":
        monkeypatch.setattr(runtime, "index_window", lambda *_, **__: ((1, 0), (1, 1), False))
    with closing(FormulaEvaluator(source)) as evaluator:
        for address in formulas:
            evaluator.evaluate_cell("Main", int(address[1:]), 4)
        source_trace = evaluator.execution_path_evidence()

    observed = {}
    for row, (address, formula) in enumerate(formulas.items(), 1):

        def lookup_reference(ref, *_):
            table = "[[1, 7], [2, 7]]"
            start = (2, 1) if fault == "table" else (1, 1)
            return (
                f"runtime.worksheet_reference(lambda: runtime.logical_reference({table}, (0, 0), (2, 2)),"
                f"'Main', {start!r}, (2, 2))",
                False,
            )

        compiled = compile_formula_function(
            "calculate",
            formula,
            "Main",
            f"Main!{address}",
            lambda ref, *_: (
                "runtime.logical_reference([[1, 7], [2, 7]], (0, 0), (2, 2))"
                if ref.min_col == 1
                else "runtime.logical_reference([7, 7], (0,), (2,))"
            ),
            lambda *_: "None",
            path_owner=lambda: f"('main', {row}, 4)",
            resolve_lookup_reference=lookup_reference,
        )
        namespace = {"runtime": runtime}
        exec(compiled, namespace)
        assert namespace["calculate"]({"__execution_paths__": observed}) == 7
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        source_trace,
        {
            "execution_paths": runtime.execution_path_result(observed),
            "cells": {f"Main!{item}": 7 for item in formulas},
        },
        [f"Main!{item}" for item in formulas],
    )
    if fault is None:
        assert result["status"] == "unverified"
        assert result["first_unobserved"]["operation"] == "VLOOKUP_READ"
        assert result["observations"] == 3
        assert not differences
    else:
        assert result["status"] == "failed"
        assert (
            differences[0]["address"]
            == {"branch": "main!D1", "lookup": "main!D2", "index": "main!D3", "table": "main!D2"}[
                fault
            ]
        )


@pytest.mark.parametrize("handler", ["IFERROR", "IFNA"])
@pytest.mark.parametrize("array_formula", [False, True], ids=["count", "cse"])
@pytest.mark.parametrize("wrong_element", [False, True], ids=["control", "wrong-element"])
def test_execution_paths_reject_error_replacement_at_the_wrong_element(
    tmp_path,
    handler,
    array_formula,
    wrong_element,
):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    replacement = 7 if wrong_element else 9
    formula = (
        f"={handler}(OFFSET(B1,0,0,2,1),{replacement})"
        if array_formula
        else f"=COUNT({handler}(B1:B2,{replacement}))"
    )
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        sheet["B1"], sheet["B2"] = "#N/A", 7
        book.save(source)
    with closing(FormulaEvaluator(source)) as evaluator:
        expected = evaluator.evaluate_formula(
            formula, "Main", "Main!D1", array_formula=array_formula
        )
        source_trace = evaluator.execution_path_evidence()

    values = [runtime.ExcelError("#N/A"), 7]
    if wrong_element:
        values.reverse()
    code = compile_formula_function(
        "calculate",
        formula,
        "Main",
        "Main!D1",
        lambda *_: "runtime.logical_reference(values['test_column'], (0, 0), (2, 1), (2, 1))",
        lambda *_: "None",
        resolve_worksheet_reference=lambda *_, **__: (
            "runtime._worksheet_reference('Main', (1, 2), (2, 1), read)"
        ),
        array_formula=array_formula,
        output_shape=(2, 1) if array_formula else None,
        path_owner=lambda: "('main', 1, 4)",
    )
    namespace = {
        "runtime": runtime,
        "read": lambda row, _col: runtime.source_literal(
            {"__source_values__": {f"Main!B{i}": item for i, item in enumerate(values, 1)}},
            f"Main!B{row}",
        ),
    }
    exec(code, namespace)
    observed = {}
    actual = namespace["calculate"](
        {
            "__execution_paths__": observed,
            "__source_slots__": {
                ("test_column", (0, 0)): "Main!B1",
                ("test_column", (1, 0)): "Main!B2",
            },
            "test_column": [[item] for item in values],
        }
    )
    assert actual == expected == ([[replacement], [7]] if array_formula else 2)
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        source_trace,
        {"execution_paths": runtime.execution_path_result(observed), "cells": {"Main!D1": actual}},
        ["Main!D1"],
    )
    if wrong_element:
        assert result["status"] == "failed"
        assert differences[0]["address"] == "main!D1"
        assert differences[0]["element"] == {"row": 1, "column": 1}
    else:
        assert result["status"] == "verified"
        assert not differences


@pytest.mark.parametrize(
    "mode", ["match-control", "match-shared-fault", "fraction", "out-of-range-fraction"]
)
def test_execution_paths_distinguish_independent_lookup_from_unproved_coercion(
    tmp_path,
    monkeypatch,
    mode,
):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    selector = {"fraction": "1.1", "out-of-range-fraction": "3.1"}.get(mode, "MATCH(2,A1:A2,0)")
    formula = f"=IFERROR(INDEX(B1:B2,{selector}),7)"
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        sheet["A1"], sheet["A2"] = 1, 2
        sheet["B1"], sheet["B2"] = 7, 7
        book.save(source)
    if mode == "match-shared-fault":
        monkeypatch.setattr(runtime, "exact_match", lambda *_, **__: 1)
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_formula(formula, "Main", "Main!D1") == 7
        source_trace = evaluator.execution_path_evidence()

    def operand(ref, *_, **__):
        return (
            f"runtime._worksheet_reference('Main', (1, {ref.min_col}), (2, 1), "
            "lambda row, col: read(values, row, col), scalar=False)"
        )

    code = compile_formula_function(
        "calculate",
        formula,
        "Main",
        "Main!D1",
        operand,
        lambda *_: "None",
        resolve_worksheet_reference=operand,
        resolve_aggregate_reference=operand,
        path_owner=lambda: "('main', 1, 4)",
    )

    def read(values, row, col):
        return runtime.source_literal(values, f"main!{'AB'[col - 1]}{row}")

    namespace = {"runtime": runtime, "read": read}
    exec(code, namespace)
    observed = {}
    assert (
        namespace["calculate"](
            {
                "__execution_paths__": observed,
                "__source_values__": {"main!A1": 1, "main!A2": 2, "main!B1": 7, "main!B2": 7},
            }
        )
        == 7
    )
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        source_trace,
        {"execution_paths": runtime.execution_path_result(observed), "cells": {"Main!D1": 7}},
        ["Main!D1"],
    )
    if mode == "match-shared-fault":
        assert result["status"] == "failed"
        assert differences[0]["source"][0][:2] == ["MATCH", 2]
        assert differences[0]["model"][0][:2] == ["MATCH", 1]
    elif mode == "match-control":
        assert result["status"] == "verified"
        assert not differences
    else:
        assert result["status"] == "unverified"
        assert result["first_unobserved"]["operation"] == "INDEX"
        assert "independent integer rule" in result["first_unobserved"]["reason"]
        assert not differences


@pytest.mark.parametrize("wrong_arms", [False, True], ids=["control", "shared-fault"])
def test_execution_paths_compare_actual_array_if_choices(tmp_path, monkeypatch, wrong_arms):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    formula = "=SUM(IF(B1:B2,7,7))"
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        book.active.title = "Main"
        book.active["B1"], book.active["B2"] = 1, 0
        book.save(source)
    if wrong_arms:
        monkeypatch.setattr(runtime, "if_condition", lambda value, *_: not value)
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_formula(formula, "Main", "Main!D1") == 14
        source_trace = evaluator.execution_path_evidence()

    code = compile_formula_function(
        "calculate",
        formula,
        "Main",
        "Main!D1",
        lambda *_: "runtime.logical_reference(values['condition'], (0,), (2,))",
        lambda *_: "None",
        path_owner=lambda: "('main', 1, 4)",
    )
    namespace = {"runtime": runtime}
    exec(code, namespace)
    observed = {}
    assert (
        namespace["calculate"](
            {
                "__execution_paths__": observed,
                "condition": [1, 0],
                "__source_slots__": {
                    ("condition", (0,)): "main!B1",
                    ("condition", (1,)): "main!B2",
                },
            }
        )
        == 14
    )
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        source_trace,
        {"execution_paths": runtime.execution_path_result(observed), "cells": {"Main!D1": 14}},
        ["Main!D1"],
    )
    if wrong_arms:
        assert result["status"] == "failed"
        assert differences[0]["element"] == {"row": 1, "column": 1}
    else:
        assert result["status"] == "verified"
        assert not differences


@pytest.mark.parametrize(
    "fault", [None, "branch-binding", "branch-with-repeated-read", "lookup-binding", "opaque"]
)
def test_execution_paths_compare_coordinates_actually_read(tmp_path, fault):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    branch = "=IF(B1+B2>0,B1,B2)" if fault == "branch-with-repeated-read" else "=IF(TRUE,B1,B2)"
    formulas = (branch, "=VLOOKUP(1,A1:B2,2,FALSE)")
    cells = {"main!A1": 1, "main!A2": 2, "main!B1": 7, "main!B2": 7}
    source = tmp_path / "physical-reads.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        for address, value in cells.items():
            sheet[address.rsplit("!", 1)[1]] = value
        for row, formula in enumerate(formulas, 1):
            sheet[f"D{row}"] = formula
        book.save(source)
    with closing(FormulaEvaluator(source)) as evaluator:
        expected = {f"Main!D{row}": evaluator.evaluate_cell("Main", row, 4) for row in (1, 2)}
        source_trace = evaluator.execution_path_evidence()

    observed = {}
    actual = {}
    for row, formula in enumerate(formulas, 1):
        reads = []

        def read(values, r, c):
            reads.append((r, c))
            shift = (
                (row == 1 and fault == "branch-binding")
                or (row == 1 and fault == "branch-with-repeated-read" and len(reads) == 3)
                or (row == 2 and fault == "lookup-binding")
            )
            if shift and (r, c) == (1, 2):
                r = 2
            address = f"main!{'AB'[c - 1]}{r}"
            return cells[address] if fault == "opaque" else runtime.source_literal(values, address)

        code = compile_formula_function(
            "calculate",
            formula,
            "Main",
            f"Main!D{row}",
            lambda ref, *_: f"read(values, {ref.min_row}, {ref.min_col})",
            lambda *_: "None",
            path_owner=lambda: f"('main', {row}, 4)",
            resolve_lookup_reference=lambda *_: (
                "runtime._worksheet_reference('Main', (1, 1), (2, 2), "
                "lambda r, c: read(values, r, c), scalar=False)",
                False,
            ),
        )
        namespace = {"runtime": runtime, "read": read}
        exec(code, namespace)
        actual[f"Main!D{row}"] = namespace["calculate"](
            {
                "__execution_paths__": observed,
                "__source_values__": cells,
            }
        )

    assert actual == expected == {"Main!D1": 7, "Main!D2": 7}
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        source_trace,
        {"execution_paths": runtime.execution_path_result(observed), "cells": actual},
        actual,
    )
    if fault == "opaque":
        assert result["status"] == "unverified"
        assert not differences
    elif fault:
        assert result["status"] == "failed"
        assert (
            differences[0]["address"]
            == {
                "branch-binding": "main!D1",
                "branch-with-repeated-read": "main!D1",
                "lookup-binding": "main!D2",
            }[fault]
        )
        assert differences[0]["read_extra"] == ["main!B2"]
    else:
        assert result["status"] == "verified"
        assert not differences


def test_execution_paths_leave_all_differences_for_dependency_order(tmp_path, monkeypatch):
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4 import modular_runtime as runtime
    from excel_to_act.steps.step4.modular_compiler import compile_formula_function
    from excel_to_act.steps.step5.workflow import _execution_path_comparison, _first_divergence

    source = tmp_path / "order.xlsx"
    formulas = {"A2": "=IF(TRUE,7,7)", "A10": "=IF(A2=7,7,7)"}
    with closing(Workbook()) as book:
        book.active.title = "Main"
        for address, formula in formulas.items():
            book.active[address] = formula
        book.save(source)
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_cell("Main", 10, 1) == 7
        trace = evaluator.execution_path_evidence() | {
            "cells": list(evaluator.cells.values()),
            "edges": list(evaluator.edges.values()),
        }
    monkeypatch.setattr(runtime, "if_condition", lambda *_: False)
    observed, cells = {}, {}
    for address, formula in formulas.items():
        code = compile_formula_function(
            "calculate",
            formula,
            "Main",
            f"Main!{address}",
            lambda *_: "7",
            lambda *_: "None",
            path_owner=lambda: f"('main', {address[1:]}, 1)",
        )
        module = {"runtime": runtime}
        exec(code, module)
        cells[f"Main!{address}"] = module["calculate"]({"__execution_paths__": observed})
    assert list(cells.values()) == [7, 7]
    result, differences = _execution_path_comparison(
        {"execution_path_evidence": 1},
        trace,
        {"execution_paths": runtime.execution_path_result(observed), "cells": cells},
        cells,
    )
    assert result["status"] == "failed"
    if isinstance(differences, dict):
        differences = [differences]
    first = _first_divergence(differences, trace, [], {}, {})
    assert first["address"] == "Main!A2"
    assert {item["address"] for item in differences} == {"main!A2", "main!A10"}


@pytest.mark.parametrize("modern", [True, False], ids=["current", "historical"])
@pytest.mark.parametrize("extra", ["target", "formula"])
def test_exact_case_replay_checks_model_scope(tmp_path, monkeypatch, modern, extra):
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch, count=1)
    root = tmp_path / "workflow"
    report_path = reports[0]
    report = json.loads(report_path.read_bytes())
    validation_path = Path(report["standalone_validation"]["path"])
    validation = json.loads(validation_path.read_bytes())
    result_path = Path(validation["result_path"])
    result = json.loads(result_path.read_bytes())
    if extra == "target":
        result["targets"]["UNAPPROVED"] = 973
        reason = "target_outside_approved_scope.*UNAPPROVED"
    else:
        result["cells"]["Main!A2"] = 973
        reason = "extra_formula_value.*main!A2"
    result_path.write_text(json.dumps(result), encoding="utf-8")
    manifest_sha = "manifest"
    if modern:
        bundle = root / "stage4" / "bundle"
        bundle.mkdir(parents=True)
        manifest = bundle / "model_manifest.json"
        manifest.write_text('{"execution_path_evidence":1}', encoding="utf-8")
        manifest_sha = hash_file(manifest)
        validation["bundle_path"] = str(bundle)
        sidecar = validation_path.parent / "execution_paths.json"
        sidecar.write_text("{}", encoding="utf-8")
        validation["execution_paths_sha256"] = hash_file(sidecar)
        report["stage4_bundle_manifest_sha256"] = manifest_sha
        report["execution_paths"] = {
            "status": "unverified",
            "reason": "source trace predates independent execution path evidence",
        }
    validation["result_sha256"] = hash_file(result_path)
    validation_path.write_text(json.dumps(validation), encoding="utf-8")
    report["standalone_validation"]["sha256"] = hash_file(validation_path)
    report["standalone_validation"]["result_sha256"] = validation["result_sha256"]
    oracle_path = Path(report["oracle"]["path"])
    oracle = json.loads(oracle_path.read_bytes())
    oracle["validation_sha256"] = hash_file(validation_path)
    oracle_path.write_text(json.dumps(oracle), encoding="utf-8")
    report["oracle"]["sha256"] = hash_file(oracle_path)
    report_path.write_text(json.dumps(report), encoding="utf-8")
    args = (
        root,
        reports,
        contract,
        "source",
        "stage4",
        manifest_sha,
        ["GP"],
        {"model.py": "synthetic-hash"},
    )
    if modern:
        with pytest.raises(ValueError, match=reason):
            step5_workflow._verify_case_receipts(*args)
    else:
        records, _ = step5_workflow._verify_case_receipts(*args)
        assert len(records) == 1


def test_generated_index_and_if_reads_preserve_actual_roles(tmp_path):
    import subprocess
    import sys
    from contextlib import closing

    from openpyxl import Workbook

    from excel_parity_support import build_plan, generate_standalone, read_source, source_programs
    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    formulas = {
        "lookup": "=INDEX(B1:B2,1)",
        "branch": "=IF(B1>0,B2,B1)",
        "range_result": "=SUM(INDEX(B1:B2,0))",
        "shape_only": "=ROWS(INDEX(B1:B2,0))",
        "nested": "=IF(B1>0,IF(B2>0,B1,B2),B2)",
        "array_branch": "=SUM(IF(B1:B2>0,B1:B2,0))",
    }
    source = tmp_path / "source.xlsx"
    outputs = {key: f"Main!D{row}" for row, key in enumerate(formulas, 1)}
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        sheet["B1"] = sheet["B2"] = 7
        for key, formula in formulas.items():
            sheet[outputs[key].split("!")[1]] = formula
        book.save(source)
    addresses = list(outputs.values())
    _, trace = read_source(source, addresses)
    with closing(FormulaEvaluator(source)) as evaluator:
        for row in range(1, len(addresses) + 1):
            evaluator.evaluate_cell("Main", row, 4)
        trace.update(evaluator.execution_path_evidence())
    plan, _ = build_plan(trace, {"equal_values": "Main!B1:B2"}, outputs)
    bundle = Path(
        generate_standalone(
            source,
            plan,
            trace,
            source_programs(trace),
            {"Main!B1": 7, "Main!B2": 7},
            addresses,
            "physical-reads",
            tmp_path,
        )["bundle"]
    )
    manifest = json.loads((bundle / "model_manifest.json").read_bytes())
    program = """
import json
import runpy
import sys
from pathlib import Path

sys.path.insert(0, sys.argv[1])
model = runpy.run_path(str(Path(sys.argv[1]) / "model.py"))
runtime = model["runtime"]
original_at = runtime.at
original_logical = runtime._logical_read
ordinary = model["run_model"]()
for fault in (None, "INDEX", "IF"):
    def read_index(values, variable, indices):
        if fault == "INDEX" and variable == "equal_values" and indices in ((0,), (1,)):
            indices = (1 - indices[0],)
        return original_at(values, variable, indices)

    def read_branch(reference, indices):
        if (fault == "IF" and reference.source_slot is not None
                and reference.source_slot[1] == "equal_values" and indices in ((0,), (1,))):
            indices = (1 - indices[0],)
        return original_logical(reference, indices)

    runtime.at = read_index
    runtime._logical_read = read_branch
    result = model["run_model"](trace_paths=True)
    print(json.dumps([fault, ordinary, result]))
"""
    completed = subprocess.run(
        [sys.executable, "-I", "-B", "-c", program, str(bundle)],
        capture_output=True,
        text=True,
        check=True,
    )
    for line in completed.stdout.splitlines():
        fault, ordinary, observed = json.loads(line)
        paths = observed["execution_paths"]
        result, differences = _execution_path_comparison(manifest, trace, observed, addresses)
        assert ordinary == {
            key: value for key, value in observed.items() if key != "execution_paths"
        }
        if fault is None:
            assert result["status"] == "verified", (result, differences)
            assert ["INDEX_READ", ["main!B1", "main!B2"]] in paths["main!D3"]
            assert ["INDEX_READ", []] in paths["main!D4"]
            nested = [event[2] for event in paths["main!D5"] if event[0] == "IF"]
            assert [proof["predicate"] for proof in nested] == [["main!B1"], ["main!B2"]]
            assert nested[1]["arms"] == {"1": ["main!B1"]}
            assert [
                "IF",
                [[1], [1]],
                {
                    "predicate": ["main!B1", "main!B2"],
                    "arms": {"1": ["main!B1", "main!B2"]},
                    "elements": [[1, 1, ["main!B1"]], [2, 1, ["main!B2"]]],
                },
            ] in paths["main!D6"]
        else:
            assert result["status"] == "failed", (result, differences)
            address = "main!D1" if fault == "INDEX" else "main!D2"
            reads = {item["operation"]: item for item in differences if item["address"] == address}
            if fault == "INDEX":
                assert reads["INDEX_READ"]["source"] == ["main!B1"]
                assert reads["INDEX_READ"]["model"] == ["main!B2"]
            else:
                assert reads["IF_TEST_READ"]["model"] == ["main!B2"]
                assert reads["IF_ARM_READ"]["model"] == ["main!B1"]


def test_generated_conditionals_reconcile_ordered_and_error_arm_reads(tmp_path):
    import subprocess
    import sys
    from contextlib import closing

    from openpyxl import Workbook

    from excel_parity_support import build_plan, generate_standalone, read_source, source_programs
    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    formulas = {
        "ordered": ("=SUM(IF(A1:A2>0,B1:B2,0))", 14),
        "fallback_error": ("=IFERROR(1/0,B1)", 7),
        "fallback_na": ("=IFNA(#N/A,B1)", 7),
        "unused_error_arm": ("=IFERROR(B2,1/0)", 7),
        "unused_na_arm": ("=IFNA(B2,1/0)", 7),
        "other_error": ("=IFERROR(IFNA(1/0,B1),19)", 19),
        "repeated": ("=SUM(IF(A1:A2>0,B2,B1))", 14),
        "deferred_error_arm": ("=SUM(IFERROR(1/0,INDEX(B1:B2,0)))", 14),
        "unconsumed_error_arm": ("=ROWS(IFNA(#N/A,INDEX(B1:B2,0)))", 2),
    }
    inputs = {"Main!A1": 1, "Main!A2": 1, "Main!B1": 7, "Main!B2": 7}
    outputs = {name: f"Main!D{row}" for row, name in enumerate(formulas, 1)}
    addresses = list(outputs.values())
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        for address, datum in inputs.items():
            sheet[address.split("!")[1]] = datum
        for name, (formula, _) in formulas.items():
            sheet[outputs[name].split("!")[1]] = formula
        book.save(source)
    _, trace = read_source(source, addresses)
    with closing(FormulaEvaluator(source)) as evaluator:
        for row, (_, value) in enumerate(formulas.values(), 1):
            assert evaluator.evaluate_cell("Main", row, 4) == value
        trace.update(evaluator.execution_path_evidence())
    plan, _ = build_plan(trace, {"conditions": "Main!A1:A2", "equal_values": "Main!B1:B2"}, outputs)
    bundle = Path(
        generate_standalone(
            source, plan, trace, source_programs(trace), inputs, addresses, "arms", tmp_path
        )["bundle"]
    )
    manifest = json.loads((bundle / "model_manifest.json").read_bytes())
    program = """
import json
import runpy
import sys
from pathlib import Path

sys.path.insert(0, sys.argv[1])
model = runpy.run_path(str(Path(sys.argv[1]) / "model.py"))
runtime = model["runtime"]
original_at = runtime.at
original_reference = runtime.logical_reference
ordinary = model["run_model"]()
for fault in ("control", "array", "fallback"):
    def read(values, variable, indices):
        if fault == "array" and variable == "equal_values" and indices in ((0,), (1,)):
            indices = (1 - indices[0],)
        return original_at(values, variable, indices)

    def reference(data, start, shape, *args):
        if fault == "fallback" and data == [7, 7] and start == (0,) and shape == ():
            start = (1,)
        return original_reference(data, start, shape, *args)

    runtime.at = read
    runtime.logical_reference = reference
    print(json.dumps([fault, ordinary, model["run_model"](trace_paths=True)]))
"""
    completed = subprocess.run(
        [sys.executable, "-I", "-B", "-c", program, str(bundle)],
        capture_output=True,
        text=True,
        check=True,
    )
    for line in completed.stdout.splitlines():
        fault, ordinary, observed = json.loads(line)
        paths = observed["execution_paths"]
        result, differences = _execution_path_comparison(manifest, trace, observed, addresses)
        assert ordinary == {
            key: value for key, value in observed.items() if key != "execution_paths"
        }
        if fault == "control":
            assert result["status"] == "verified", (result, differences)
            assert all("2" not in paths[f"main!D{row}"][0][2]["arms"] for row in (4, 5, 6))
            assert paths["main!D7"][0][2]["elements"] == [[1, 1, ["main!B2"]], [2, 1, ["main!B2"]]]
            assert paths["main!D8"][0][2]["arms"]["2"] == ["main!B1", "main!B2"]
            assert paths["main!D9"][0][2]["arms"]["2"] == []
        elif fault == "array":
            assert result["status"] == "failed"
            assert differences[0]["address"] == "main!D1"
            assert differences[0]["operation"] == "IF_ELEMENT_READ"
            assert differences[0]["element"] == {"row": 1, "column": 1}
        else:
            assert result["status"] == "failed"
            for row, handler in ((2, "IFERROR"), (3, "IFNA")):
                difference = next(item for item in differences if item["address"] == f"main!D{row}")
                assert difference["operation"] == f"{handler}_ARM_READ"
                assert difference["source"] == ["main!B1"]
                assert difference["model"] == ["main!B2"]


def test_generated_offset_reads_follow_actual_consumption(tmp_path):
    import subprocess
    import sys
    from contextlib import closing

    from openpyxl import Workbook

    from excel_parity_support import build_plan, generate_standalone, read_source, source_programs
    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step5.workflow import _execution_path_comparison

    formulas = {
        "dynamic": ("=OFFSET(B1,C1,0)", 7, ["main!B1"]),
        "static": ("=OFFSET(B1,0,0)", 7, ["main!B1"]),
        "total": ("=SUM(OFFSET(B1,C1,0,2,1))", 14, ["main!B1", "main!B2"]),
        "selection": ("=INDEX(OFFSET(B1,C1,0,2,1),2)", 7, ["main!B2"]),
        "geometry": ("=ROWS(OFFSET(B1,C1,0,2,1))", 2, []),
    }
    inputs = {"Main!B1": 7, "Main!B2": 7, "Main!C1": 0}
    outputs = {name: f"Main!D{row}" for row, name in enumerate(formulas, 1)}
    addresses = list(outputs.values())
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        for address, datum in inputs.items():
            sheet[address.split("!")[1]] = datum
        for name, (formula, _, _) in formulas.items():
            sheet[outputs[name].split("!")[1]] = formula
        book.save(source)
    _, trace = read_source(source, addresses)
    with closing(FormulaEvaluator(source)) as evaluator:
        for row, (_, value, _) in enumerate(formulas.values(), 1):
            assert evaluator.evaluate_cell("Main", row, 4) == value
        trace.update(evaluator.execution_path_evidence())
    plan, _ = build_plan(trace, {"amount_column": "Main!B1:B2", "shift": "Main!C1"}, outputs)
    bundle = Path(
        generate_standalone(
            source, plan, trace, source_programs(trace), inputs, addresses, "offset", tmp_path
        )["bundle"]
    )
    manifest = json.loads((bundle / "model_manifest.json").read_bytes())
    program = """
import json
import runpy
import sys
from dataclasses import replace
from pathlib import Path

sys.path.insert(0, sys.argv[1])
model = runpy.run_path(str(Path(sys.argv[1]) / "model.py"))
runtime = model["runtime"]
original = runtime.mapped_worksheet_reference
ordinary = model["run_model"]()
print(json.dumps([ordinary, model["run_model"](trace_paths=True)]))

def wrong_row(values, anchor, shape, owner, *args, **kwargs):
    reference = original(values, anchor, shape, owner, *args, **kwargs)
    if owner == "dynamic":
        def read_column(row, col, height):
            return reference.read_column(row + 1, col, height)
        return replace(reference, read_column=read_column)
    return reference

runtime.mapped_worksheet_reference = wrong_row
print(json.dumps(model["run_model"](trace_paths=True)))
"""
    completed = subprocess.run(
        [sys.executable, "-I", "-B", "-c", program, str(bundle)],
        capture_output=True,
        text=True,
        check=True,
    )
    matched, wrong = completed.stdout.splitlines()
    ordinary, observed = json.loads(matched)
    wrong = json.loads(wrong)
    for result, change in ((observed, False), (wrong, True)):
        assert ordinary == {key: value for key, value in result.items() if key != "execution_paths"}
        paths = result["execution_paths"]
        for row, (_, _, reads) in enumerate(formulas.values(), 1):
            assert ["OFFSET_READ", ["main!B2"] if change and row == 1 else reads] in paths[
                f"main!D{row}"
            ]
    found, differences = _execution_path_comparison(manifest, trace, observed, addresses)
    assert found["status"] == "verified" and not differences, (found, differences)
    found, differences = _execution_path_comparison(manifest, trace, wrong, addresses)
    assert found["status"] == "failed"
    assert [(item["address"], item["operation"]) for item in differences] == [
        ("main!D1", "OFFSET_READ")
    ]
    observed["execution_paths"]["main!D1"] = [["OFFSET", "main", 1, 2, 1, 1]]
    found, differences = _execution_path_comparison(manifest, trace, observed, addresses)
    assert found["status"] == "unverified" and not differences
