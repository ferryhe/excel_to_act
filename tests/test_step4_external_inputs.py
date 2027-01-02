from __future__ import annotations

import hashlib
import json
from pathlib import Path
import subprocess
import sys

import pytest
from openpyxl import Workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps.conversion_workflow import append_stage_artifact, create_workflow, record_decision
from excel_to_act.steps.step4 import external_inputs
from excel_to_act.steps.step4.discovery import discover_active_trace
from excel_to_act.steps.step4.implementation import create_implementation_plan
from excel_to_act.steps.step4.generator import generate_model
from excel_to_act.steps.step5 import validate_generated
from excel_to_act.steps.step5 import workflow as step5_workflow


def test_same_request_external_data_requires_exact_source_version_and_input() -> None:
    contract = {"support_domain": {"external_policy": {
        "rate": {"mode": "same_request", "source_sha256": "a" * 64, "version": "v1"}}},
        "external_specs": {"rate": {"shape": [2], "axes": [{"name": "age", "keys": [65, 66]}]}}}
    record = {"rate": {"values": [0.1, 0.2], "axes": [{"name": "age", "keys": [65, 66]}],
                       "source_sha256": "a" * 64, "version": "v1", "input_sha256": "b" * 64}}
    assert external_inputs.validate_same_request_external_data(record, contract, "b" * 64) == {
        "rate": [0.1, 0.2]}
    with pytest.raises(ValueError, match="stale or mismatched"):
        external_inputs.validate_same_request_external_data(record, contract, "c" * 64)
    with pytest.raises(ValueError, match="stale or mismatched"):
        external_inputs.validate_same_request_external_data({"rate": {**record["rate"], "version": "v2"}},
                                                            contract, "b" * 64)
_EXTENTS = {
    "external.ci_rate_by_age": "Qtable!W5:W110",
    "external.multiple_ci_rate_by_age": "Qtable!Y5:Y110",
    "external.minor_ci_rate_by_age": "Qtable!Z5:Z110",
    "external.special_ci_rate_by_age": "Qtable!AD5:AD110",
    "external.moderate_ci_rate_by_age": "Qtable!AH5:AH110",
}


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _json(path: Path, value: dict) -> str:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, indent=2, sort_keys=True), encoding="utf-8")
    return _sha(path)


def _external_workflow(tmp_path: Path, extents: dict[str, str] | None = None,
                       age_axis: str = "Qtable!C5:C110", *,
                       generation_ready: bool = False, with_scope: bool = True,
                       invalid_candidate: str | None = None, use_rates: bool = False,
                       offset_selector: int | None = None, calendar=None) -> tuple[Path, Path]:
    extents = _EXTENTS if extents is None else extents
    saved_only = generation_ready and not extents
    input_sheet = "Inputs" if saved_only else "Main"
    target_name = "Answer" if saved_only else "GP"
    target_formula = ("=Inputs!A1+Rates!B1" if saved_only else "=Main!A1*2") if generation_ready else "=1"
    if use_rates:
        target_formula = "=Main!A1+Rates!B2"
    if offset_selector is not None:
        target_formula = "=Inputs!A1+SUM(OFFSET(Rates!B1,0,Inputs!A1))"
    saved_value = 3 if offset_selector is None else offset_selector
    if calendar is not None:
        target_formula = "=DAY(Inputs!A1)+YEAR(DATE(2024,1,Rates!B1))"
        saved_value = 60.75
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    source_path = source_dir / "model.xlsx"
    workbook = Workbook()
    main = workbook.active
    main.title = input_sheet
    if generation_ready:
        main["A1"] = saved_value
    if calendar is not None:
        workbook.epoch = calendar
        main["A1"].number_format = "yyyy-mm-dd hh:mm"
    sheets = {main.title: main}
    for address in [age_axis, *extents.values()]:
        sheet_name = address.split("!", 1)[0]
        if sheet_name not in sheets:
            sheets[sheet_name] = workbook.create_sheet(sheet_name)
    axis_sheet, axis_local = age_axis.split("!", 1)
    axis_min_col, axis_min_row, axis_max_col, axis_max_row = range_boundaries(axis_local)
    if axis_min_col != axis_max_col:
        raise ValueError("fixture external key axis must be vertical")
    for offset, row in enumerate(range(axis_min_row, axis_max_row + 1)):
        sheets[axis_sheet].cell(row, axis_min_col, offset)
    for extent in extents.values():
        sheet, local = extent.split("!", 1)
        min_col, min_row, max_col, max_row = range_boundaries(local)
        if min_col != max_col:
            raise ValueError("fixture external extent must be vertical")
        for row in range(min_row, max_row + 1):
            sheets[sheet].cell(row, min_col, "=UNSUPPORTED()")
    if saved_only:
        if "Rates" not in sheets:
            sheets["Rates"] = workbook.create_sheet("Rates")
        sheets["Rates"]["B1"] = 3
        if offset_selector is not None:
            sheets["Rates"]["C1"], sheets["Rates"]["D1"] = 4, 5
    premium = workbook.create_sheet("Premium")
    premium["J1"] = target_formula
    workbook.defined_names.add(__import__("openpyxl").workbook.defined_name.DefinedName(
        target_name, attr_text="'Premium'!$J$1"))
    workbook.save(source_path)
    workbook.close()
    source_hash = _sha(source_path)

    workflow = tmp_path / "workflow"
    create_workflow(workflow, {"workbook_path": str(source_path), "workbook_sha256": source_hash,
                               "source_id": "fixture-source", "run_id": "fixture-run"})
    for stage in (1, 2):
        append_stage_artifact(workflow, stage, "checkpoint.json", {"status": "ready_for_review"},
                              f"Synthetic Stage {stage}.")
        for reviewer in ("agent", "human"):
            record_decision(workflow, stage, reviewer, "approve", "Synthetic fixture approval.")

    scenario = {"scenario_id": "saved-pricing-no-overrides", "scenario_sha256": "d" * 64,
                "input_overrides": []}
    if generation_ready:
        scenario["primary_inputs"] = {
            "input.main": {"source_cell": f"{input_sheet}!A1", "source_literal": saved_value}}
    catalog_variables = ([{"variable_id": "input.main", "role": "raw_business_input",
                           "logical_name": "input.main", "shape": [], "axes": [],
                           "source_extents": [{"sheet": input_sheet, "range": "A1",
                                                "source_role": "stored_input"}]}]
                         if generation_ready else [])
    semantic_variables = ({
        "input.main": {"variable_id": "input.main", "role": "raw", "kind": "scalar",
                        "shape": [], "axes": [], "dependencies": [], "initial_condition": None,
                        "source_extents": [{"ref": f"{input_sheet}!A1", "role": "raw_input",
                                             "coordinate_mapping": {"kind": "scalar", "fixed_axes": []}}]},
        "model.answer": {"variable_id": "model.answer", "role": "derived", "kind": "scalar",
                          "shape": [], "axes": [], "dependencies": [{"variable_id": "input.main"}],
                          "initial_condition": None,
                          "source_extents": [{"ref": "Premium!J1", "role": "formula_output",
                                               "coordinate_mapping": {"kind": "scalar", "fixed_axes": []}}],
                          "equation_segments": [{"segment_id": "answer", "source_family_ids": ["source.answer"],
                                                 "equation_family_ids": ["equation.answer"], "index_axis": None,
                                                 "index_start": 0, "index_stop_exclusive": 1,
                                                 "execution": "scalar", "recurrence_group": None,
                                                 "snapshot_before_update": False}]},
    } if generation_ready else {})
    if saved_only and invalid_candidate != "raw_boundary":
        scenario["primary_inputs"]["input.rate"] = {"source_cell": "Rates!B1", "source_literal": 3}
        catalog_variables.append({**catalog_variables[0], "variable_id": "input.rate", "logical_name": "input.rate",
                                  "source_extents": [{"sheet": "Rates", "range": "B1", "source_role": "stored_input"}]})
        first_input = semantic_variables["input.main"]
        semantic_variables["input.rate"] = {**first_input, "variable_id": "input.rate",
            "source_extents": [{**first_input["source_extents"][0], "ref": "Rates!B1"}]}
        semantic_variables["model.answer"]["dependencies"].append({"variable_id": "input.rate"})
    external_descriptors = []
    cuts = []
    axis_id = "fixture_age"
    for variable_id, extent in extents.items():
        sheet, local = extent.split("!", 1)
        min_col, min_row, max_col, max_row = range_boundaries(local)
        shape = [max_row - min_row + 1]
        if min_col != max_col:
            raise ValueError("fixture external extent must be vertical")
        catalog_variables.append({"variable_id": variable_id, "role": "formula_derived_external",
                                  "logical_name": variable_id, "shape": shape,
                                  "axes": [{"axis_id": axis_id, "role": "key"}],
                                  "source_extents": [{"sheet": sheet, "range": local, "source_role": "formula_output"}]})
        plan_extent = extent
        semantic_variables[variable_id] = {
            "variable_id": variable_id, "role": "external", "shape": shape,
            "axes": [{"axis_id": axis_id, "name": "age", "source": age_axis}],
            "source_extents": [{"ref": plan_extent, "role": "confirmed_external_cut",
                                "coordinate_mapping": {"kind": "row_ordinal", "axes": [
                                    {"axis": "age", "dimension": 0, "source_coordinate": "row",
                                     "origin": min_row, "index_origin": 0}]}}],
        }
        external_descriptors.append({"variable_id": variable_id, "boundary_variable_id": variable_id,
                                     "source_extents": [plan_extent], "shape": shape})
        if use_rates:
            semantic_variables["model.answer"]["dependencies"].append({"variable_id": variable_id})
        members = []
        for row in range(min_row, max_row + 1):
            address = f"{sheet}!{get_column_letter(min_col)}{row}"
            formula = "=UNSUPPORTED()"
            members.append({"address": address, "formula": formula,
                            "formula_sha256": hashlib.sha256(formula.encode()).hexdigest(),
                            "source_workbook_sha256": source_hash})
        cuts.append({"variable_id": variable_id, "source_range": plan_extent,
                     "coordinate_count": shape[0], "traversal": "stopped_before_prerequisites",
                     "formula_members": members})

    boundary_payload = {
        "schema_version": "step3.input_boundary.v1",
        "phase": "input_boundary",
        "status": "ready_for_review",
        "boundary_sha256": "e" * 64,
        "source": {"workbook_sha256": source_hash},
        "target_selection": {
            "scenario": scenario,
            "targets": [
                {
                    "target_id": f"T_{target_name}",
                    "selector": target_name,
                    "shape": [],
                    "result_order": 0,
                    "start_cells": ["Premium!J1"],
                },
            ],
        },
        "variables": catalog_variables,
        "axis_metadata": [
            {
                "axis_id": axis_id,
                "shape": [axis_max_row - axis_min_row + 1],
                "source_extents": [{"sheet": axis_sheet, "range": axis_local}],
            }
        ],
    }
    if offset_selector is not None:
        catalog_variables[0].update(role="source_raw", kind="scalar", selector_values=[0, 1])
        catalog_variables[0]["source_extents"][0]["source_role"] = "raw_source"
        boundary_payload["source"]["analysis_binding_sha256"] = "fixture-analysis"
        boundary_payload["input_artifacts"] = {"catalog_input_sha256": "catalog", "targets_sha256": "targets"}
        boundary_payload["source_records"] = [{"classification": "source_constant", "record_id": "rates",
                                               "source_extents": [{"sheet": "Rates", "range": "C1:D1"}]}]
    boundary_revision = append_stage_artifact(workflow, 3, "input_boundary.json", boundary_payload,
                                              "Synthetic boundary.")
    boundary_reference = {
        "schema_version": "step3.input_boundary.reference.v1", "revision": boundary_revision["revision"],
        "boundary_sha256": boundary_payload["boundary_sha256"], "artifact": boundary_revision["artifact"],
        "review_receipts": {reviewer: {"receipt_id": f"{reviewer}-receipt", "stage": 3,
                                       "revision": boundary_revision["revision"], "decision": "approve",
                                       "artifact_sha256": boundary_revision["artifact"]["json_sha256"],
                                       "artifact_md_sha256": boundary_revision["artifact"]["md_sha256"]}
                            for reviewer in ("agent", "human")},
    }
    manifest_path = workflow / "workflow.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest["input_boundary"] = {"revision": boundary_revision["revision"],
                                  "boundary_sha256": boundary_payload["boundary_sha256"],
                                  "artifact": boundary_revision["artifact"], "source_sha256": source_hash}
    manifest_path.write_text(json.dumps(manifest, indent=2, sort_keys=True), encoding="utf-8")

    evidence_dir = workflow / "evidence"
    model_scope_path = evidence_dir / "model_scope.json"
    candidate_trace_path = evidence_dir / "candidate_trace.json"
    candidate_profile_path = evidence_dir / "candidate_profile.json"
    scope_binding = ({"path": str(model_scope_path),
                      "sha256": _json(model_scope_path, {"source_sha256": source_hash, "allowed_regions": []})}
                     if with_scope else None)
    source_families = ([{"family_id": "source.answer", "source_members": ["Premium!J1"],
                         "member_count": 1}] if generation_ready else [])
    _json(candidate_profile_path, {"source_sha256": source_hash, "families": source_families})
    candidate_trace = {"source_sha256": source_hash, "model_scope": scope_binding,
                       "external_formula_cuts": [] if invalid_candidate == "external_cut" else cuts,
                       "cells": [{"address": "Premium!J1", "role": "calculated_formula",
                                  "formula": "=2" if invalid_candidate == "formula" else target_formula}]}
    if offset_selector is not None:
        candidate_trace.update({"binding_sha256": "fixture-analysis",
                                "input_boundary": {**boundary_reference, "catalog_input_sha256": "catalog",
                                                   "targets_input_sha256": "targets"},
                                "offset_selector_domains": [{"variable_id": "input.main", "source_ref": "Inputs!A1",
                                                             "selector_values": [0, 1]}]})
    _json(candidate_trace_path, candidate_trace)
    plan_path = evidence_dir / "semantic_plan.json"
    semantic_map_path = evidence_dir / "semantic_map.json"
    semantic_map_hash = _json(semantic_map_path, {"source_mappings": ([
        {"source_family_id": "source.answer", "equation_family_id": "equation.answer",
         "variable_id": "model.answer", "module_id": "module.answer",
         "source_members": ["Premium!J1"]}] if generation_ready else [])})
    plan = {"status": "pass", "source": {"source_sha256": source_hash}, "selection_basis": "static_candidate",
            "variables": semantic_variables, "external_boundary_variables": external_descriptors,
            "semantic_map_input": {"path": str(semantic_map_path), "sha256": semantic_map_hash},
            "evidence": {"source_candidate_trace": {"path": str(candidate_trace_path), "sha256": _sha(candidate_trace_path)},
                         "source_family_profile": {"path": str(candidate_profile_path), "sha256": _sha(candidate_profile_path)}},
            "equation_families": ([{"family_id": "equation.answer", "function_name": "answer"}]
                                   if generation_ready else []),
            "source_mappings": ([{"source_family_id": "source.answer", "equation_family_id": "equation.answer",
                                   "variable_id": "model.answer", "module_id": "module.answer",
                                   "source_members": ["Premium!J1"], "member_count": 1}]
                                if generation_ready else []),
            "modules": ([{"module_id": "module.answer"}] if generation_ready else []),
            "execution_plan": ({"passes": [{"pass_id": "pass.answer", "module_id": "module.answer",
                                              "order": 0, "source_family_ids": ["source.answer"],
                                              "variable_ids": ["model.answer"]}]}
                               if generation_ready else {}),
            "coverage": ({"ordinary_formula_members_mapped": 1, "array_formula_followers_mapped": 0,
                          "active_formula_members_mapped": 1, "source_family_count": 1,
                          "semantic_family_count": 1, "array_instance_count": 0}
                         if generation_ready else {})}
    if scope_binding is not None:
        plan["evidence"]["model_scope"] = scope_binding
    plan_hash = _json(plan_path, plan)
    check_path = evidence_dir / "semantic_check.json"
    check_hash = _json(check_path, {"status": "pass", "semantic_plan_sha256": plan_hash,
                                    "semantic_map_input_sha256": semantic_map_hash,
                                    "source_family_profile_sha256": _sha(candidate_profile_path)})
    stage3_payload = {
        "schema_version": "step3.analysis_design.v1",
        "status": "ready_for_review",
        "source": {
            "workbook_path": str(source_path),
            "workbook_sha256": source_hash,
            "source_id": "fixture-source",
            "run_id": "fixture-run",
        },
        "input_boundary_reference": boundary_reference,
        "analysis": {
            "artifacts": {
                "semantic_plan": {"path": str(plan_path), "sha256": plan_hash},
                "semantic_check": {"path": str(check_path), "sha256": check_hash},
            }
        },
        "design": {
            "semantic_mapping_required": generation_ready,
            "scenarios": [scenario],
            "targets": [
                {
                    "target_id": f"T_{target_name}",
                    "selector": target_name,
                    "shape": [],
                    "result_order": 0,
                    "start_cells": ["Premium!J1"],
                }
            ],
        },
    }
    if use_rates:
        stage3_payload["design"]["external_value_capture_plan"] = {"permitted_origins": ["user_rate_file"]}
    append_stage_artifact(workflow, 3, "analysis_design.json", stage3_payload, "Synthetic approved design.")
    record_decision(workflow, 3, "agent", "approve", "Synthetic fixture approval.")
    record_decision(workflow, 3, "human", "approve", "Synthetic fixture approval.")
    return workflow, source_path


def _mock_oracle(source: Path, out: Path, *, targets: list[str], ranges: list[str],
                 primary_input_addresses: list[str]) -> dict:
    assert targets == []
    assert primary_input_addresses == []
    out.mkdir(parents=True)
    oracle_ranges = {}
    for selector in ranges:
        _sheet, local = selector.split("!", 1)
        min_col, min_row, max_col, max_row = range_boundaries(local)
        row_count, column_count = max_row - min_row + 1, max_col - min_col + 1
        formulas = [["=UNSUPPORTED()" for _ in range(column_count)] for _ in range(row_count)]
        oracle_ranges[selector] = {
            "qualified_address": selector,
            "values": [[float(row * column_count + col) for col in range(column_count)]
                       for row in range(row_count)],
            "excel_errors": [[None for _ in range(column_count)] for _ in range(row_count)],
            "formulas": formulas,
        }
    source_hash = _sha(source)
    payload = {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "pass",
               "engine": "Microsoft Excel", "engine_settings": {"full_rebuild": True,
                   "xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
               "source_sha256": source_hash, "source_copy_sha256": source_hash,
               "macros_executed": False, "input_overrides": [], "requested_ranges": ranges,
               "ranges": oracle_ranges}
    (out / "excel_oracle.json").write_text(json.dumps(payload), encoding="utf-8")
    (out / "excel_oracle.md").write_text("Synthetic native capture fixture.", encoding="utf-8")
    return {"status": "pass"}


def test_fixed_external_capture_binds_exact_catalog_and_formula_cut_set(tmp_path: Path, monkeypatch) -> None:
    workflow, source = _external_workflow(tmp_path)
    monkeypatch.setattr(external_inputs, "capture_excel_oracle", _mock_oracle)
    result = external_inputs.capture_external_inputs(workflow)
    assert result["status"] == "pass", result
    artifact = json.loads(Path(result["artifact"]).read_text(encoding="utf-8"))
    assert artifact["external_coordinate_count"] == 530
    assert artifact["formula_cut_member_count"] == 530
    assert set(artifact["external_values"]) == set(_EXTENTS)
    assert artifact["native_capture"]["source_copy_sha256"] == _sha(source)
    assert artifact["age_axis"]["values"] == list(range(106))
    assert artifact["native_capture"]["input_overrides"] == []
    assert artifact["native_capture"]["formula_cache_inputs"] is False
    current, _path, digest = external_inputs.load_current_external_inputs(workflow)
    assert digest == _sha(Path(result["artifact"]))
    assert current["external_values_sha256"] == artifact["external_values_sha256"]


def test_external_capture_rejects_legacy_macro_flag_without_policy(tmp_path: Path, monkeypatch) -> None:
    workflow, _ = _external_workflow(tmp_path)

    def legacy_capture(source, out, **request):
        result = _mock_oracle(source, out, **request)
        oracle = out / "excel_oracle.json"
        payload = json.loads(oracle.read_bytes())
        del payload["engine_settings"]
        _json(oracle, payload)
        return result

    monkeypatch.setattr(external_inputs, "capture_excel_oracle", legacy_capture)
    result = external_inputs.capture_external_inputs(workflow)
    assert result["status"] == "blocked"
    assert "macro-disabled native FullRebuild" in result["reason"]


def test_external_capture_uses_catalog_ids_and_declared_vector_length(tmp_path: Path, monkeypatch) -> None:
    extents = {"external.life_rate": "Rates!B2:B4", "external.accident_rate": "Rates!D2:D4"}
    workflow, _source = _external_workflow(tmp_path, extents, "Rates!A2:A4")
    monkeypatch.setattr(external_inputs, "capture_excel_oracle", _mock_oracle)
    result = external_inputs.capture_external_inputs(workflow)
    assert result["status"] == "pass", result
    artifact = json.loads(Path(result["artifact"]).read_text(encoding="utf-8"))
    assert artifact["external_coordinate_count"] == 6
    assert artifact["formula_cut_member_count"] == 6
    assert set(artifact["external_values"]) == set(extents)
    assert artifact["age_axis"]["axis_id"] == "fixture_age"
    assert artifact["age_axis"]["source_range"] == "Rates!A2:A4"
    assert artifact["age_axis"]["values"] == [0, 1, 2]


@pytest.mark.parametrize(("external", "with_scope", "rate_file_mode", "offset_selector", "calendar"), [
    (True, True, False, None, None), (True, False, False, None, None),
    (False, True, False, None, None), (False, False, False, None, None),
    (True, True, True, None, None), (False, True, False, 0, None), (False, True, False, 2, None),
    (False, True, False, None, WINDOWS_EPOCH), (False, True, False, None, MAC_EPOCH),
])
def test_step4_generation_runs_only_through_current_modular_preflight(
    tmp_path: Path, monkeypatch, external: bool, with_scope: bool, rate_file_mode: bool, offset_selector, calendar,
) -> None:
    from excel_to_act.steps.conversion_workflow import load_workflow

    workflow, source = _external_workflow(
        tmp_path, {"external.rate": "Rates!B2:B3"} if external else {}, "Rates!A2:A3",
        generation_ready=True, with_scope=with_scope, use_rates=rate_file_mode, offset_selector=offset_selector,
        calendar=calendar)
    capture_artifact_hash = None
    target_name = "GP" if external else "Answer"
    if external:
        blocked = discover_active_trace(workflow)
        assert blocked["status"] == "blocked" and "run `step4 capture-external" in blocked["reason"]
        if rate_file_mode:
            def unexpected_excel(*args, **kwargs):
                pytest.fail("direct rate files must never invoke Excel")

            monkeypatch.setattr(external_inputs, "capture_excel_oracle", unexpected_excel)
            blocked = external_inputs.capture_external_inputs(workflow)
            assert blocked["status"] == "blocked" and "requires a supplied rate file" in blocked["reason"]
            rates_path = tmp_path / "rates.json"
            rates = {"schema_version": "step4.rate_inputs.v1", "source_sha256": _sha(source),
                     "scenario_sha256": "d" * 64, "age_keys": [0, 1],
                     "values": {"external.rate": [3, 4]}}
            _json(rates_path, rates)
            capture = external_inputs.capture_external_inputs(workflow, rates_path)
            artifact = json.loads(Path(capture["artifact"]).read_bytes())
            assert artifact["source_mode"] == "rate_file" and "native_capture" not in artifact
            assert Path(artifact["rate_file"]["path"]).read_bytes() == rates_path.read_bytes()
        else:
            monkeypatch.setattr(external_inputs, "capture_excel_oracle", _mock_oracle)
            capture = external_inputs.capture_external_inputs(workflow)
        assert capture["status"] == "pass", capture
        capture_artifact_hash = _sha(Path(capture["artifact"]))
        if rate_file_mode:
            # The capture replaces source formulas. Reuse this approved workflow
            # to verify the optional engine receives the same typed formula cuts.
            from types import SimpleNamespace

            from excel_to_act import formualizer_engine as native

            cuts = {}
            with monkeypatch.context() as patch:
                patch.setattr(native, "probe", object)
                patch.setattr(native, "load", lambda _kind, path: SimpleNamespace(
                    set_value=lambda sheet, row, col, value: cuts.update({(sheet, row, col): value}),
                    evaluate_cells=lambda targets: [3 + cuts["Rates", 2, 2] for _ in targets],
                ))
                preview = discover_active_trace(workflow, formualizer_preview=True)
            assert preview["status"] == "match", preview
            assert preview["external_capture_sha256"] == capture_artifact_hash
            assert cuts == {("Rates", 2, 2): 3, ("Rates", 3, 2): 4}
            assert not (workflow / "stage4" / "discovery").exists()
    else:
        def unexpected_capture(*args, **kwargs):
            pytest.fail("saved-only discovery must never call Excel")

        monkeypatch.setattr(external_inputs, "capture_excel_oracle", unexpected_capture)
        blocked = external_inputs.capture_external_inputs(workflow)
        assert blocked["status"] == "blocked" and "declares no external inputs" in blocked["reason"]
        assert not (workflow / "stage4" / "external_inputs").exists()
    older_discovery = discover_active_trace(workflow)
    assert older_discovery["status"] == "pass", older_discovery
    older_trace_path = Path(older_discovery["active_trace"])
    discovery = discover_active_trace(workflow)
    assert discovery["status"] == "pass", discovery
    current_trace_path = Path(discovery["active_trace"])
    assert older_trace_path != current_trace_path
    assert discovery["native_excel_called"] is False
    assert discovery["formula_cache_inputs"] is False

    _, manifest = load_workflow(workflow)
    stage3_revision = manifest["stages"]["3"]["revisions"][-1]
    evidence = workflow / "evidence"
    plan_path = evidence / "semantic_plan.json"
    check_path = evidence / "semantic_check.json"
    profile_path = evidence / "candidate_profile.json"
    input_path = evidence / "implementation.json"
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    cell_ranges = [
        {"variable_id": variable_id, "source_ref": extent["ref"], "role": extent["role"],
         "coordinate_mapping": extent["coordinate_mapping"]}
        for variable_id, variable in plan["variables"].items()
        for extent in variable.get("source_extents", [])
    ]
    implementation = {
        "schema_version": "step4.active_implementation.v1",
        "binding": {
            "active_trace_sha256": _sha(Path(discovery["active_trace"])),
            "candidate_trace_sha256": _sha(evidence / "candidate_trace.json"),
            "external_capture_sha256": capture_artifact_hash,
            "semantic_check_sha256": _sha(check_path),
            "semantic_plan_sha256": _sha(plan_path),
            "source_profile_sha256": _sha(profile_path),
            "source_sha256": _sha(source),
            "stage3_artifact_sha256": stage3_revision["artifact"]["json_sha256"],
            "stage3_revision": stage3_revision["revision"],
        },
        "reference_resolution": {
            "cell_ranges": cell_ranges,
            "named_references": [{"name": target_name, "scope": "workbook", "kind": "scalar",
                                  "source_ref": "Premium!J1", "variable_id": "model.answer"}],
        },
        "execution_plan": {"passes": [{"pass_id": "pass.answer", "module_id": "module.answer",
                                         "order": 0, "source_family_ids": ["source.answer"],
                                         "variable_ids": ["model.answer"]}]},
    }
    input_path.write_text(json.dumps(implementation, indent=2), encoding="utf-8")
    preflight = create_implementation_plan(workflow, input_path)
    if offset_selector == 2:
        assert preflight["status"] == "blocked" and "OFFSET selector Inputs!A1 is outside" in preflight["reason"]
        assert generate_model(workflow)["status"] == "blocked"
        assert not (workflow / "stage4" / "revision-0001" / "generation_report.json").exists()
        return
    assert preflight["status"] == "pass", preflight
    plan_record = json.loads(Path(preflight["artifact"]).read_text(encoding="utf-8"))
    assert (plan_record["external_capture"] is not None) is external
    assert (plan_record["model_scope"] is not None) is with_scope
    from excel_to_act.steps.step4.selection import generation_selection

    advice = generation_selection(workflow, targets=["Premium!$J$1"], backends=["python"])
    assert advice["status"] == "suggested", advice
    assert advice["candidates"]["modular_python"]["status"] == "allow_generation"
    assert advice["candidates"]["modular_python"]["capability"] == "python_modular"
    assert advice["task"]["binding"]["source"] == _sha(source)
    assert advice["task"]["binding"]["plan"] == _sha(Path(preflight["artifact"]))
    assert generation_selection(workflow, targets=["Rates!B1"])["reason"] == "unapproved_targets"
    assert (
        generation_selection(
            workflow,
            workflow="research_selector",
            targets=["Premium!J1"],
            selector="Inputs!A1",
            bounds=(1, 5),
        )["reason"]
        == "unapproved_selector_domain"
    )

    workflow_before_stale_trace = (workflow / "workflow.json").read_bytes()
    stale_generation = generate_model(workflow, older_trace_path)
    assert stale_generation["status"] == "blocked"
    assert "differs from the active trace bound by the current implementation preflight" in stale_generation["reason"]
    assert (workflow / "workflow.json").read_bytes() == workflow_before_stale_trace
    assert not (workflow / "stage4" / "revision-0001" / "generation_report.json").exists()
    assert not (workflow / "stage4" / "bundles" / "revision-0001" / "bundle").exists()

    if external:
        rejected = generate_model(workflow, hybrid=True)
        assert rejected["status"] == "blocked" and "fixed input" in rejected["reason"]
        assert (workflow / "workflow.json").read_bytes() == workflow_before_stale_trace
    generated = generate_model(workflow)
    assert generated["status"] == "pass", generated
    bundle = Path(generated["bundle"]["path"])
    assert (bundle / "modular_runtime.py").is_file()
    assert (bundle / "pricing.py").is_file()
    assert not (bundle / "runtime.py").exists()
    bundle_manifest = json.loads((bundle / "model_manifest.json").read_text(encoding="utf-8"))
    raw_values = json.loads((bundle / "source_values.json").read_text(encoding="utf-8"))
    assert bundle_manifest["execution_kind"] == "modular"
    saved_value = 3 if offset_selector is None else offset_selector
    expected = 6 if offset_selector is None else 3
    if calendar is not None:
        saved_value = 60.75
        expected = 2053 if calendar == WINDOWS_EPOCH else 2025
        layout = json.loads((bundle / "input_layout.json").read_bytes())
        assert layout["criteria_epoch"] == calendar.isoformat()
        trace = json.loads(current_trace_path.read_bytes())
        assert any(cell["address"] == "Inputs!A1" and cell["value"] == saved_value for cell in trace["cells"])
    assert raw_values == ({"main!A1": 3} if external else {"inputs!A1": saved_value, "rates!B1": 3})
    assert (bundle_manifest["external_capture_sha256"] is not None) is external
    assert bundle_manifest["formula_cache_inputs"] is False
    assert _sha(source) == bundle_manifest["source_sha256"]
    report = json.loads((workflow / generated["artifact"]["json"]).read_text(encoding="utf-8"))
    constraints = report["execution_constraints"]
    assert constraints == bundle_manifest["execution_constraints"]
    assert constraints["binding"]["external_capture_sha256"] == bundle_manifest["external_capture_artifact_sha256"]
    assert constraints["binding"]["implementation_plan_sha256"] == bundle_manifest["implementation_plan_sha256"]
    assert constraints["candidate_ids"] == ["reorder", "reuse", "terminate"]
    ledger = bundle / constraints["file"]
    assert _sha(ledger) == constraints["sha256"]
    bound = json.loads(ledger.read_bytes())["base"]
    assert bound["scope"]["kind"] == "approved_saved_scenario"
    assert bound["targets"][0]["name"] == target_name
    assert set(bound["schedule"]["ordered_members"]) == set(bundle_manifest["formula_addresses"])
    assert bound["binding"]["design_md_sha256"] == constraints["binding"]["design_md_sha256"]
    if not external and not with_scope and calendar is None and offset_selector is None:
        plan_md = workflow / report["calculation_plan"]["artifact"]["md"]
        original = plan_md.read_bytes()
        plan_md.write_bytes(original + b" ")
        rejected = generate_model(workflow)
        assert rejected["status"] == "blocked" and "Calculation plan is stale" in rejected["reason"]
        plan_md.write_bytes(original)
    assert report["smoke_execution"] == "pass"
    assert report["smoke"]["targets"][target_name] == expected
    assert report["formula_cache_inputs"] is False

    for reviewer in ("agent", "human"):
        from excel_to_act.steps.conversion_workflow import record_decision
        record_decision(workflow, 4, reviewer, "approve", "Synthetic modular generation fixture.")
    validation = validate_generated(workflow)
    assert validation["status"] == "pass", validation
    assert validation["result_summary"]["targets"][target_name] == expected
    if rate_file_mode:
        assert bundle_manifest["external_source_mode"] == "rate_file"
        assert report["external_capture"]["source_mode"] == "rate_file"
        rates["values"]["external.rate"][0] = 12
        _json(rates_path, rates)
        result_path = tmp_path / "changed-rate-result.json"
        command = [sys.executable, str(bundle / "model.py"), "--rates", str(rates_path),
                   "--out", str(result_path)]
        subprocess.run(command, check=True)
        rate_result = json.loads(result_path.read_bytes())
        assert rate_result["targets"] == {"GP": 15}
        assert rate_result["execution_mode"] == "rate_input" and len(rate_result["rate_input_sha256"]) == 64
        rates["age_keys"].reverse()
        _json(rates_path, rates)
        rejected = subprocess.run(command, capture_output=True, text=True)
        assert rejected.returncode != 0 and "age keys differ" in rejected.stderr
        sealed = Path(artifact["rate_file"]["path"])
        sealed.write_bytes(sealed.read_bytes() + b" ")
        with pytest.raises(ValueError, match="bound rate file is stale"):
            external_inputs.load_current_external_inputs(workflow)

    if not external and not with_scope:
        def fake_saved_capture(_source, output_dir, *, targets, ranges, target_shapes, primary_input_addresses):
            assert targets == ["Answer"] and target_shapes == {"Answer": []}
            assert primary_input_addresses == ["inputs!A1", "rates!B1"]
            assert len(ranges) == 1 and ranges[0].casefold() == "premium!j1"
            _json(output_dir / "excel_oracle.json", {
                "schema_version": "gp.excel_oracle.v1", "status": "pass", "engine": "Microsoft Excel",
                "source_sha256": _sha(source), "source_copy_sha256": _sha(source),
                "calculation_state": 0, "macros_executed": False, "input_overrides": [],
                "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
                "primary_inputs": {"'INPUTS'!$a$1": {"value": 3, "has_formula": False},
                                   "Rates!B1": {"value": 3, "has_formula": False}},
                "named_targets": {"Answer": {"value": 6}},
                "ranges": {ranges[0]: {"values": [[6]], "formulas": [["=Inputs!A1+Rates!B1"]],
                                       "excel_errors": [[None]]}},
            })
            return {"status": "pass"}

        monkeypatch.setattr(step5_workflow, "capture_excel_oracle", fake_saved_capture)
        native = step5_workflow.capture_oracle(workflow)
        assert native["status"] == "pass", native
        reconciled = step5_workflow.reconcile(workflow, Path(validation["validation"]), Path(native["artifact"]))
        assert reconciled["status"] == "pass", reconciled
        assert reconciled["compared"]["primary_inputs"] == reconciled["compared"]["required_primary_inputs"] == 2


@pytest.mark.parametrize(("invalid_candidate", "reason"), [
    ("external_cut", "must declare the same external inputs"),
    ("formula", "formula text differs from its approved candidate"),
    ("raw_boundary", "outside the accepted raw or adapter metadata boundary"),
])
def test_step4_discovery_rejects_invalid_candidate_evidence(tmp_path: Path, invalid_candidate: str, reason: str) -> None:
    extents = {"external.rate": "Rates!B2:B3"} if invalid_candidate == "external_cut" else {}
    workflow, _source = _external_workflow(tmp_path, extents, "Rates!A2:A3", generation_ready=True,
                                           with_scope=False, invalid_candidate=invalid_candidate)
    result = discover_active_trace(workflow)
    assert result["status"] == "blocked" and reason in result["reason"], result


def test_external_capture_rejects_changed_catalog_pair_before_native_call(tmp_path: Path, monkeypatch) -> None:
    workflow, _source = _external_workflow(tmp_path)
    monkeypatch.setattr(external_inputs, "capture_excel_oracle",
                        lambda *_args, **_kwargs: (_ for _ in ()).throw(AssertionError("must not call Excel")))
    catalog = workflow / "stage3" / "revision-0001" / "input_boundary.json"
    catalog.write_text(catalog.read_text(encoding="utf-8") + "\n", encoding="utf-8")
    result = external_inputs.capture_external_inputs(workflow)
    assert result["status"] == "blocked"
    assert "catalog artifact pair" in result["reason"]


def test_step4_capture_external_cli_has_no_user_range_override(tmp_path: Path, monkeypatch) -> None:
    workflow, _source = _external_workflow(tmp_path)
    monkeypatch.setattr(external_inputs, "capture_excel_oracle", _mock_oracle)
    result = CliRunner().invoke(app, ["step4", "capture-external", "--workflow", str(workflow)])
    assert result.exit_code == 2
    assert "read-only" in result.output
    payload = external_inputs.capture_external_inputs(workflow)
    assert payload["status"] == "pass"
    assert payload["external_coordinate_count"] == 530
