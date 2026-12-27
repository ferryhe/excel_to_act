from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from typer.testing import CliRunner
from typer.main import get_command

from excel_to_act.interfaces.cli import app
from excel_to_act.steps.step3 import exact_cases
from excel_to_act.steps.step3.calculation import CalculationBlocked
from excel_to_act.steps.step4.discovery import _exact_matrix_baseline
from excel_to_act.steps.step4.implementation import (
    _active_projection,
    _apply_family_execution_refinements,
    _implementation_plan_binding_mismatches,
    _preflight_context,
)


def test_active_projection_recounts_exact_fresh_members(tmp_path: Path) -> None:
    candidate_path = tmp_path / "candidate_trace.json"
    source_path = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active.title = "Main"
    workbook.active["A1"] = "=1"
    workbook.save(source_path)
    workbook.close()
    source_hash = hashlib.sha256(source_path.read_bytes()).hexdigest()
    candidate = {"source_sha256": source_hash,
                 "cells": [{"address": "Main!A1", "formula": "=1", "role": "calculated_formula"}]}
    candidate_path.write_text(json.dumps(candidate), encoding="utf-8")
    plan = {
        "evidence": {"source_candidate_trace": {"path": str(candidate_path)}},
        "source": {"source_sha256": source_hash},
        "source_mappings": [{"source_family_id": "family.one", "equation_family_id": "equation.one",
                             "variable_id": "result", "module_id": "projection",
                             "source_members": ["Main!A1"], "member_count": 1}],
        "array_mappings": [],
        "equation_families": {"equation.one": {"family_id": "equation.one"}},
        "variables": {"result": {"role": "derived", "shape": [], "axes": [], "source_extents": []}},
        "coverage": {},
        "modules": [{"module_id": "projection"}],
    }
    profile = {"source_sha256": source_hash,
               "families": [{"family_id": "family.one", "source_members": ["Main!A1"], "member_count": 1}]}
    trace = {"source_sha256": source_hash,
             "cells": [{"address": "Main!A1", "formula": "=1", "role": "calculated_formula"}],
             "names": [], "edges": []}
    implementation = {"reference_resolution": {"named_references": [], "cell_ranges": []},
                      "execution_plan": {"passes": [{"pass_id": "projection", "module_id": "projection",
                                                        "order": 0, "source_family_ids": ["family.one"],
                                                        "variable_ids": ["result"]}]}}

    projected, projected_profile, counts = _active_projection(
        plan, profile, trace, implementation, {"axis_metadata": [], "source_records": []},
        {"allowed_regions": []}, source_path, source_hash,
    )

    assert counts["ordinary_formula_count"] == 1
    assert projected["coverage"]["ordinary_formula_members_mapped"] == 1
    assert projected["coverage"]["array_formula_followers_mapped"] == 0
    assert projected["source_mappings"][0]["source_members"] == ["Main!A1"]
    assert projected_profile["families"][0]["member_count"] == 1


@pytest.mark.parametrize("exact", [False, True])
def test_offset_selector_checks_run_before_ordinary_and_exact_projection(tmp_path, monkeypatch, exact):
    from excel_to_act.steps.step4 import implementation as module

    domain = {"variable_id": "selector", "source_ref": "Main!B10", "selector_values": [0, 1]}
    reference = {"revision": "1", "boundary_sha256": "boundary", "artifact": {}, "review_receipts": {}}
    catalog = {"source": {"workbook_sha256": "source", "analysis_binding_sha256": "analysis"},
               "input_artifacts": {"catalog_input_sha256": "catalog", "targets_sha256": "targets"},
               "variables": [{"variable_id": "selector", "role": "source_raw", "kind": "scalar",
                              "source_extents": [{"sheet": "Main", "range": "B10"}], "selector_values": [0, 1]}]}
    candidate = {"source_sha256": "source", "binding_sha256": "analysis",
                 "input_boundary": {**reference, "catalog_input_sha256": "catalog", "targets_input_sha256": "targets"},
                 "offset_selector_domains": [domain], "offset_candidates": [{"candidate_ranges": ["Main!C10"]}]}
    active_value = {"address": "MAIN!$B$10", "role": "source_value", "value": 0}
    declaration = {"variable_id": "selector", "value_type": "integer", "mutability": "mutable",
                   "allowed_range": {"status": "declared", "minimum": 0, "maximum": 1}}
    interface = {"objects": [declaration]}
    raw_request = tmp_path / "case.json"

    def write_case(value):
        raw_request.write_text(json.dumps({"input_overrides": [{"qualified_address": "Main!B10", "value": value}]}),
                               encoding="utf-8")
        interface["support_domain"] = {"status": "exact_cases", "cases": [
            {"raw_request": {"path": str(raw_request), "sha256": module.hash_file(raw_request)}}]}

    if exact:
        write_case(1)
    context = {"stage3": {"design": {"tool_interface": interface}}, "trace": {"cells": [active_value]},
               "context": {"candidate_trace": candidate, "boundary_reference": reference, "catalog": catalog},
               **dict.fromkeys(("semantic_plan", "source_profile", "implementation", "catalog", "model_scope",
                               "source_path", "source_sha256"))}
    monkeypatch.setattr(module, "_preflight_context", lambda *_: context)
    baseline = {"trace": {}} if exact else None
    monkeypatch.setattr(module, "_exact_matrix_baseline", lambda *_, **__: baseline)

    def projection(*_, exact_baseline):
        assert exact_baseline is baseline
        raise RuntimeError("projection reached")

    monkeypatch.setattr(module, "_active_projection", projection)
    with pytest.raises(RuntimeError, match="projection reached"):
        module.validate_implementation(tmp_path, tmp_path / "implementation.json")

    active_value["value"] = 2
    with pytest.raises(ValueError, match="Active discovery OFFSET selector.*outside"):
        module.validate_implementation(tmp_path, tmp_path / "implementation.json")
    active_value["value"] = 0
    if exact:
        write_case(2)
        with pytest.raises(ValueError, match="Exact-case request OFFSET selector.*outside"):
            module.validate_implementation(tmp_path, tmp_path / "implementation.json")
        write_case(1)
    declaration["allowed_range"]["maximum"] = 2
    with pytest.raises(ValueError, match="Allowed domain for OFFSET selector.*incompatible"):
        module.validate_implementation(tmp_path, tmp_path / "implementation.json")


def test_saved_exact_case_projection_requires_matching_closure_and_stored_blank(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet["A1"], sheet["B1"] = 4, "=A1+C1"
    sheet["C1"].fill = PatternFill(patternType="solid", fgColor="FFFFFF")
    workbook.save(source)
    workbook.close()
    source_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    formula = {"address": "Main!B1", "formula": "=A1+C1", "role": "calculated_formula"}
    blank = {"address": "Main!C1", "value": None, "role": "source_value"}
    sealed = {"source_sha256": source_hash, "cells": [formula, blank],
              "edges": [], "names": [], "lookups": [], "branches": [], "dynamic_ranges": []}
    target = {"selector": "Result", "shape": [], "result_order": 0, "target_id": "output_1",
              "start_cells": ["Main!B1"]}
    fresh = {**sealed, "names": [{"scope": "workbook", "name": "Result",
                                  "definition": "Main!$B$1", "destination": "Main!B1"}]}
    first, second = {"public_request": {"sha256": "saved"}}, {"public_request": {"sha256": "sample"}}
    catalog = {"target_selection": {"targets": [target]}, "sample_boundary": {
        "matrix_cases": [{"id": "saved", "kind": "baseline"}, {"id": "sample", "kind": "boundary"}],
        "request_cases": [first["public_request"], second["public_request"]]}}
    boundary = tmp_path / "boundary.json"
    boundary.write_text(json.dumps(catalog), encoding="utf-8")
    candidate = {"source_sha256": source_hash, "cells": [], "unknowns": [
        {"category": "unrepresented_source_coordinate", "evidence": "Main!C1"}]}
    candidate_path = tmp_path / "candidate.json"
    candidate_path.write_text(json.dumps(candidate), encoding="utf-8")
    static = {"binding_sha256": "analysis", "source": {"source_sha256": source_hash},
              "evidence": {"source_candidate_trace": {"path": str(candidate_path)}}}
    plan = {**static, "case_identity": {"case_id": "saved"}, "selection_basis": "exact_case",
            "variables": {"result": {"role": "derived", "shape": [], "axes": [], "source_extents": [
                {"ref": "Main!B1", "role": "formula_output", "coordinate_mapping": {"kind": "scalar"}}]}},
            "source_mappings": [{"source_family_id": "family", "equation_family_id": "equation",
                                 "variable_id": "result", "module_id": "calc",
                                 "source_members": ["Main!B1"], "member_count": 1}],
            "equation_families": [{"family_id": "equation"}], "array_mappings": [],
            "coverage": {"ordinary_formula_members_mapped": 1, "array_formula_followers_mapped": 0,
                         "active_formula_members_mapped": 1, "source_family_count": 1,
                         "semantic_family_count": 1, "array_instance_count": 0},
            "modules": [{"module_id": "calc"}]}
    profile = {"source_sha256": source_hash, "inventory": "inventory", "families": [
        {"family_id": "family", "source_members": ["Main!B1"], "member_count": 1}]}
    context = {"stage3": {"design": {"targets": [target], "tool_interface": {"support_domain": {
        "status": "exact_cases", "trace_binding": "post_discovery", "cases": [first, second]}}}},
        "catalog": catalog, "catalog_path": boundary,
        "catalog_artifact": {"json_sha256": hashlib.sha256(boundary.read_bytes()).hexdigest()},
        "source_path": source, "source_sha256": source_hash, "semantic_plan": static,
        "candidate_profile": {"inventory": "inventory"}, "candidate_trace": candidate, "evidence_paths": {}}
    override = {"qualified_address": "Main!A1", "value": 4}
    monkeypatch.setattr(exact_cases, "verify_case_semantic_pair",
                        lambda *_: (plan, profile, {"case_manifest": tmp_path / "sealed.json"}))
    monkeypatch.setattr(exact_cases, "load_bound_case", lambda *_: (
        plan["case_identity"], sealed, {"raw_request": {"input_overrides": [override]}}))

    exact = _exact_matrix_baseline(context, fresh)
    assert exact["blank_addresses"] == {"main!C1"}
    implementation = {"execution_plan": {"passes": [
        {"pass_id": "calc", "module_id": "calc", "order": 0,
         "source_family_ids": ["family"], "variable_ids": ["result"]}]},
        "reference_resolution": {"cell_ranges": [
            {"variable_id": "result", "source_ref": "Main!B1", "role": "formula_output",
             "coordinate_mapping": {"kind": "scalar"}}],
            "named_references": [{"name": "Result", "scope": "workbook", "source_ref": "Main!B1",
                                  "kind": "scalar", "variable_id": "result"}]}}
    projected, _, counts = _active_projection(static, {}, fresh, implementation, catalog, {}, source, source_hash,
                                             exact_baseline=exact)
    assert counts["ordinary_formula_count"] == 1
    assert projected["adapter_metadata_groups"]["source.verified_empty"]["addresses"] == ["main!C1"]

    with pytest.raises(ValueError, match="exact-case cells closure"):
        _exact_matrix_baseline(context, {**fresh, "cells": [{**formula, "formula": "=2"}, blank]})
    with pytest.raises(ValueError, match="exact-case names closure"):
        _exact_matrix_baseline(context, {**fresh, "names": [{**fresh["names"][0], "destination": "Main!C1"}]})
    override["value"] = 5
    with pytest.raises(ValueError, match="differs from the stored input"):
        _exact_matrix_baseline(context, fresh)
    override["value"] = 4
    blank["value"] = 8
    with pytest.raises(ValueError, match="outside the accepted boundary"):
        _exact_matrix_baseline(context, fresh)
    blank["value"] = None
    blank["address"] = candidate["unknowns"][0]["evidence"] = "Main!D1"
    with pytest.raises(ValueError, match="not a stored, formula-free blank"):
        _exact_matrix_baseline(context, fresh)


def _schedule_fixture(consumer: str = "Main!A1", prerequisite: str = "Main!B1") -> tuple[dict, dict, dict]:
    segments = [
        {"source_family_ids": ["family.consumer"], "execution": "ascending_recurrence",
         "index_axis": "year", "recurrence_group": "annual", "snapshot_before_update": True,
         "segment_id": "segment.consumer"},
        {"source_family_ids": ["family.prerequisite"], "execution": "ascending_recurrence",
         "index_axis": "year", "recurrence_group": "annual", "snapshot_before_update": True,
         "segment_id": "segment.prerequisite"},
    ]
    plan = {
        "variables": {"projection": {"role": "derived", "shape": [2, 2],
                                       "axes": [{"name": "year"}, {"name": "category"}],
                                       "equation_segments": segments,
                                       "source_extents": [
                                           {"ref": consumer, "role": "formula_output",
                                            "coordinate_mapping": {"source_family_id": "family.consumer",
                                                "axes": [{"axis": "year", "dimension": 0,
                                                          "source_coordinate": "row", "origin": 1,
                                                          "index_origin": 0},
                                                         {"axis": "category", "dimension": 1,
                                                          "source_coordinate": "column", "origin": 1,
                                                          "index_origin": 0}]}},
                                           {"ref": prerequisite, "role": "formula_output",
                                            "coordinate_mapping": {"source_family_id": "family.prerequisite",
                                                "axes": [{"axis": "year", "dimension": 0,
                                                          "source_coordinate": "row", "origin": 1,
                                                          "index_origin": 0},
                                                         {"axis": "category", "dimension": 1,
                                                          "source_coordinate": "column", "origin": 1,
                                                          "index_origin": 0}]}}
                                       ]}},
        "source_mappings": [
            {"source_family_id": "family.consumer", "variable_id": "projection",
             "source_members": [consumer], "module_id": "category_projection"},
            {"source_family_id": "family.prerequisite", "variable_id": "projection",
             "source_members": [prerequisite], "module_id": "category_projection"},
        ],
    }
    trace = {
        "active_trace_sha256": "b" * 64,
        "cells": [
            {"address": consumer, "formula": "=B1", "role": "calculated_formula"},
            {"address": prerequisite, "formula": "=1", "role": "calculated_formula"},
        ],
        "edges": [{"consumer": consumer, "prerequisite": prerequisite,
                   "relationship": "cell_reference"}],
    }
    implementation = {"execution_plan": {"family_execution": [
        {"source_family_id": "family.consumer", "execution": "vectorized"}]}}
    return plan, trace, implementation


def test_vectorized_schedule_refinement_accepts_same_index_formula_dependency() -> None:
    plan, trace, implementation = _schedule_fixture()

    proof = _apply_family_execution_refinements(plan, implementation, trace)

    assert plan["variables"]["projection"]["equation_segments"][0]["execution"] == "vectorized"
    assert proof == [{"source_family_id": "family.consumer", "variable_id": "projection",
                      "segment_id": "segment.consumer", "axis": "year",
                      "old_execution": "ascending_recurrence", "new_execution": "vectorized",
                      "active_member_count": 1, "direct_formula_edge_count": 1,
                      "same_year_formula_edge_count": 1, "cross_time_formula_edge_count": 0,
                      "trace_sha256": "b" * 64}]


def test_vectorized_schedule_refinement_rejects_prior_period_formula_dependency() -> None:
    plan, trace, implementation = _schedule_fixture("Main!A2", "Main!B1")
    with pytest.raises(CalculationBlocked, match="prior-period"):
        _apply_family_execution_refinements(plan, implementation, trace)


def test_step4_plan_command_and_catalog_are_public() -> None:
    runner = CliRunner()
    help_result = runner.invoke(app, ["step4", "plan", "--help"])
    assert help_result.exit_code == 0, help_result.stdout
    plan_command = get_command(app).commands["step4"].commands["plan"]
    assert any("--implementation" in parameter.opts for parameter in plan_command.params)

    catalog_result = runner.invoke(app, ["step4", "tools"])
    assert catalog_result.exit_code == 0, catalog_result.stdout
    catalog = json.loads(catalog_result.stdout)
    tool = next(item for item in catalog["tools"] if item["name"] == "step4.plan")
    assert tool["command"] == "step4 plan --workflow DIR --implementation INPUT.json"
    assert any("does not approve or advance Stage 4" in item for item in catalog["limits"])
    generation = next(item for item in catalog["tools"] if item["name"] == "step4.generate")
    assert "modular standalone Python bundle" in generation["outputs"]
    assert "[--trace CURRENT_PREFLIGHT_TRACE.json]" in generation["command"]
    assert any("emits modular bundles only" in item for item in catalog["limits"])
    assert any("Normally omit --trace" in item and "current implementation preflight" in item
               for item in catalog["limits"])

    for color in (False, True):
        generate_help = runner.invoke(app, ["step4", "generate", "--help"], color=color)
        assert generate_help.exit_code == 0, generate_help.output
    generate_command = get_command(app).commands["step4"].commands["generate"]
    trace_parameter = next(parameter for parameter in generate_command.params if "--trace" in parameter.opts)
    assert "--trace" in trace_parameter.opts
    assert trace_parameter.help == (
        "Normally omit; if supplied, must be the active Stage 4 discovery trace bound by the current implementation preflight"
    )


def test_implementation_plan_json_roundtrip_binds_the_external_capture_path(tmp_path: Path) -> None:
    record = {"schema_version": "step4.implementation_plan.v1", "status": "pass",
              "external_capture": {"path": r"C:\workflow\stage4\external_inputs\revision-0001\external_inputs.json",
                                   "artifact_sha256": "capture-file-sha",
                                   "capture_sha256": "capture-sha", "values_sha256": "values-sha"}}
    path = tmp_path / "implementation_plan.json"
    path.write_text(json.dumps(record), encoding="utf-8")
    loaded = json.loads(path.read_text(encoding="utf-8"))

    assert _implementation_plan_binding_mismatches(loaded, record) == []
    changed = {**record, "external_capture": {**record["external_capture"],
                                               "path": r"C:\workflow\stage4\external_inputs\revision-0002\external_inputs.json"}}
    assert _implementation_plan_binding_mismatches(loaded, changed) == ["external_capture"]


def test_preflight_context_preserves_formula_mode_source_path_for_projection(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    import excel_to_act.steps.step4.implementation as implementation_module
    import excel_to_act.steps.step4.generator as generator_module

    root = tmp_path / "workflow"
    root.mkdir()
    source_path = tmp_path / "source.xlsx"
    source_path.write_bytes(b"read-only source identity")
    source_hash = hashlib.sha256(source_path.read_bytes()).hexdigest()
    stage3_path = root / "stage3.json"
    stage3_path.write_text("{}", encoding="utf-8")
    trace_path = tmp_path / "active_trace.json"
    trace_path.write_text(json.dumps({"cells": [], "external_capture_sha256": "capture-file"}), encoding="utf-8")
    scope_path = tmp_path / "scope.json"
    scope_path.write_text(json.dumps({"allowed_regions": []}), encoding="utf-8")
    candidate_path = tmp_path / "candidate.json"
    candidate_path.write_text("{}", encoding="utf-8")
    profile_path = tmp_path / "profile.json"
    profile_path.write_text("{}", encoding="utf-8")
    plan_path = tmp_path / "semantic_plan.json"
    check_path = tmp_path / "semantic_check.json"
    capture_path = tmp_path / "external_inputs.json"
    stage3_revision = {
        "revision": "revision-0001",
        "artifact": {"json": "stage3.json", "json_sha256": "stage3-json",
                     "md_sha256": "stage3-markdown"},
    }
    context = {
        "root": root,
        "source_path": source_path,
        "source_sha256": source_hash,
        "stage3_revision": stage3_revision,
        "semantic_plan": {},
        "semantic_plan_path": plan_path,
        "semantic_check_path": check_path,
        "semantic_plan_artifact": {"sha256": "semantic-plan"},
        "semantic_check_artifact": {"sha256": "semantic-check"},
        "source_profile": {},
        "candidate_profile": {},
        "evidence_paths": {
            "candidate_trace": (candidate_path, "candidate-trace"),
            "candidate_profile": (profile_path, "candidate-profile"),
            "model_scope": (scope_path, "model-scope"),
        },
        "catalog": {},
        "catalog_path": tmp_path / "catalog.json",
    }
    capture_file_sha = "capture-file"
    monkeypatch.setattr(implementation_module, "load_workflow", lambda _path: (root, {}))
    monkeypatch.setattr(implementation_module, "require_stage_approved",
                        lambda _root, _stage: (None, stage3_revision))
    monkeypatch.setattr(implementation_module, "load_current_external_bundle",
                        lambda _path, *, allow_no_capture: (context, {}, capture_path, capture_file_sha))
    monkeypatch.setattr(generator_module, "_latest_discovery_trace",
                        lambda _root, _revision, _source_hash: trace_path)
    implementation_input = tmp_path / "implementation.json"
    implementation_input.write_text(json.dumps({
        "schema_version": "step4.active_implementation.v1",
        "binding": {
            "active_trace_sha256": implementation_module.hash_file(trace_path),
            "candidate_trace_sha256": "candidate-trace",
            "external_capture_sha256": capture_file_sha,
            "semantic_check_sha256": "semantic-check",
            "semantic_plan_sha256": "semantic-plan",
            "source_profile_sha256": "candidate-profile",
            "source_sha256": source_hash,
            "stage3_artifact_sha256": "stage3-json",
            "stage3_revision": "revision-0001",
        },
    }), encoding="utf-8")

    loaded = _preflight_context(root, implementation_input)

    assert loaded["source_path"] == source_path
    assert loaded["source_sha256"] == source_hash
