"""Read approved saved-scenario evidence and run research-only expression trials."""

import json
from math import isfinite
from pathlib import Path

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step5 import workflow as step5

from .observations import check_references, compare, independent_mismatches


class Stop(ValueError):
    """A bounded reason that can be exported without including private diagnostic data."""


def _pinned(reference, parent=None):
    if not isinstance(reference, dict) or not {"path", "sha256"} <= reference.keys():
        raise Stop("missing_evidence_binding")
    path = Path(reference["path"])
    if (
        not path.is_absolute()
        or path.resolve() != path
        or (parent is not None and not path.is_relative_to(parent))
        or not path.is_file()
    ):
        raise Stop("changed_or_outside_bound_evidence")
    data = path.read_bytes()
    if wf.hash_bytes(data) != reference["sha256"]:
        raise Stop("changed_or_outside_bound_evidence")
    return path, json.loads(data)


def _targets(layout, names):
    targets = {}
    for name in names:
        variable = layout["target_bindings"][name]
        indices = layout.get("target_indices", {}).get(name, [])
        matches = [
            cell["address"]
            for cell in layout["formula_cells"]
            if cell["variable_id"] == variable and cell["indices"] == indices
        ]
        if len(matches) != 1:
            raise Stop("ambiguous_target_coordinate")
        targets[name] = step5._address_key(matches[0])
    return targets


def load_case(root, permit):
    root = root.resolve(strict=True)
    state, stage4, generation, bundle = step5._stage4(root)
    if wf.workflow_origin(state) == "attached":
        raise Stop("attached_workflow_unsupported")
    if permit["inject"] and state.get("mode") != "synthetic_fixture":
        raise Stop("fault_injection_requires_synthetic_workflow")
    stage5 = wf.current_revision(state, 5)
    report_path, report = _pinned(permit["report"], root / "stage5")
    if (
        stage5 is None
        or root / stage5["artifact"]["json"] != report_path
        or stage5["artifact"]["json_sha256"] != permit["report"]["sha256"]
        or report.get("schema_version") != "step5.validation_report.v1"
        or report.get("tool") != "step5.reconcile"
        or report.get("status") not in {"ready_for_review", "not_ready"}
        or report.get("execution_mode") != "saved_scenario"
        or report.get("stage4_artifact_sha256") != stage4["artifact"]["json_sha256"]
    ):
        raise Stop("stale_or_nonformal_reconciliation")
    design = step5._bound_stage3_design(root, state, stage4)
    if not design or design.get("tool_interface") or state.get("tool_interfaces"):
        raise Stop("outside_saved_scenario_scope")
    generation_files = generation["bundle"]["files"]
    manifest = wf.read_json(bundle / "model_manifest.json")
    source = state["source"]["workbook_sha256"]
    source_path = Path(state["source"]["workbook_path"])
    trace_ref = generation["active_trace"]
    if (
        not source_path.is_file()
        or wf.hash_file(source_path) != source
        or report.get("source_sha256") != source
        or generation.get("source_sha256") != source
        or generation_files.keys() != manifest["files"].keys() | {"model_manifest.json"}
        or manifest.get("operator_semantics_version") != OPERATOR_SEMANTICS_VERSION
        or manifest.get("execution_path_evidence") != 1
        or manifest.get("hybrid")
        or manifest.get("external_capture_artifact_sha256")
        or manifest.get("external_input_count")
        or report.get("input_sha256") is not None
    ):
        raise Stop("stale_source_or_unsupported_package")
    if any(
        item.get("kind", "").startswith("external_") for item in report.get("mismatch_examples", [])
    ):
        raise Stop("external_capture_difference")
    trace_path, trace = _pinned(trace_ref, root / "stage4")
    trace_id = trace_ref["sha256"]
    design_id = stage4["input_stages"]["3"]["json_sha256"]
    if (
        trace.get("operator_semantics_version") != OPERATOR_SEMANTICS_VERSION
        or trace.get("execution_path_source") != "independent-v4"
        or trace.get("source_sha256") != source
        or trace.get("design_sha256") != design_id
        or manifest.get("design_sha256") != design_id
        or manifest.get("trace_sha256") != trace_id
    ):
        raise Stop("stale_operator_trace_or_design")
    validation_path, validation = _pinned(report["standalone_validation"], root / "stage5")
    validation_id = report["standalone_validation"]["sha256"]
    result_ref = {"path": validation["result_path"], "sha256": validation["result_sha256"]}
    _, model = _pinned(result_ref, root / "stage5")
    _, oracle = _pinned(report["oracle"], root / "stage5")
    stage4_id = stage4["artifact"]["json_sha256"]
    if (
        validation.get("schema_version") != "step5.execution_validation.v1"
        or validation.get("status") != "pass"
        or validation.get("bundle_files") != generation_files
        or validation.get("execution_mode") != "saved_scenario"
        or validation.get("source_sha256") != source
        or validation.get("generation_report_sha256") != stage4_id
        or validation.get("stage4_artifact_sha256") != stage4_id
        or result_ref["sha256"] != report["standalone_validation"]["result_sha256"]
        or model.get("source_sha256") != source
        or model.get("execution_mode") != "saved_scenario"
    ):
        raise Stop("stale_standalone_result")
    model = step5._execution_path_run(validation_path, validation, model, manifest)
    oracle = step5._preflight_oracle(oracle, source, stage4_id)
    primary = step5._saved_primary_inputs(bundle, manifest, generation)
    if not primary or step5._compare_saved_primary_inputs(oracle, primary, legacy=False):
        raise Stop("missing_or_mismatched_input_readback")
    if report["compared"]["primary_inputs"] != len(primary) or report["compared"][
        "required_primary_inputs"
    ] != len(primary):
        raise Stop("incomplete_formal_input_coverage")
    tolerances = report["tolerances"]
    if tolerances.keys() != {"absolute", "relative"} or any(
        type(value) not in (int, float) or not isfinite(value) or value < 0
        for value in tolerances.values()
    ):
        raise Stop("invalid_formal_tolerance")
    layout = wf.read_json(bundle / "input_layout.json")
    addresses, formulas = step5._active_formula_details(generation, manifest, trace=trace)
    names, specs = step5._reconciliation_targets(generation, design)
    target_cells = _targets(layout, names)
    _, reference = _pinned(permit["reference"])
    reference_binding = {
        "source": source,
        "design": design_id,
        "trace": trace_id,
        "scenario": manifest["scenario_guard_sha256"],
    }
    if (
        reference.get("schema_version") != "issue166.independent_reference.v1"
        or reference.get("binding") != reference_binding
        or reference.get("status") not in {"complete", "missing", "conflict"}
    ):
        raise Stop("unbound_independent_reference")
    if reference["status"] != "complete":
        raise Stop("reference_" + reference["status"])
    try:
        independent = check_references(
            oracle,
            trace,
            addresses,
            names,
            reference,
            tolerances["absolute"],
            tolerances["relative"],
        )
    except ValueError as exc:
        raise Stop("reference_conflict" if "conflict" in str(exc) else "reference_missing") from exc
    implementation = generation.get("path_coverage", {}).get("implementation_evidence", [])
    official = compare(
        manifest,
        trace,
        model,
        oracle,
        addresses,
        formulas,
        names,
        specs,
        tolerances,
        implementation,
    )
    if (
        not official["coverage"]
        or official["first_divergence"] != report["first_divergence"]
        or official["paths"] != report["execution_paths"]
        or len(official["mismatches"]) != report["mismatch_count"]
        or (official["status"] == "pass") != (report["status"] == "ready_for_review")
    ):
        raise Stop("incomplete_or_inconsistent_formal_comparison")
    bindings = reference_binding | {
        "workflow": wf.hash_file(root / "workflow.json"),
        "generation": stage4_id,
        "bundle": generation_files["model_manifest.json"],
        "report": permit["report"]["sha256"],
        "reference": permit["reference"]["sha256"],
        "validation": validation_id,
        "result": result_ref["sha256"],
        "execution_paths": validation["execution_paths_sha256"],
        "oracle": report["oracle"]["sha256"],
        "semantics": OPERATOR_SEMANTICS_VERSION,
        "input": wf.hash_bytes(wf.json_bytes(primary)),
        "implementation": manifest["implementation_plan_sha256"],
    }
    return {
        "bindings": bindings,
        "official": official,
        "trace": trace,
        "trace_path": trace_path,
        "target_cells": target_cells,
        "manifest": manifest,
        "oracle": oracle,
        "independent": independent,
        "addresses": addresses,
        "formulas": formulas,
        "names": names,
        "specs": specs,
        "tolerances": tolerances,
        "implementation": implementation,
    }


def check_trial(case, manifest, model):
    if (
        manifest["source_sha256"] != case["bindings"]["source"]
        or manifest["design_sha256"] != case["bindings"]["design"]
        or manifest["trace_sha256"] != case["bindings"]["trace"]
        or manifest["scenario_guard_sha256"] != case["bindings"]["scenario"]
        or manifest["operator_semantics_version"] != case["bindings"]["semantics"]
        or manifest["implementation_plan_sha256"] != case["bindings"]["implementation"]
        or model["execution_mode"] != "saved_scenario"
        or model.get("external_inputs")
    ):
        raise Stop("trial_binding_changed")
    excel = compare(
        manifest,
        case["trace"],
        model,
        case["oracle"],
        case["addresses"],
        case["formulas"],
        case["names"],
        case["specs"],
        case["tolerances"],
        case["implementation"],
    )
    differences = independent_mismatches(case["independent"], model, case["tolerances"])
    if differences:
        return excel | {
            "status": "fail",
            "excel_comparison": excel,
            "independent_mismatches": differences,
        }
    return excel
