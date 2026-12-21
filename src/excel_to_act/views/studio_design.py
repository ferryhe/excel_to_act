"""Build a design input from a checked continuation and its approved target selection."""

import json
from pathlib import Path

import pydantic_core

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.design import _STATIC_ARTIFACTS, _validate_design_content
from excel_to_act.steps.step3.input_boundary import confirmed_boundary_reference, _variable_coordinates


def design_path(root: Path, manifest: dict) -> Path:
    revision = (manifest.get("input_boundary") or {}).get("revision")
    return root / "studio-work" / f"boundary-{revision}-design.json"


def prepare_design(root: Path, analysis: Path, destination: Path | None = None) -> Path:
    _, manifest = workflow.load_workflow(root)
    _, boundary_path, _ = confirmed_boundary_reference(root, manifest)
    boundary = workflow.read_json(boundary_path)
    selection = boundary["target_selection"]
    scenario = selection["scenario"]
    if scenario.get("overrides"):
        raise ValueError("自动起草仅支持工作簿已保存的情景，不能忽略已确认的输入覆盖。")
    context = workflow.read_json(analysis / "analysis.json")
    source = {k: manifest["source"][k] for k in ("source_id", "run_id", "workbook_sha256")}
    refs = {}
    for name, filename in {**_STATIC_ARTIFACTS, "semantic_plan": "semantic_plan.json",
                           "semantic_check": "semantic_check.json"}.items():
        path = analysis / filename
        refs[name] = {"path": str(path), "sha256": workflow.hash_file(path)}
        if name.startswith("semantic_"):
            md = path.with_suffix(".md")
            refs[name].update(md_path=str(md), md_sha256=workflow.hash_file(md))
    primary = {
        item["variable_id"]: {"boundary_variable_id": item["variable_id"],
                              "source_cells": [cell for _, cell in _variable_coordinates(item)]}
        for item in boundary["variables"] if item["role"] == "source_raw"
    }
    design = {
        "schema_version": "step3.analysis_design.input.v1",
        "source": {**source, "binding_sha256": context["binding_sha256"]},
        "analysis": {"path": str(analysis), "artifacts": refs},
        "scope": {"boundary": "Confirmed targets and their dependencies in the saved workbook scenario."},
        "semantic_mapping_required": True,
        "targets": selection["targets"],
        "scenarios": [{"scenario_id": scenario["scenario_id"], "scenario_sha256": scenario["scenario_sha256"],
                       "primary_inputs": primary,
                       "input_overrides": []}],
        "validation_plan": [{"case_id": scenario["scenario_id"], "status": "planned",
                             "scope": "Reconcile the requested outputs against native Excel before delivery.",
                             "compare": [t["target_id"] for t in selection["targets"]]}],
    }
    _validate_design_content(design)
    destination = destination or design_path(root, manifest)
    workflow._atomic_write(destination, workflow.json_bytes(design))
    return destination


def load_ontology_preview(root: Path, manifest: dict, stage: dict):
    design = design_path(root, manifest)
    pointer = design.with_suffix(".preview.json")
    if not pointer.is_file() or workflow.upstream_revision_changes(manifest, workflow.current_revision(manifest, 3)):
        return None
    ref = workflow.read_json(pointer)
    path = Path(ref["path"]).resolve()
    if not path.is_relative_to(design.parent) or ref["design"] != workflow.hash_file(design):
        raise ValueError("Design preview changed")
    content = path.read_bytes()
    if ref["sha256"] != workflow.hash_bytes(content):
        raise ValueError("Design preview changed")
    try:
        report = pydantic_core.from_json(content)
    except (AttributeError, ValueError):
        report = json.loads(content.decode("utf-8"))
    boundary = report["input_boundary_reference"]
    if (report["status"] != "preview" or not report.get("ontology") or boundary["revision"] != stage["revision"]
            or boundary["artifact"]["json_sha256"] != stage["jsonSha256"]
            or boundary["artifact"]["md_sha256"] != stage["mdSha256"]):
        raise ValueError("Boundary changed")
    return report, ref
