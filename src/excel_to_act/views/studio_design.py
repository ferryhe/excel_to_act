"""Build a design input from a checked continuation and its approved target selection."""

import hmac
import json
from pathlib import Path

import pydantic_core

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.design import _STATIC_ARTIFACTS, _validate_design_content
from excel_to_act.steps.step3.input_boundary import confirmed_boundary_reference, _variable_coordinates
from excel_to_act.steps.step3.tools.interface import _artifact_path


def design_path(root: Path, manifest: dict) -> Path:
    revision = (manifest.get("input_boundary") or {}).get("revision")
    return root / "studio-work" / f"boundary-{revision}-design.json"


def execution_plan(root, body, manifest_sha, key):
    from excel_to_act.steps.step3.design import _design_markdown
    from excel_to_act.steps.step3.execution_design import (
        execution_context, execution_settings, validate_execution_plan,
    )

    root, manifest = workflow.load_workflow(root)
    workflow._require_upstream_writable(manifest)
    revision = workflow.current_revision(manifest, 3)
    action = body.get("action")
    if not revision or action not in ("open", "preview", "confirm"):
        raise ValueError("Open a current design and choose an execution plan operation.")
    artifact = revision["artifact"]
    content = _artifact_path(root, artifact["json"]).read_bytes()
    if (workflow.hash_bytes(content) != artifact["json_sha256"]
            or workflow.hash_file(_artifact_path(root, artifact["md"])) != artifact["md_sha256"]):
        raise ValueError("The current design report changed. Reload the workflow.")
    report = json.loads(content)
    if report.get("schema_version") != "step3.analysis_design.v1":
        raise ValueError("Submit the design before editing its execution plan.")
    number = revision["revision"]
    context = execution_context(report)
    settings = report["design"].get("execution_plan")
    if action == "open":
        response = {"revision": number, "context": context, "saved": settings is not None,
                    "plan": report.get("execution_plan")}
        try:
            response["settings"] = settings if settings is not None else execution_settings(context)
        except ValueError as exc:
            response["error"] = str(exc)
            response["settings"] = {"order": sorted(context["objects"]),
                                    "partitions": [{"id": "main", "device": "cpu",
                                                    "objects": sorted(context["objects"])}]}
        return response

    workflow.require_stage_approved(root, 2)
    stale = workflow._revision_staleness(root, manifest, 3, revision)
    if manifest.get("input_boundary_required") or report.get("input_boundary_reference"):
        stale.extend(workflow._final_design_boundary_staleness(root, manifest, report))
    if stale:
        raise ValueError("Design evidence changed. Refresh before previewing: " + "; ".join(stale))
    proposed = body.get("settings")
    plan = validate_execution_plan(context, proposed)
    if proposed == settings:
        raise ValueError("This execution plan already belongs to the current design.")
    impact = {"old_decisions": bool(revision.get("decisions")),
              "classification": (manifest.get("calculation_plan") or {}).get("revision"),
              "generation": (workflow.current_revision(manifest, 4) or {}).get("revision"),
              "reconciliation": (workflow.current_revision(manifest, 5) or {}).get("revision"),
              "delivery": bool(manifest.get("delivery"))}
    report["design"]["execution_plan"] = proposed
    report["execution_plan"] = plan
    report["status"] = "ready_for_review"
    bound = report.get("input_boundary_reference")
    boundary_path = Path(bound["artifact"]["json"]).as_posix() if bound else ""
    markdown = _design_markdown(report, boundary_link="../../" + boundary_path if boundary_path else None)
    proof = hmac.digest(key, workflow.json_bytes([
        str(root), manifest_sha, body["fingerprint"], body["version"], number,
        artifact["json_sha256"], artifact["md_sha256"],
        workflow.hash_bytes(workflow.json_bytes(report)), workflow.hash_bytes(markdown.encode("utf-8")),
    ]), "sha256").hex()
    if action == "preview":
        return {"revision": number, "plan": plan, "impact": impact, "preview": proof}
    token = body.get("preview")
    if not isinstance(token, str) or not token.isascii() or not hmac.compare_digest(token, proof):
        raise ValueError("The execution plan preview changed. Preview again before confirming.")
    saved = workflow.append_stage_artifact(root, 3, "analysis_design.json", report, markdown,
                                           revises=revision, expected_manifest=manifest_sha)
    return {"revision": saved["revision"], "artifact": saved["artifact"]}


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
