"""Build a read-only snapshot of the workflow and an editable copy of its Step 3 design."""

from __future__ import annotations

import json
import re
from importlib.resources import files
from pathlib import Path
from typing import Any

from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.calculation_plan import (
    batch_order_from_plan, batch_order_upstream_current, classified_ontology, plan_status,
)
from excel_to_act.steps.step3.tools.interface import _artifact_path


_DESIGN_REPORT = "step3.analysis_design.v1"
_SOURCE_KEYS = ("source_id", "run_id", "workbook_sha256")


def _stage_snapshot(
    root: Path, state: dict[str, Any], revision: dict[str, Any] | None,
    *, verified_pair: dict[str, bytes] | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    view = {**state, "markdown": "", "jsonPath": "", "mdPath": "",
            "jsonSha256": "", "mdSha256": "", "schemaVersion": ""}
    report = {}
    if revision is None:
        return view, report
    artifact = revision["artifact"]
    for kind in ("json", "md"):
        try:
            path = _artifact_path(root, artifact[kind])
            if verified_pair is None:
                content = path.read_bytes()
                digest = conversion.hash_bytes(content)
                if digest != artifact[f"{kind}_sha256"]:
                    raise ValueError("digest differs from the saved revision")
            else:
                content = verified_pair[kind]
                digest = artifact[f"{kind}_sha256"]
            if kind == "json":
                payload = json.loads(content)
                if not isinstance(payload, dict):
                    raise ValueError("report must be a JSON object")
                report = payload
                view["schemaVersion"] = report.get("schema_version", "")
            else:
                view["markdown"] = content.decode("utf-8")
            view[f"{kind}Path"] = str(path)
            view[f"{kind}Sha256"] = digest
        except (OSError, ValueError, KeyError) as exc:
            view["status"] = "stale"
            view["reasons"] = [*view.get("reasons", []), f"Unable to verify {kind} artifact: {exc}"]
    return view, report


def _preview_targets(saved: list[dict], proposed: Any, ontology: ModelOntology) -> list[dict]:
    if not isinstance(proposed, list) or any(
        not isinstance(target, dict) or not isinstance(target.get("target_id"), str) for target in proposed
    ):
        raise ValueError("External Step 3 preview needs valid output targets")
    by_id = {target["target_id"]: target for target in proposed}
    if (len(by_id) != len(proposed) or by_id.keys() != {target["target_id"] for target in saved}
            or by_id.keys() != ontology.outputs.keys()):
        raise ValueError("External Step 3 preview has different output IDs from the saved design")
    text_fields = {"label", "module", "definition"}
    annotations = text_fields | {"units"}
    paired_fields = {"selector": None, "result_order": None, "shape": None, "axes": [],
                     "start_cells": [], "value_type": None, "unit": None}
    result = []
    for target in saved:
        target_id = target["target_id"]
        edited = by_id[target_id]
        output = ontology.outputs[target_id]
        if ({key: value for key, value in edited.items() if key not in annotations}
                != {key: value for key, value in target.items() if key not in annotations}
                or any(getattr(output, key) != edited.get("units" if key == "unit" else key, default)
                       for key, default in paired_fields.items())):
            raise ValueError(f"External Step 3 preview has incompatible output binding for {target_id}")
        if any(not isinstance(edited[key], str) or not edited[key].strip() for key in text_fields & edited.keys()):
            raise ValueError(f"External Step 3 preview has invalid output definitions for {target_id}")
        result.append(edited)
    return result


def _step3_snapshot(
    report: dict[str, Any], stage: dict[str, Any], source: dict[str, Any], external: Path | None,
    *, validated: set | None = None,
) -> dict[str, Any]:
    view = {"design": None, "designDraft": None, "analysisPath": "",
            "ontology": None, "ontologyProvenance": None}
    if report.get("schema_version") != _DESIGN_REPORT:
        if external is not None:
            raise ValueError("External ontology requires a verified Step 3 design report")
        return view

    identity = {key: report["source"].get(key) for key in _SOURCE_KEYS}
    if any(identity[key] != source.get(key) for key in _SOURCE_KEYS):
        raise ValueError("Step 3 design source differs from the workflow source")
    analysis = report["analysis"]
    plan_hash = analysis["artifacts"].get("semantic_plan", {}).get("sha256")
    design = report["design"]
    model = report.get("ontology")
    if isinstance(model, dict) and model.get("schema_version") == "step3.ontology.v1":
        model = None
    provenance = None
    preview_design = None
    if external is not None:
        path = external.expanduser().resolve()
        content = path.read_bytes()
        candidate = json.loads(content)
        if not isinstance(candidate, dict):
            raise ValueError("External ontology must be a JSON object")
        kind = "external"
        if candidate.get("schema_version") == _DESIGN_REPORT:
            if (candidate.get("status") != "preview"
                    or not isinstance(candidate.get("design"), dict)
                    or not isinstance(candidate.get("source"), dict)
                    or any(candidate["source"].get(key) != value for key, value in identity.items())
                    or candidate.get("binding_sha256") != report.get("binding_sha256")):
                raise ValueError("External Step 3 preview does not match the workflow design binding")
            preview_design = candidate["design"]
            candidate = candidate.get("ontology")
            kind = "external-preview"
        elif model is not None:
            raise ValueError("Step 3 already has an embedded ontology. Supply a Step 3 preview to reopen a draft.")
        model = candidate
        provenance = {"kind": kind, "path": str(path), "sha256": conversion.hash_bytes(content)}
    elif model is not None:
        provenance = {"kind": "embedded", "path": stage["jsonPath"], "sha256": stage["jsonSha256"]}

    if provenance is not None:
        binding = (provenance["path"], provenance["sha256"], identity["workbook_sha256"], plan_hash)
        if preview_design is not None or validated is None or binding not in validated:
            ontology = ModelOntology.model_validate(model)
            if (ontology.source_sha256 != identity["workbook_sha256"]
                    or ontology.semantic_plan_sha256 != plan_hash):
                raise ValueError("Ontology workbook or semantic plan hash differs from the Step 3 design")
            if validated is not None:
                validated.clear()
                validated.add(binding)
        if preview_design is not None:
            targets = _preview_targets(design["targets"], preview_design.get("targets"), ontology)
            design = {**design, "targets": targets}
            if "object_model" in preview_design:
                if not isinstance(preview_design["object_model"], dict):
                    raise ValueError("External Step 3 preview has an invalid object model")
                design["object_model"] = preview_design["object_model"]
    draft = {**design, "schema_version": "step3.analysis_design.input.v1",
             "source": {**identity, "binding_sha256": report["binding_sha256"]}, "analysis": analysis}
    return {"design": design, "designDraft": draft, "analysisPath": analysis.get("path", ""),
            "ontology": model, "ontologyProvenance": provenance}


def _reports_only_status(manifest: dict[str, Any], origin: str) -> dict[str, Any]:
    if origin == "attached":
        raise ValueError("Reports-only Studio requires a native or legacy workflow")
    stages = []
    for stage in conversion.STAGES if origin == "legacy" else conversion.V2_STAGES:
        revision = conversion.current_revision(manifest, stage)
        stages.append({"stage": stage, "revision": revision["revision"] if revision else None,
                       "status": "unverified" if revision else "pending",
                       "reasons": [] if revision else ["artifact not produced"]})
    if origin == "legacy":
        stages[5]["meaning"] = "saved final report"
    else:
        stages[5]["meaning"] = "package candidate and internal delivery"
        stages[6]["meaning"] = "final conversion report"

    boundary = None
    pointer = manifest.get("input_boundary")
    if isinstance(pointer, dict):
        revision = conversion._input_boundary_revision(manifest)
        boundary = {"stage": 3, "revision": pointer.get("revision"),
                    "boundary_sha256": pointer.get("boundary_sha256"),
                    "status": "unverified" if revision else "stale",
                    "reasons": [] if revision else ["input boundary pointer does not match its saved revision"]}
    return {"stages": stages, "input_boundary": boundary, "source": manifest.get("source"),
            "mode": manifest.get("mode", "production"), "next_permitted_stage": None}


def _scenario_availability(report):
    if report.get("schema_version") == "step3.input_boundary.v1":
        sample = report.get("sample_boundary") or {}
        if not sample.get("request_cases"):
            return "absent"
        return "available" if sample.get("matrix_cases") else "unknown"
    domain = ((report.get("design") or {}).get("tool_interface") or {}).get("support_domain") or {}
    available = bool(report.get("input_boundary_reference") and domain.get("status") == "exact_cases"
                     and domain.get("cases"))
    return "available" if available else "absent"


def _snapshot(workflow: Path, ontology: Path | None, *, reports_only: bool = False,
              live: bool = False, include_batch_order: bool = True) -> dict[str, Any]:
    root = workflow.expanduser().resolve()
    manifest_path = root / conversion.MANIFEST_NAME
    manifest_hash = conversion.hash_file(manifest_path)
    _, manifest = conversion.load_workflow(root)
    origin = conversion.workflow_origin(manifest)
    status = _reports_only_status(manifest, origin) if reports_only else conversion.workflow_status(root)
    stages, report3 = [], {}
    reconciliation_targets = []
    boundary_root, boundary_manifest = root, manifest
    for state in status["stages"]:
        stage = state["stage"]
        evidence_root = Path(state.get("inherited_from") or root)
        revision = conversion.current_revision(manifest, stage) if state["revision"] is not None else None
        view, report = _stage_snapshot(evidence_root, state, revision)
        if live and report:
            view["reportStatus"] = report.get("status")
            if stage == 4:
                reconciliation_targets = report.get("target_names") or []
                view["caseCount"] = report.get("verified_request_variant_count", 0)
                if report.get("code_statistics"):
                    view["codeStatistics"] = report["code_statistics"]
                view["batchModel"] = (view["caseCount"] or 0) >= 2 and (
                    "axes" in (report.get("calculation_plan") or {}).get("summary", {}))
            if stage == 5 and origin == "native":
                view["baselineOnly"] = bool(conversion._variation_gap(manifest, report))
                if report.get("schema_version") == "step5.validation_report.v1" and view["status"] != "stale":
                    view["reconciliation"] = {"cases": [item["case_id"] for item in report.get("cases", []) or []
                                                         if isinstance(item, dict) and isinstance(item.get("case_id"), str)],
                                              "targets": reconciliation_targets}
                if report.get("execution_mode") == "exact_cases":
                    counts = report.get("compared") or {}
                    coverage = report.get("branch_coverage") or {}
                    view["comparison"] = {"cases": counts.get("exact_cases"),
                                          "outputs": counts.get("named_targets"),
                                          "formulas": counts.get("active_formula_members"),
                                          "differences": report.get("mismatch_count"),
                                          "covered": coverage.get("covered"), "outcomes": coverage.get("outcomes")}
                    scope = report.get("output_scope")
                    if (view["mdSha256"] and isinstance(scope, dict)
                            and scope.get("schema_version") == "step5.output_scope.v1"):
                        summary = {key: scope[key] for key in (
                            "targets", "calculation_count", "ontology_calculations", "formula_addresses",
                            "active_sites", "catalog_sites", "required_outcomes", "observed_outcomes",
                            "verified_fallbacks", "unobserved_outcomes", "supplement",
                        ) if key in scope}
                        extra = report.get("supplemental_evidence")
                        path_count = extra.get("new_branch_path_count") if isinstance(extra, dict) else None
                        if type(path_count) is int and path_count >= 0:
                            summary["new_branch_path_count"] = path_count
                        view["comparison"]["outputScope"] = summary
            if stage in (6, 7) and origin == "native":
                package = report if stage == 6 else report.get("delivery") or {}
                view["packageVersion"] = package.get("version")
            if stage == 3:
                view["boundaryOnly"] = report.get("schema_version") == "step3.input_boundary.v1"
                if view["boundaryOnly"]:
                    view["caseCount"] = (report.get("sample_boundary") or {}).get("request_case_count")
                    view["boundaryOutputs"] = [row["selector"] for row in report["target_selection"]["targets"]]
                    view["openQuestions"] = len(report.get("open_questions") or [])
                elif report.get("schema_version") == _DESIGN_REPORT:
                    view["boundaryRevision"] = (report.get("input_boundary_reference") or {}).get("revision")
                    view["boundaryOutputs"] = [row["selector"] for row in report["design"]["targets"]]
                    if isinstance(report.get("case_semantics"), list):
                        view["caseCount"] = len(report["case_semantics"])
        stages.append(view)
        if stage == 3:
            report3 = report
            if evidence_root != root and revision is not None:
                boundary_root, boundary_manifest = conversion.load_workflow(evidence_root)

    if origin == "legacy":
        state = {"stage": 7, "status": "unavailable", "revision": None,
                 "reasons": ["This six-stage workflow saved its final report at Step 6."]}
        stages.append(_stage_snapshot(root, state, None)[0])
    boundary, boundary_report = status.get("input_boundary"), {}
    if boundary_root != root:
        boundary = conversion.input_boundary_status(boundary_root, boundary_manifest)
    if boundary is not None:
        revision = conversion._input_boundary_revision(boundary_manifest)
        # While the input boundary is the current Stage 3 report, both point to the same verified pair.
        current = conversion.current_revision(manifest, 3)
        if (revision and current and boundary_root == root and stages[2]["status"] != "stale"
                and current["artifact"] == revision["artifact"] and stages[2]["jsonSha256"]):
            boundary_report = report3
            boundary = {**boundary, **{k: stages[2][k] for k in
                        ("markdown", "jsonPath", "mdPath", "jsonSha256", "mdSha256", "schemaVersion")}}
        else:
            boundary, boundary_report = _stage_snapshot(boundary_root, boundary, revision)
        if live and boundary["status"] != "stale":
            boundary["caseCount"] = (boundary_report.get("sample_boundary") or {}).get("request_case_count")
            boundary["boundaryOutputs"] = [row["selector"] for row in
                                           boundary_report.get("target_selection", {}).get("targets", [])]

    source = status["source"] or {}
    workbook_name = Path(source.get("workbook_path") or "").name
    design = _step3_snapshot(report3, stages[2], source, ontology)
    data = {"title": workbook_name or root.name, "workflow": str(root), "origin": origin,
            "mode": status["mode"], "source": {key: source.get(key) for key in (*_SOURCE_KEYS, "workbook_path")},
            "stages": stages, "nextPermittedStage": status["next_permitted_stage"],
            "inputBoundary": boundary, "reportsOnly": reports_only,
            "activeDelivery": None if reports_only else status.get("active_delivery") is not None, **design}
    if origin == "native":
        pair = {"json": b"", "md": b""}
        state = plan_status(root, manifest, stages[2]["status"], payloads=pair)
        pointer = manifest.get("calculation_plan") if state["status"] == "pass" else None
        data["calculation"], plan = _stage_snapshot(root, state, pointer, verified_pair=pair)
        if (data["calculation"]["status"] == "pass" and state["summary"].get("classified_ontology")
                and (data["ontologyProvenance"] or {}).get("kind") == "embedded"):
            # Reuse the already validated Step 3 graph instead of decoding another large copy.
            data["ontology"] = classified_ontology(data["ontology"], plan)
            data["ontologyProvenance"].update(classificationRevision=pointer["revision"],
                                              classificationSha256=pointer["artifact"]["ontology_sha256"])
        if data["nextPermittedStage"] == 4 and state["status"] != "pass":
            data["nextPermittedStage"] = 0
    if not live:
        data["fingerprint"] = conversion.hash_bytes(conversion.json_bytes([manifest_hash, data]))
    if origin == "native" and include_batch_order:
        calculation = data["calculation"]
        # Suggestion packets bind the saved snapshot, so derived display data follows the fingerprint.
        calculation["batchOrder"] = batch_order_from_plan(
            calculation, pointer, plan, check_upstream=lambda: batch_order_upstream_current(
                root, manifest, report3, stages=stages, boundary=boundary))
    if conversion.hash_file(manifest_path) != manifest_hash:
        raise ValueError("Workflow changed while the snapshot was being built")

    for state, report in ((stages[2], report3), (boundary, boundary_report)):
        if state and state.get("jsonSha256") and report:
            state["scenarioAvailability"] = _scenario_availability(report)

    if not live:
        from excel_to_act.workbench.evidence import workflow_workspace

        data["workspace"] = workflow_workspace(root, manifest, data)
    return data


def build_studio(
    workflow: Path, out: Path, ontology: Path | None = None, suggestions: Path | None = None,
    *, reports_only: bool = False,
) -> dict[str, Any]:
    """Write a self-contained HTML file without replacing an existing file."""
    out = out.expanduser().absolute()
    if out.suffix.lower() != ".html":
        raise ValueError("Studio output must have an .html extension")
    if out.exists() or out.is_symlink():
        raise FileExistsError(f"Studio output already exists: {out}")
    data = _snapshot(workflow, ontology, reports_only=reports_only)
    if data["origin"] == "native":
        from excel_to_act.steps.calculation_execution import unavailable

        model = data["stages"][3]
        approvals = [model.get(role) or {} for role in ("agent", "human", "typesafe", "delegate")]
        evidence_time = None
        if model["status"] in ("approved", "simulated_approved") and model["jsonSha256"]:
            evidence_time = max(
                (
                    item["recorded_at"]
                    for item in approvals
                    if item.get("decision") == "approve" and item.get("recorded_at")
                ),
                default=None,
            )
        data["executionAdvice"] = unavailable("offline", evidence_time=evidence_time)
    if suggestions is not None:
        packet = conversion.read_json(suggestions.expanduser())
        if (not isinstance(packet, dict) or packet.get("schema_version") != "studio.suggestions.v1"
                or not isinstance(packet.get("suggestions"), list)):
            raise ValueError("Expected a studio.suggestions.v1 packet with a suggestions list")
        if packet.get("fingerprint") != data["fingerprint"]:
            raise ValueError("Suggestions do not match the workflow snapshot fingerprint")
        data["suggestionPacket"] = packet
    html = render_studio(data)
    out.parent.mkdir(parents=True, exist_ok=True)
    stream = out.open("x", encoding="utf-8", newline="\n")
    try:
        with stream:
            stream.write(html)
    except OSError:
        out.unlink(missing_ok=True)
        raise
    return {"status": "pass", "path": str(out), "stages": len(data["stages"]) + int("calculation" in data),
            "ontology": data["ontology"] is not None}


def render_studio(data: dict[str, Any]) -> str:
    assets = files("excel_to_act.views")
    template = assets.joinpath("studio.html").read_text(encoding="utf-8")
    live = "live" in data
    if live:
        template = template.replace("default-src 'none'", "default-src 'none'; connect-src 'self'")
    replacements = {
        "__STUDIO_DATA__": json.dumps(data, ensure_ascii=not live, allow_nan=False,
                                      separators=(",", ":") if live else None).replace("<", "\\u003c"),
        "__STUDIO_CSS__": assets.joinpath("studio.css").read_text(encoding="utf-8"),
        "__STUDIO_JS__": assets.joinpath("studio.js").read_text(encoding="utf-8"),
    }
    return re.sub("|".join(replacements), lambda match: replacements[match[0]], template)
