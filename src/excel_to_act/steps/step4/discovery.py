"""Discover the formula-text dependency closure for an approved Stage 3 target set."""

from __future__ import annotations

import json
from collections import Counter
from pathlib import Path
import os
import shutil
from typing import Any


from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.conversion_workflow import hash_file, load_workflow, read_json, require_stage_approved
from excel_to_act.steps.step3.calculation import (
    OPERATOR_SEMANTICS_VERSION, CellRange, FormulaEvaluator, _json_value, _parse_reference,
)
from excel_to_act.steps.step4.external_inputs import (
    _addresses,
    load_current_external_bundle,
)


def _write(path: Path, payload: bytes) -> None:
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_bytes(payload)
    os.replace(temporary, path)


def _cell_key(address: str) -> str:
    reference = _parse_reference(address, "")
    if reference is None or not reference.single or not reference.sheet:
        raise ValueError(f"trace member is not a qualified source cell: {address}")
    from openpyxl.utils.cell import get_column_letter
    return f"{reference.sheet.casefold()}!{get_column_letter(reference.min_col)}{reference.min_row}"


def _record_external_override(overrides: dict[str, dict[str, Any]], address: str,
                              record: dict[str, Any]) -> None:
    """Store an approved formula cut using the same key form as trace membership."""
    key = _cell_key(address)
    if key in overrides:
        raise ValueError(f"captured external formula member is duplicated: {address}")
    overrides[key] = record


def _declared_source_addresses(context: dict[str, Any]) -> set[str]:
    """Expand only source literals declared by the accepted catalog and semantic plan."""
    result: set[str] = set()

    def add_extent(record: Any, *, default_sheet: str | None = None) -> None:
        if not isinstance(record, dict):
            return
        if isinstance(record.get("ref"), str):
            extent = record["ref"]
        elif isinstance(record.get("range"), str):
            extent = f"{record.get('sheet', default_sheet)}!{record['range']}"
        else:
            return
        parsed = _parse_reference(extent, "")
        if parsed is None or not parsed.sheet:
            raise ValueError(f"accepted source extent is not a finite qualified range: {extent}")
        result.update(_cell_key(address) for address in _addresses(extent))

    catalog = context["catalog"]
    for record in catalog.get("variables", []):
        if isinstance(record, dict) and record.get("role") in {"raw_business_input", "formula_derived_external"}:
            for extent in record.get("source_extents", []):
                add_extent(extent)
    for field in ("axis_metadata", "source_records"):
        for record in catalog.get(field, []):
            if isinstance(record, dict):
                for extent in record.get("source_extents", []):
                    add_extent(extent)
    for record in context["semantic_plan"].get("variables", {}).values():
        if isinstance(record, dict) and record.get("role") in {"raw", "external"}:
            for extent in record.get("source_extents", []):
                add_extent(extent)
        initial = record.get("initial_condition") if isinstance(record, dict) else None
        if isinstance(initial, dict) and isinstance(initial.get("seed_ref"), str):
            add_extent({"ref": initial["seed_ref"]})
    for record in catalog.get("source_records", []):
        if isinstance(record, dict) and record.get("classification") in {"adapter_metadata", "source_constant"}:
            for extent in record.get("source_extents", []):
                add_extent(extent)
    return result


def _approved_stored_empty_addresses(source_path: Path, source_hash: str,
                                     model_scope: dict[str, Any],
                                     candidate_trace: dict[str, Any]) -> set[str]:
    """Accept only traced single-cell blanks explicitly fenced by the approved scope."""
    scoped_cells: set[str] = set()
    for region in model_scope.get("allowed_regions", []):
        if not isinstance(region, dict) or not isinstance(region.get("source_ref"), str):
            continue
        reference = _parse_reference(region["source_ref"], "")
        if reference is not None and reference.single and reference.sheet:
            scoped_cells.add(_cell_key(region["source_ref"]))

    traced_candidates: set[str] = set()
    for unknown in candidate_trace.get("unknowns", []):
        if (not isinstance(unknown, dict)
                or unknown.get("category") != "unrepresented_source_coordinate"
                or not isinstance(unknown.get("evidence"), str)):
            continue
        try:
            key = _cell_key(unknown["evidence"])
        except ValueError:
            continue
        if key in scoped_cells:
            traced_candidates.add(key)
    if not traced_candidates:
        return set()

    before = hash_file(source_path)
    if before != source_hash:
        raise ValueError("source workbook changed before stored-empty adapter verification")
    workbook = load_formula_workbook(source_path, keep_vba=True)
    try:
        _verify_stored_blanks(workbook, traced_candidates)
    finally:
        workbook.close()
    if hash_file(source_path) != source_hash:
        raise ValueError("source workbook changed during stored-empty adapter verification")
    return traced_candidates


def _stored_cell(workbook: Any, sheet_titles: dict[str, str], address: str) -> Any:
    reference = _parse_reference(address, "")
    if reference is None or not reference.single or reference.sheet.casefold() not in sheet_titles:
        raise ValueError(f"approved source coordinate is malformed or missing: {address}")
    return workbook[sheet_titles[reference.sheet.casefold()]]._cells.get(
        (reference.min_row, reference.min_col))


def _verify_stored_blanks(workbook: Any, addresses: set[str]) -> None:
    titles = {title.casefold(): title for title in workbook.sheetnames}
    for address in sorted(addresses):
        cell = _stored_cell(workbook, titles, address)
        if cell is None or cell.value is not None or cell.data_type == "f":
            raise ValueError(f"approved adapter blank is not a stored, formula-free blank: {address}")


def _match_saved_closure(fresh: dict[str, Any], sealed: dict[str, Any],
                         targets: list[dict[str, Any]]) -> None:
    def canonical(item: Any) -> str:
        return json.dumps(item, sort_keys=True, ensure_ascii=False, separators=(",", ":"))

    target_names = {("workbook", item["selector"].casefold(), _cell_key(item["start_cells"][0]))
                    for item in targets if len(item["start_cells"]) == 1}
    for field in ("cells", "edges", "names", "lookups", "branches", "dynamic_ranges"):
        actual, expected = fresh.get(field), sealed.get(field)
        if not isinstance(actual, list) or not isinstance(expected, list):
            raise ValueError(f"saved exact-case trace has malformed {field} closure")
        if field == "names":
            known = {(item["scope"].casefold(), item["name"].casefold()) for item in expected}
            # Discovery also resolves the requested output names. Step 3 starts directly at their cells.
            actual = [item for item in actual if
                      (item["scope"].casefold(), item["name"].casefold()) in known
                      or (item["scope"].casefold(), item["name"].casefold(),
                          _cell_key(item.get("destination") or item["definition"])) not in target_names]
        elif field == "lookups" and not any("matched_index" in item for item in expected):
            # Older MATCH traces recorded the range and result cell without the selected index.
            actual = [{k: v for k, v in item.items() if k not in {"matched_index", "matched_row"}}
                      if item.get("function") == "MATCH" else item for item in actual]
        elif field == "dynamic_ranges" and not any("site" in item for item in expected):
            # Older unaffected exact cases did not identify the source call occurrence.
            actual = [{key: value for key, value in item.items() if key != "site"} for item in actual]
        if Counter(map(canonical, actual)) != Counter(map(canonical, expected)):
            raise ValueError(f"fresh discovery differs from the saved exact-case {field} closure")


def _bound_saved_matrix(context):
    from excel_to_act.steps.step3.exact_cases import load_bound_case, trace_calculation_version, verify_case_semantic_pair

    design = context["stage3"]["design"]
    domain = (design.get("tool_interface") or {}).get("support_domain", {})
    sample = context["catalog"].get("sample_boundary") or {}
    matrix = sample.get("matrix_cases")
    if (domain.get("status") != "exact_cases" or domain.get("trace_binding") != "post_discovery"
            or not matrix or context.get("boundaries")):
        return None
    cases = domain["cases"]
    if (len(cases) != len(matrix) or [case["public_request"] for case in cases] != sample["request_cases"]
            or matrix[0] != {"id": "saved", "kind": "baseline"}):
        raise ValueError("saved exact-case matrix differs from the confirmed request order")
    case = cases[0]
    source_path, source_hash = context["source_path"], context["source_sha256"]
    boundary_path = context["catalog_path"]
    boundary_hash = hash_file(boundary_path)
    if boundary_hash != context["catalog_artifact"]["json_sha256"]:
        raise ValueError("saved exact-case input boundary is stale")
    plan, profile, nested = verify_case_semantic_pair(case, source_hash, boundary_hash)
    identity, sealed, evidence = load_bound_case(nested["case_manifest"], "saved", source_path, boundary_path)
    if (identity != plan["case_identity"]
            or plan.get("binding_sha256") != context["semantic_plan"].get("binding_sha256")
            or profile.get("inventory") != context["candidate_profile"].get("inventory")):
        raise ValueError("saved exact-case plan does not bind the current source, analysis or request")
    return {"cases": cases, "plan": plan, "profile": profile, "trace": sealed, "evidence": evidence,
            "legacy_calculation": trace_calculation_version(sealed) == 1}


def _exact_matrix_baseline(context: dict[str, Any], fresh_trace: dict[str, Any], *,
                           include_ontology: bool = False, bound=None) -> dict[str, Any] | None:
    """Check the fresh discovery against the saved case and its reviewed mappings."""
    from excel_to_act.steps.step3.exact_cases import _digest, _ref
    from excel_to_act.steps.step3.objects import ObjectAnalysis
    from excel_to_act.steps.step4.modular_compiler import validate_family_coverage

    bound = _bound_saved_matrix(context) if bound is None else bound
    if bound is None:
        return None
    plan, profile, sealed = bound["plan"], bound["profile"], bound["trace"]
    design = context["stage3"]["design"]
    source_path, source_hash = context["source_path"], context["source_sha256"]
    if fresh_trace.get("source_sha256") != source_hash:
        raise ValueError("saved exact-case plan does not bind the current source, analysis or request")
    targets = design["targets"]
    confirmed_targets = context["catalog"]["target_selection"]["targets"]
    fields = ("selector", "shape", "result_order", "start_cells", "target_id")
    if ([tuple(item[key] for key in fields) for item in targets]
            != [tuple(item[key] for key in fields) for item in confirmed_targets]):
        raise ValueError("saved exact-case targets differ from the confirmed source coordinates")
    _match_saved_closure(fresh_trace, sealed, confirmed_targets)
    validate_family_coverage(plan, profile, fresh_trace)

    allowed = _declared_source_addresses(context)
    candidate = context["candidate_trace"]
    scope = context["evidence_paths"].get("model_scope")
    if scope is not None:
        allowed.update(_approved_stored_empty_addresses(source_path, source_hash, read_json(scope[0]), candidate))
    unrepresented = {_cell_key(item["evidence"]) for item in candidate.get("unknowns", [])
                     if item.get("category") == "unrepresented_source_coordinate"}
    request = {_cell_key(item["qualified_address"]): item["value"]
               for item in bound["evidence"]["raw_request"]["input_overrides"]}
    blanks = set()
    for cell in fresh_trace["cells"]:
        if cell["role"] != "source_value":
            continue
        key = _cell_key(cell["address"])
        if key not in allowed:
            if key not in unrepresented or key in request or "value" not in cell or cell["value"] is not None:
                raise ValueError(f"active source read is outside the accepted boundary: {cell['address']}")
            blanks.add(key)
    from excel_to_act.steps.step4.modular_runtime import excel_serial

    workbook = load_formula_workbook(source_path, date_serials=True)
    try:
        titles = {title.casefold(): title for title in workbook.sheetnames}
        for address, value in request.items():
            cell = _stored_cell(workbook, titles, address)
            if (cell is None or cell.data_type == "f"
                    or _digest(excel_serial(cell.value, workbook.epoch)) != _digest(value)):
                raise ValueError(f"saved exact-case request differs from the stored input: {address}")
        _verify_stored_blanks(workbook, blanks)
    finally:
        workbook.close()
    if hash_file(source_path) != source_hash:
        raise ValueError("source workbook changed during saved exact-case verification")

    result = {"plan": plan, "profile": profile, "trace": sealed, "blank_addresses": blanks,
              "legacy_calculation": bound["legacy_calculation"]}
    if include_ontology:
        static_plan = context["semantic_plan"]
        objects = ObjectAnalysis(static_plan, design)
        observed = set()
        for index, entry in enumerate(bound["cases"]):
            case_plan, trace = (plan, sealed) if index == 0 else (
                read_json(_ref(entry["plan"], "exact-case plan")[0]),
                read_json(_ref(entry["trace"], "exact-case trace")[0]))
            objects._extend_families(trace, case_plan)
            observed.update(_cell_key(cell["address"]) for cell in trace["cells"]
                            if cell["role"] == "calculated_formula")
        result.update(ontology_plan={**static_plan, "variables": objects.variables,
                                     "source_mappings": objects.mappings}, observed_formulas=observed)
    return result


def discover_active_trace(workflow_dir: Path, *, formualizer_preview: bool = False) -> dict[str, Any]:
    """Evaluate approved targets, optionally returning a read-only numerical comparison."""
    preview = None
    if formualizer_preview:
        from excel_to_act.steps.step4.numeric_preview import compare_targets, preview_result

        preview = preview_result()
    preview_targets = {}
    evaluator: FormulaEvaluator | None = None
    out: Path | None = None
    created_out = False
    stage4_root: Path | None = None
    try:
        root, manifest = load_workflow(workflow_dir)
        conversion._require_upstream_writable(manifest)
        _workflow, stage3_revision = require_stage_approved(root, 3)
        stage3_path = root / stage3_revision["artifact"]["json"]
        stage3 = read_json(stage3_path)
        design = stage3.get("design", {})
        source = manifest["source"]
        source_path = Path(source["workbook_path"]).expanduser().resolve()
        source_hash = source["workbook_sha256"]
        if preview is not None:
            preview.update(source_path=str(source_path), source_sha256=source_hash,
                           stage3_artifact_sha256=stage3_revision["artifact"]["json_sha256"])
        if not source_path.is_file() or hash_file(source_path) != source_hash:
            raise ValueError("bound source workbook is missing or changed")
        stage4_root = (root / "stage4").resolve()
        if stage4_root.is_relative_to(source_path.parent) or source_path.is_relative_to(stage4_root):
            raise ValueError("Step 4 discovery output must stay outside the source workbook directory")
        targets = design.get("targets", [])
        if not targets:
            raise ValueError("approved Stage 3 design has no declared targets")

        external_context = None
        external_capture = None
        external_capture_path = None
        external_capture_file_hash = None
        candidate_trace_path = None
        candidate_trace_sha = None
        candidate_profile_path = None
        candidate_profile_sha = None
        candidate_formulae: dict[str, str] = {}
        external_overrides: dict[str, dict[str, Any]] = {}
        allowed_source_values: set[str] = set()
        if stage3.get("design", {}).get("semantic_mapping_required") is True:
            external_context, external_capture, external_capture_path, external_capture_file_hash = (
                load_current_external_bundle(root, allow_no_capture=True))
            if external_context["stage3_revision"]["artifact"]["json_sha256"] != stage3_revision["artifact"]["json_sha256"]:
                raise ValueError("candidate evidence differs from the current approved Stage 3 design")
            candidate_trace = external_context["candidate_trace"]
            candidate_profile_path, candidate_profile_sha = external_context["evidence_paths"]["candidate_profile"]
            candidate_trace_path, candidate_trace_sha = external_context["evidence_paths"]["candidate_trace"]
            if (candidate_trace.get("source_sha256") != source_hash
                    or hash_file(candidate_trace_path) != candidate_trace_sha
                    or hash_file(candidate_profile_path) != candidate_profile_sha):
                raise ValueError("approved static candidate trace/profile is stale or bound to another source")
            for record in candidate_trace.get("cells", []):
                if not isinstance(record, dict) or record.get("role") != "calculated_formula":
                    continue
                address, formula = record.get("address"), record.get("formula")
                if not isinstance(address, str) or not isinstance(formula, str):
                    raise ValueError("static candidate trace contains a malformed formula member")
                key = _cell_key(address)
                if key in candidate_formulae:
                    raise ValueError(f"static candidate trace duplicates a formula member: {address}")
                candidate_formulae[key] = formula
            if not candidate_formulae:
                raise ValueError("approved static candidate trace contains no formula members")

            if external_capture is not None:
                formula_by_address = {_cell_key(item["address"]): item
                                      for item in external_capture["formula_cut_members"]}
                for boundary in external_context["boundaries"]:
                    variable_id = boundary["boundary_variable_id"]
                    values = external_capture["external_values"].get(variable_id)
                    addresses = _addresses(boundary["source_range"])
                    if not isinstance(values, list) or len(values) != len(addresses):
                        raise ValueError(f"captured external input has an invalid vector shape: {variable_id}")
                    for index, address in enumerate(addresses):
                        key = _cell_key(address)
                        formula_record = formula_by_address.get(key)
                        if formula_record is None:
                            raise ValueError(f"captured external formula member is missing: {address}")
                        _record_external_override(external_overrides, address, {
                            "boundary_variable_id": variable_id,
                            "value": values[index],
                            "source_formula": formula_record["formula"],
                            "source_formula_sha256": formula_record["formula_sha256"],
                            "capture_artifact_sha256": external_capture_file_hash,
                        })
            allowed_source_values = _declared_source_addresses(external_context)
            scope = external_context["evidence_paths"].get("model_scope")
            if scope is not None:
                allowed_source_values.update(_approved_stored_empty_addresses(
                    source_path, source_hash, read_json(scope[0]), candidate_trace))

        bound = _bound_saved_matrix(external_context) if external_context is not None else None
        evaluator = FormulaEvaluator(source_path, external_overrides=external_overrides,
                                     legacy_calculation=bool(bound and bound["legacy_calculation"]))
        target_values: dict[str, Any] = {}
        requested_cells = 0
        for item in targets:
            selector = item.get("selector")
            if not isinstance(selector, str) or not selector:
                raise ValueError("each approved target must have a non-empty selector")
            context = item.get("sheet_context", item.get("sheet", "Main"))
            reference = _parse_reference(selector, context)
            resolved: Any = reference if reference is not None else evaluator._name(selector, context)
            if isinstance(resolved, CellRange):
                size = ((resolved.max_row - resolved.min_row + 1)
                        * (resolved.max_col - resolved.min_col + 1))
                requested_cells += size
                if requested_cells > 50_000:
                    raise ValueError("approved target ranges exceed the 50,000-cell Step 4 discovery limit")
                rows = [[evaluator.evaluate_cell(resolved.sheet, row, col, dependency=False)
                         for col in range(resolved.min_col, resolved.max_col + 1)]
                        for row in range(resolved.min_row, resolved.max_row + 1)]
                value: Any = rows[0][0] if resolved.single else rows
            else:
                value = resolved
            target_id = item.get("target_id")
            if not isinstance(target_id, str) or not target_id:
                raise ValueError("each approved target must have a target_id")
            target_values[target_id] = {"selector": selector, "result_order": item.get("result_order"),
                                        "shape": item.get("shape"), "value": _json_value(value)}
            if preview is not None:
                preview_targets[target_id] = (resolved if isinstance(resolved, CellRange) else None, value)

        if hash_file(source_path) != source_hash:
            raise ValueError("source workbook changed during Step 4 discovery")
        formula_cells = [item for item in evaluator.cells.values()
                         if item.get("role") in {"calculated_formula", "calculated_array_formula"}]
        external_cells = [item for item in evaluator.cells.values()
                          if item.get("role") == "external_boundary_input"]
        source_cells = [item for item in evaluator.cells.values() if item.get("role") == "source_value"]
        if set(_cell_key(item["address"]) for item in external_cells) - set(external_overrides):
            raise ValueError("active external boundary read is not in the approved capture")

        trace = {"schema_version": "step4.discovery_trace.v1", "source_path": str(source_path),
                 "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
                 "source_sha256": source_hash,
                 "design_sha256": stage3_revision["artifact"]["json_sha256"],
                 "external_capture_path": str(external_capture_path) if external_capture_path else None,
                 "external_capture_sha256": external_capture_file_hash,
                 "candidate_trace_path": str(candidate_trace_path) if candidate_trace_path else None,
                 "candidate_trace_sha256": candidate_trace_sha,
                 "candidate_profile_path": str(candidate_profile_path) if candidate_profile_path else None,
                 "candidate_profile_sha256": candidate_profile_sha,
                 "cells": sorted(evaluator.cells.values(), key=lambda item: item["address"]),
                 "discovery_order": list(evaluator.cells),
                 "completion_order": [evaluator._address(evaluator.sheet_names[key[0]], key[1], key[2])
                                      for key in evaluator.cache],
                 "edges": sorted(evaluator.edges.values(), key=lambda item: (item["consumer"], item["prerequisite"])),
                 "names": sorted(evaluator.names.values(), key=lambda item: (item["scope"], item["name"])),
                 "lookups": evaluator.lookups, "branches": evaluator.branches,
                 "dynamic_ranges": evaluator.dynamic_ranges,
                 "source_error_values": [item for item in evaluator.cells.values()
                                         if isinstance(item.get("value"), dict) and "excel_error" in item["value"]],
                 "targets": target_values, "formula_cache_inputs": False,
                 "native_excel_called": False,
                 "external_values_from_native_capture": (external_capture is not None
                                                         and external_capture.get("source_mode") != "rate_file"),
                 "unresolved_frontier_count": 0,
                 "candidate_formula_member_count": len(candidate_formulae) if candidate_formulae else None,
                 "active_formula_member_count": len(formula_cells),
                 "external_boundary_cell_count": len(external_cells),
                 "raw_source_cell_count": len(source_cells)}
        trace.update(evaluator.execution_path_evidence())
        if external_context is not None:
            exact = _exact_matrix_baseline(external_context, trace, bound=bound)
            for item in formula_cells:
                key = _cell_key(item["address"])
                if key not in candidate_formulae:
                    if exact is None:
                        raise ValueError(f"active formula is outside the approved static candidate set: {item['address']}")
                elif item.get("formula") != candidate_formulae[key]:
                    raise ValueError(f"active formula text differs from its approved candidate: {item['address']}")
            unbound_raw = [_cell_key(item["address"]) for item in source_cells
                           if _cell_key(item["address"]) not in allowed_source_values]
            if unbound_raw and exact is None:
                raise ValueError("active source reads are outside the accepted raw or adapter metadata boundary: "
                                 + ", ".join(unbound_raw[:8]))
        if not trace["cells"]:
            raise ValueError("approved targets did not reach any source cells")
        if preview is not None:
            comparison = compare_targets(source_path, target_values, preview_targets,
                                         external_overrides, evaluator.sheet_names)
            if hash_file(source_path) != source_hash:
                raise ValueError("source workbook changed during Formualizer preview")
            return {**preview, **comparison, "external_capture_sha256": external_capture_file_hash}
        discovery_root = stage4_root / "discovery"
        revisions = [path for path in discovery_root.glob("revision-*") if path.is_dir()] if discovery_root.exists() else []
        revision_number = max((int(path.name.removeprefix("revision-")) for path in revisions
                               if path.name.removeprefix("revision-").isdigit()), default=0) + 1
        out = discovery_root / f"revision-{revision_number:04d}"
        if not out.resolve().is_relative_to(stage4_root):
            raise ValueError("Step 4 discovery output resolves outside this workflow's Stage 4 folder")
        if out.exists():
            raise ValueError("Step 4 discovery output already exists; preserve it and retry with a clean workflow")
        out.mkdir(parents=True)
        created_out = True
        trace_path = out / "active_trace.json"
        trace_bytes = (json.dumps(trace, indent=2, sort_keys=True, ensure_ascii=False, default=str) + "\n").encode("utf-8")
        _write(trace_path, trace_bytes)
        trace_hash = hash_file(trace_path)
        payload = {"schema_version": "step4.discovery.v1", "tool": "step4.discover", "status": "pass",
                   "workflow": str(root), "source_sha256": source_hash,
                   "stage3_revision": stage3_revision["revision"],
                   "stage3_artifact_sha256": stage3_revision["artifact"]["json_sha256"],
                   "active_trace_path": str(trace_path), "active_trace_sha256": trace_hash,
                   "target_values": target_values,
                 "counts": {"cells": len(trace["cells"]),
                              "formula_cells": len(formula_cells),
                              "candidate_formula_member_count": trace["candidate_formula_member_count"],
                              "external_boundary_cells": len(external_cells),
                              "raw_source_cells": len(source_cells),
                              "dependency_edges": len(trace["edges"]),
                              "names": len(trace["names"]), "lookups": len(trace["lookups"]),
                              "branches": len(trace["branches"]),
                              "dynamic_ranges": len(trace["dynamic_ranges"]),
                              "source_errors": len(trace["source_error_values"])},
                   "formula_cache_inputs": False, "native_excel_called": False}
        summary_path = out / "discovery.json"
        _write(summary_path, (json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False) + "\n").encode("utf-8"))
        rows = ["# Active-Trace Discovery", "", "Status: **Pass**", "",
                f"Source SHA-256: `{source_hash}`",
                f"Approved Stage 3 revision/hash: {stage3_revision['revision']} / `{payload['stage3_artifact_sha256']}`", "",
                f"Reached cells: {payload['counts']['cells']}; active generated formulas: {payload['counts']['formula_cells']}; external boundary inputs: {payload['counts']['external_boundary_cells']}; raw source cells: {payload['counts']['raw_source_cells']}; edges: {payload['counts']['dependency_edges']}.",
                f"Names: {payload['counts']['names']}; lookups: {payload['counts']['lookups']}; branches: {payload['counts']['branches']}; dynamic ranges: {payload['counts']['dynamic_ranges']}.",
                "The evaluator used formula text and raw workbook values; saved formula caches were not read.",
                ("External vectors came from the separately bound rate file."
                 if external_capture and external_capture.get("source_mode") == "rate_file"
                 else "External vectors came from the separately bound native Excel FullRebuild capture."
                 if external_capture else "Discovery used no external vector capture."),
                (f"The active formula set is covered by {payload['counts']['candidate_formula_member_count']} reviewed candidates."
                 if payload["counts"]["candidate_formula_member_count"] is not None
                 else "This trace has no separately bound static candidate profile; no formula caches were read."),
                "This trace does not prove Excel equivalence.", "",
                "## Requested target results", ""]
        rows.extend(f"- `{target_id}` · `{record['selector']}` · `{json.dumps(record['value'], ensure_ascii=False, sort_keys=True)}`"
                    for target_id, record in target_values.items())
        rows.extend(["", "## Source errors", ""])
        rows.extend(f"- `{record['address']}`: `{record['value'].get('excel_error')}`"
                    for record in trace["source_error_values"])
        if not trace["source_error_values"]:
            rows.append("- None reached.")
        _write(out / "discovery.md", ("\n".join(rows) + "\n").encode("utf-8"))
        return {"schema_version": payload["schema_version"], "tool": payload["tool"], "status": "pass",
                "workflow": str(root), "discovery": str(summary_path),
                "active_trace": str(trace_path), "active_trace_sha256": trace_hash,
                "counts": payload["counts"], "target_values": target_values,
                "formula_cache_inputs": False, "native_excel_called": False}
    except Exception as exc:
        if (created_out and out is not None and out.exists()
                and stage4_root is not None and out.resolve().is_relative_to(stage4_root)):
            shutil.rmtree(out, ignore_errors=True)
        if preview is not None:
            return {**preview, "reason": str(exc)}
        return {"schema_version": "step4.discovery.v1", "tool": "step4.discover",
                "status": "blocked", "reason": str(exc)}
    finally:
        if evaluator is not None:
            evaluator.close()
