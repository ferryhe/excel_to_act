"""Draft editable Step 3 inputs from source-bound static evidence."""

from __future__ import annotations

from collections import defaultdict
from itertools import groupby
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import get_column_letter, range_boundaries

from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.step3 import workflow
from excel_to_act.steps.step3.input_boundary import confirmed_boundary_reference
from excel_to_act.steps.step3.profiling import (
    _CANDIDATE_PROFILE_SCHEMA,
    _address_key,
    _build_source_candidate_trace,
    _split_address,
    _validate_candidate_trace_binding,
)


def _ref(path: Path) -> dict[str, str]:
    return {"path": str(path), "sha256": workflow._hash_file(path)}


def _write_draft(out: Path, name: str, draft: dict, findings: dict,
                 protected: list[Path]) -> dict[str, Any]:
    out = out.expanduser().resolve()
    if any(out == path or out.is_relative_to(path) or path.is_relative_to(out)
           for path in protected):
        raise ValueError("draft output must be separate from the current evidence and its inputs")
    path, review = out / f"{name}.json", out / "draft_review.json"
    if path.exists() or review.exists():
        raise ValueError("draft files already exist. Use a fresh output directory to preserve edits")
    out.mkdir(parents=True, exist_ok=True)
    workflow._write_bytes(path, workflow._json_bytes(draft))
    workflow._write_bytes(review, workflow._json_bytes({
        "status": "draft_requires_review", "draft": _ref(path), **findings,
    }))
    return {"status": "pass", name: str(path), "review": str(review)}


def _source_runs(coordinates: set[tuple[str, str]]) -> list[tuple[str, str, int]]:
    cells = []
    for sheet, local in coordinates:
        col, row, _, _ = range_boundaries(local)
        cells.append((sheet, col, row))
    runs = []
    for (sheet, col), group in groupby(sorted(cells), key=lambda item: item[:2]):
        rows = [item[2] for item in group]
        for _, adjacent in groupby(enumerate(rows), key=lambda item: item[1] - item[0]):
            segment = [row for _, row in adjacent]
            column = get_column_letter(col)
            start = f"{column}{segment[0]}"
            extent = start if len(segment) == 1 else f"{start}:{column}{segment[-1]}"
            runs.append((sheet, extent, len(segment)))
    return runs


def draft_input_catalog(analysis_dir: Path, targets_path: Path, out: Path) -> dict[str, Any]:
    """Draft source objects for the static union of the selected targets."""
    try:
        analysis, manifest, binding, root, _ = workflow._load_context(analysis_dir)
        if not binding.get("workflow_path"):
            raise ValueError("prepare the analysis with --workflow before drafting a catalog")
        workflow_dir = Path(binding["workflow_path"])
        targets_path = targets_path.expanduser().resolve()
        target_input = workflow._read_json(targets_path)
        if not isinstance(target_input, dict):
            raise ValueError("targets input must be a JSON object")
        probe = _build_source_candidate_trace(
            analysis, workflow_dir, None, draft_targets=target_input,
        )
        if probe["status"] != "pass":
            raise ValueError(probe["diagnostics"][0]["message"])
        selection = probe["selection"]
        targets = selection["targets"]
        starts = {_address_key(*_split_address(address)) for target in targets for address in target["start_cells"]}
        fields, _ = workflow._read_stage(analysis, manifest, "fields")
        field_data, field_index = workflow._field_index(fields)
        for start in sorted(starts):
            sheet, local = _split_address(start)
            field_id = field_index.get((sheet, local))
            if not field_id or field_data[field_id]["role"] != "calculated":
                col, row, _, _ = range_boundaries(local)
                for array in fields.get("descriptors", {}).get("array_formulas", []):
                    if array["sheet"].casefold() != sheet.casefold() or array["physical_dimensions"] == 0:
                        continue
                    left, top, right, bottom = range_boundaries(array["address"])
                    if left <= col <= right and top <= row <= bottom:
                        extent = f"{array['sheet']}!{array['address']}"
                        raise ValueError(f"{start}: multi-cell array {extent} has no retained binding "
                                         "for this target in the formal input draft")
                raise ValueError(f"target start is not a retained formula cell: {start}")
        candidates = set(probe["raw_candidates"]) - starts
        mapped = set()
        variables = []
        for field in fields["fields"]:
            if field["role"] != "source":
                continue
            sheet = field["sheet"]
            members = {(sheet, member["address"]) for member in field["members"]
                       if _address_key(sheet, member["address"]) in candidates}
            mapped.update(_address_key(*member) for member in members)
            for _, extent, length in _source_runs(members):
                variable_id = _coordinate_id("raw", sheet, extent)
                variables.append({
                    "variable_id": variable_id, "group_id": "source_candidates",
                    "logical_name": f"{sheet}!{extent}", "role": "source_raw", "logical_role": "other",
                    "kind": "scalar" if length == 1 else "vector",
                    "shape": [] if length == 1 else [length],
                    "axes": [] if length == 1 else [{"name": "source_row", "role": "record"}],
                    "source_extents": [{"sheet": sheet, "range": extent, "source_role": "raw_source"}],
                    "consumer_targets": [target["target_id"] for target in targets],
                    "provenance": {"description": "Candidate source read in the static target union."},
                    "value_source_policy": {"origin": "workbook_formula_mode_source", "formula_cache_allowed": False},
                })
        question = "Confirm each object's business role and consumers. Split or combine extents using source evidence."
        unassigned = sorted(candidates - mapped)
        ignored = sorted({item["evidence"] for item in probe["unknowns"]
                          if item["category"] == "ignored_sheet_boundary"})
        questions = [
            question,
            *(f"Resolve the read of {address} on an ignored sheet." for address in ignored),
            *(f"Resolve the read of {address} outside the retained raw fields." for address in unassigned),
        ]
        draft = {
            "schema_version": "step3.input_boundary.input.v1", "source": selection["source"],
            "scenario": selection["scenario"], "target_selection": selection,
            "draft_status": "requires_review",
            "groups": [{"group_id": "source_candidates", "name": "Source candidates",
                        "classification": "pending_review"}],
            "variables": variables, "axis_metadata": [], "source_records": [],
            "upstream_exclusions": [], "value_source_policy": {"formula_cache_allowed": False},
            "open_questions": questions,
        }
        findings = {
            "targets": _ref(targets_path), "candidate_formula_count": probe["formula_count"],
            "candidate_source_coordinates": len(candidates), "draft_variable_count": len(variables),
            "unassigned_source_coordinates": unassigned,
            "trace_truncated": probe["truncated"], "trace_unknowns": probe["unknowns"],
            "review_items": [
                question,
                "Confirm axes, labels, units, external formula cuts and any unresolved source reads.",
                "Consumer lists refer to the selected target union. Confirm membership for each target.",
            ],
        }
        if not variables:
            findings["review_items"].append("The catalog validator requires a source object. Review the target trace.")
        result = _write_draft(out, "input_catalog", draft, findings,
                              [analysis, workflow_dir, root, targets_path, *_original_source(binding)])
        return {**result, "catalog": result["input_catalog"]}
    except (OSError, ValueError, KeyError, TypeError) as exc:
        return _blocked("input_catalog_draft", exc)


def _coordinate_id(prefix: str, sheet: str, local: str) -> str:
    stamp = workflow._hash_bytes(workflow._json_bytes([sheet.casefold(), local]))[:12]
    return f"{prefix}_{local.lower().replace(':', '_')}_{stamp}"


def _layout(local: str, *, array: bool = False) -> tuple[list[int], list[dict], dict]:
    col, row, end_col, end_row = range_boundaries(local.replace("$", ""))
    if col == end_col and row == end_row:
        return [], [], {"kind": "scalar", "axes": []}
    axes = []
    for source, start, end, origin in (
        ("row", row, end_row, row), ("column", col, end_col, get_column_letter(col)),
    ):
        if array or start != end:
            axes.append({"axis": f"source_{source}", "dimension": len(axes),
                         "source_coordinate": source, "origin": origin, "index_origin": 0})
    shape = [size for size in (end_row - row + 1, end_col - col + 1) if array or size > 1]
    kind = "matrix" if len(shape) == 2 else f"{axes[0]['source_coordinate']}_ordinal"
    return shape, [{"name": axis["axis"]} for axis in axes], {"kind": kind, "axes": axes}


def _variable(variable_id: str, role: str, sheet: str, local: str, *, array: bool = False) -> dict:
    shape, axes, coordinates = _layout(local, array=array)
    return {
        "variable_id": variable_id, "role": role, "shape": shape, "axes": axes,
        "kind": {0: "scalar", 1: "projection_series", 2: "matrix"}[len(shape)],
        "source_extents": [{"ref": f"{sheet}!{local}", "coordinate_mapping": coordinates,
                            "role": {"raw": "raw_input", "external": "external_input",
                                     "derived": "formula_output"}[role]}],
        "demanded_indices": "all", "initial_condition": None, "equation_segments": [],
        "dependencies": [], "error_policy": "Preserve source errors.",
        "output_usage": "Candidate mapping for the saved target selection.",
    }


def draft_semantic_map(analysis_dir: Path, trace_path: Path, profile_path: Path, out: Path) -> dict:
    """Draft exact source mappings for supported coordinate shapes."""
    try:
        analysis, manifest, binding, root, inventory_path = workflow._load_context(analysis_dir)
        if not binding.get("workflow_path"):
            raise ValueError("prepare the analysis with --workflow before drafting a semantic map")
        workflow_dir, workflow_manifest = conversion.load_workflow(Path(binding["workflow_path"]))
        _, boundary_path, _ = confirmed_boundary_reference(workflow_dir, workflow_manifest)
        trace_path, profile_path = (path.expanduser().resolve() for path in (trace_path, profile_path))
        trace, profile = (workflow._read_json(path) for path in (trace_path, profile_path))
        if not isinstance(trace, dict) or not isinstance(profile, dict):
            raise ValueError("trace and profile must both be JSON objects")
        _validate_candidate_trace_binding(analysis, manifest, binding, trace, trace_path,
                                          workflow._load_inventory(inventory_path))
        if (profile.get("schema_version") != _CANDIDATE_PROFILE_SCHEMA
                or profile.get("status") != "pass" or profile.get("selection_basis") != "static_candidate"
                or profile.get("source_candidate_trace") != _ref(trace_path)
                or profile.get("binding_sha256") != manifest["binding_sha256"]
                or profile.get("source_sha256") != binding["source"]["source_sha256"]
                or profile.get("inventory", {}).get("sha256") != binding["artifacts"]["inventory_sha256"]
                or profile.get("candidate_scope") != trace.get("candidate_scope")
                or profile.get("model_scope") != trace.get("model_scope")):
            raise ValueError("profile is not bound to the current trace, workbook and analysis")
        families = profile["families"]
        members = [_address_key(*_split_address(address)) for family in families
                   for address in family["source_members"]]
        trace_members = {_address_key(*_split_address(item["address"])) for item in trace["cells"]}
        if (set(members) != trace_members or len(members) != len(trace_members)
                or len({family["family_id"] for family in families}) != len(families)
                or any(len(family["source_members"]) != family["member_count"] for family in families)):
            raise ValueError("profile does not map each formula candidate exactly once")
        fields, fields_sha = workflow._read_stage(analysis, manifest, "fields")
        dependencies, deps_sha = workflow._read_stage(analysis, manifest, "dependencies")
        boundary = workflow._read_json(boundary_path)
        draft, findings = _semantic_draft(boundary, trace, families, fields, dependencies)
        source = binding["source"]
        draft.update({
            "schema_version": "step3.semantic_map.input.v1", "selection_basis": "static_candidate",
            "source": {**{key: source[key] for key in ("source_id", "run_id", "source_sha256")},
                       "binding_sha256": manifest["binding_sha256"], "fields_sha256": fields_sha,
                       "dependencies_sha256": deps_sha},
            "source_candidate_trace": _ref(trace_path), "source_family_profile": _ref(profile_path),
        })
        return _write_draft(out, "semantic_map", draft, findings,
                            [analysis, workflow_dir, root, trace_path, profile_path, boundary_path,
                             *_original_source(binding)])
    except (OSError, ValueError, KeyError, TypeError) as exc:
        return _blocked("semantic_map_draft", exc)


def _semantic_draft(boundary: dict, trace: dict, families: list, fields: dict, dependencies: dict) -> tuple[dict, dict]:
    variables, mappings, equations = [], [], []
    unresolved_inputs, unresolved_families = [], []
    for item in boundary["variables"]:
        extents = item["source_extents"]
        variable_id = item["variable_id"]
        if len(extents) != 1 or item.get("coordinate_map") is not None:
            unresolved_inputs.append({"variable_id": variable_id, "source_extents": extents,
                                      "reason": "Multiple or sparse extents need an explicit coordinate map."})
            continue
        extent = extents[0]
        role = "raw" if item["role"] == "source_raw" else "external"
        variable = _variable(variable_id, role, extent["sheet"], extent["range"])
        if item["shape"] != variable["shape"]:
            unresolved_inputs.append({"variable_id": variable_id, "source_extents": extents,
                                      "reason": "Declared axes need an explicit coordinate map."})
            continue
        if role == "external":
            variable["boundary_variable_id"] = variable_id
        variables.append(variable)
    occupied_ids = {item["variable_id"] for item in boundary["variables"]}
    arrays = {item["anchor"]: item for item in trace["arrays"] if item.get("array_ref")}
    array_mappings = []
    mapped_anchors = set()
    for family in families:
        source_id = family["family_id"]
        source_members = family["source_members"]
        runs = _source_runs({_split_address(member) for member in source_members})
        if len({(sheet, range_boundaries(local)[0]) for sheet, local, _ in runs}) != 1:
            unresolved_families.append({
                "source_family_id": source_id, "source_members": source_members,
                "reason": "Source members do not share one sheet and column.",
            })
            continue
        sheet, first_range, _ = runs[0]
        first_cell = first_range.split(":")[0]
        last_cell = runs[-1][1].split(":")[-1]
        local = first_cell if first_cell == last_cell else f"{first_cell}:{last_cell}"
        array = arrays.get(source_members[0]) if len(source_members) == 1 else None
        if array:
            local = array["array_ref"]
        _, first_row, _, last_row = range_boundaries(local)
        row_count = last_row - first_row + 1
        variable_id = _coordinate_id("derived", sheet, local)
        while variable_id in occupied_ids:
            variable_id += "_formula"
        occupied_ids.add(variable_id)
        variable = _variable(variable_id, "derived", sheet, local, array=bool(array))
        coords = variable["source_extents"][0]["coordinate_mapping"]
        if array:
            coords["array_ref"] = local
            mapped_anchors.add(array["anchor"])
            array_mappings.append({"array_family_id": f"array_{source_id}", "instances": [{
                "anchor": array["anchor"], "array_ref": local, "anchor_source_family_id": source_id,
                "shape": array["shape"], "orientation": "Excel row-column order", "axes": variable["axes"],
                "variable_id": variable_id, "module_id": "calculation",
            }]})
        if len(runs) > 1:
            variable["source_extents"] = [{"ref": f"{sheet}!{extent}", "coordinate_mapping": coords,
                                           "role": "formula_output"} for _, extent, _ in runs]
            variable["demanded_indices"] = sorted(range_boundaries(_split_address(member)[1])[1] - first_row
                                                  for member in source_members)
        equation_id = f"equation_{source_id}"
        variable["equation_segments"].append({
            "segment_id": "formula", "source_family_ids": [source_id], "equation_family_ids": [equation_id],
            "index_axis": "source_row" if variable["shape"] else "scalar", "index_start": 0,
            "index_stop_exclusive": row_count, "execution": "vectorized" if variable["shape"] else "scalar",
            "source_row_start": first_row, "source_row_stop_exclusive": last_row + 1,
            "recurrence_group": None, "snapshot_before_update": False,
        })
        variables.append(variable)
        mappings.append({"source_family_id": source_id, "equation_family_id": equation_id,
                         "variable_id": variable_id, "module_id": "calculation",
                         "equation_segment": "formula", "index_mapping": coords})
        equations.append({"family_id": equation_id, "function_name": variable_id, "module_id": "calculation",
                          "description": "Source formula family rooted at " + family["representative_address"],
                          "source_family_ids": [source_id]})

    # Field edges conservatively include other rows from the same structural field.
    by_field = _field_owners(fields, variables)
    prerequisites: dict[str, set[str]] = defaultdict(set)
    internal = set()
    for edge in [*dependencies["edges"], *dependencies["internal_dependencies"]]:
        for consumer in by_field[edge["consumer"]]:
            for prerequisite in by_field[edge["prerequisite"]]:
                if consumer == prerequisite:
                    internal.add(consumer)
                else:
                    prerequisites[consumer].add(prerequisite)
    for variable in variables:
        if variable["role"] == "derived":
            variable["dependencies"] = [{"variable_id": value} for value in sorted(prerequisites[variable["variable_id"]])]
    mapped_ids = {item["source_family_id"] for item in mappings}
    return {
        "modules": [{"module_id": "calculation", "order": 1, "purpose": "Evaluate the selected source formulas."}],
        "variables": variables, "equation_families": equations, "source_mappings": mappings,
        "array_mappings": array_mappings,
    }, {
        "mapped_formula_count": sum(family["member_count"] for family in families
                                    if family["family_id"] in mapped_ids),
        "unmapped_inputs": unresolved_inputs, "unmapped_families": unresolved_families,
        "unmapped_arrays": [item for item in trace["arrays"] if item["anchor"] not in mapped_anchors],
        "possible_recurrence_variable_ids": sorted(internal),
        "trace_unknowns": trace["unknowns"], "review_items": [
            "Confirm the logical variable names, units, axes, conditions and supported scenario.",
            "Field dependencies conservatively include other rows. Verify formula-level execution order and cycles.",
            "Check possible recurrences, sparse layouts, array followers and unresolved source reads before planning.",
            "Confirm how source metadata and named references will bind during implementation.",
        ],
    }


def _field_owners(fields: dict, variables: list[dict]) -> dict[str, set[str]]:
    _, field_index = workflow._field_index(fields)
    owners: dict[str, set[str]] = defaultdict(set)
    for variable in variables:
        for extent in variable["source_extents"]:
            sheet, local = _split_address(extent["ref"])
            min_col, min_row, max_col, max_row = range_boundaries(local.replace("$", ""))
            for row in range(min_row, max_row + 1):
                for col in range(min_col, max_col + 1):
                    field_id = field_index.get((sheet.casefold(), f"{get_column_letter(col)}{row}"))
                    if field_id:
                        owners[field_id].add(variable["variable_id"])
    return owners


def _original_source(binding: dict) -> list[Path]:
    source = binding["source"].get("source_path")
    return [Path(source).resolve()] if source and Path(source).is_absolute() else []


def _blocked(code: str, exc: Exception) -> dict:
    return {"status": "blocked", "diagnostics": [{"code": code, "severity": "error", "message": str(exc)}]}
