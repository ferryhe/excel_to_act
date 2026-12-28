"""Bind a workbook-native scalar matrix to the reviewed Stage 3–5 evidence."""

from math import isfinite
from pathlib import Path
import re


from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3 import drafts, exact_cases, input_boundary, profiling, semantic
from excel_to_act.steps.step3.calculation import capture_excel_oracle
from excel_to_act.steps.step3.design import _validate_design_content
from excel_to_act.steps.step4 import implementation
from excel_to_act.views.studio_design import design_path


def _ref(path: Path) -> dict:
    return {"path": str(path), "sha256": workflow.hash_file(path)}


def _write(path: Path, value: dict) -> Path:
    path.write_bytes(workflow.json_bytes(value))
    return path


def _kind(value):
    if type(value) is bool:
        return "boolean"
    if type(value) is str:
        return "string"
    if type(value) in {int, float} and isfinite(value):
        return "number"
    raise ValueError("矩阵输入和输出必须使用数字、布尔值或文本。")


def _case_values(matrix, bases):
    selected = {field["address"]: field["base"] for field in matrix["inputs"] if field["enabled"]}
    if not selected or any(address not in bases or _kind(value) != _kind(bases[address])
                           or value != bases[address] for address, value in selected.items()):
        raise ValueError("矩阵输入必须与工作簿当前的原始标量值一致。")
    cases = matrix["cases"]
    if not 2 <= len(cases) <= 512 or cases[0]["id"] != "saved" or cases[0]["values"]:
        raise ValueError("矩阵需要以 saved 保存情景开头，并包含至少一个变化情景，最多 512 个。")
    results, signatures, ids, singles = [], set(), set(), set()
    combined = False
    for index, case in enumerate(cases):
        name, kind, changes = case["id"], case["kind"], case["values"]
        if (re.fullmatch(r"[A-Za-z0-9_-]{1,64}", name) is None or Path(name).is_reserved()
                or name.casefold() in ids or not set(changes) <= selected.keys()
                or (not index) != (kind == "baseline")
                or any(_kind(value) != _kind(selected[address])
                       or (isinstance(value, str) and value.lstrip().startswith("="))
                       for address, value in changes.items())):
            raise ValueError(f"矩阵情景 {name} 的标识、类型或输入无效。")
        ids.add(name.casefold())
        change_keys = {address for address, value in changes.items() if value != selected[address]}
        if len(change_keys) == 1:
            singles.update(change_keys)
        combined |= len(change_keys) > 1
        if (kind == "single" and len(change_keys) != 1) or (kind == "combined" and len(change_keys) < 2):
            raise ValueError(f"矩阵情景 {name} 的分类与实际变动数不一致。")
        # Excel treats 20 and 20.0 alike. Serialize requests and axes identically.
        values = {key: int(value) if isinstance(value, float) and value.is_integer() else value
                  for key, value in {**selected, **changes}.items()}
        signature = tuple(values.values())
        if signature in signatures:
            raise ValueError(f"矩阵情景 {name} 与另一情景使用了相同输入。")
        signatures.add(signature)
        results.append(({"id": name, "kind": kind}, values))
    if singles != selected.keys() or (len(selected) > 1 and not combined):
        raise ValueError("每个启用输入都需要一次单独变动。多输入矩阵还需要一次同时变动。")
    return results


def mapping_trace(root: Path, revision: int):
    path = root / "stage3" / f"revision-{revision:04d}" / "input_boundary.json"
    evidence = root.parent / f".{root.name}-studio-evidence"
    digest = None
    for sealed in sorted(evidence.glob("matrix-*/sealed/exact_cases.json"),
                         key=lambda p: p.stat().st_mtime_ns, reverse=True):
        try:
            digest = digest or workflow.hash_file(path)
            cases = workflow.read_json(sealed)
            if isinstance(cases, dict) and cases.get("status") == "pass" and cases.get("boundary_json_sha256") == digest:
                return path, cases
        except (OSError, ValueError):
            continue
    return None


def mapping_gaps(root: Path, manifest: dict, matrix: dict, log) -> list[dict]:
    """Find named raw reads absent from this matrix's submitted boundary, even after a baseline submission."""
    from excel_to_act.workbench.evidence import checked_path

    revision = matrix["submitted"]
    match = mapping_trace(root, revision)
    if not match:
        raise ValueError(f"R{revision} · 未找到与此矩阵匹配的完整情景追踪记录。")
    path, cases = match
    boundary = workflow.read_json(path)
    sample = boundary["sample_boundary"]
    source_hash = manifest["source"]["workbook_sha256"]
    if (not sample or sample["source_workbook_sha256"] != source_hash or cases.get("source_sha256") != source_hash
            or [c["public_request"] for c in cases["cases"]] != sample["request_cases"]
            or boundary["input_artifacts"]["targets_sha256"] != matrix["files"]["targets"]["sha256"]
            or sample["matrix_cases"] != [{"id": c["id"], "kind": c["kind"]} for c in matrix["cases"]]):
        raise ValueError("情景矩阵与已提交的输入边界不一致。")

    analysis = checked_path(matrix["files"]["analysis"], "分析")
    fields = workflow.read_json(checked_path({"path": analysis.with_name("fields.json"),
                                          "sha256": boundary["input_artifacts"]["fields_sha256"]}, "字段"))
    eligible = {f"{field['sheet']}!{member['address']}" for field in fields["fields"]
                if field["role"] == "source" for member in field["members"]}
    eligible.difference_update(item["logical_name"] for item in boundary["variables"])
    gaps = {}
    for n, case in enumerate(cases["cases"], 1):
        log(f"检查定义名称 · {n}/{len(cases['cases'])} · {case['case_id']}")
        trace = workflow.read_json(checked_path(case["trace"], "情景追踪"))
        if (trace["source_sha256"] != source_hash or trace["case_id"] != case["case_id"]
                or trace["request_sha256"] != case["raw_request"]["sha256"]):
            raise ValueError("情景追踪与原始请求不一致。")
        reads = {cell["address"]: cell["value"] for cell in trace["cells"]
                 if cell["role"] == "source_value" and cell["address"] in eligible}
        for ref in trace["names"]:
            address = ref.get("destination")
            if address in reads:
                gaps.setdefault(address, {"address": address, "name": ref["name"], "value": reads[address]})
    return sorted(gaps.values(), key=lambda row: row["name"].casefold())


def prepare_boundary(root: Path, analysis: Path, targets_path: Path, catalog_path: Path,
                     matrix: dict, log) -> dict:
    from excel_to_act.views.studio_actions import _new_dir, _selector_address

    _, state = workflow.load_workflow(root)
    source = state["source"]
    catalog = workflow.read_json(catalog_path)
    book = load_formula_workbook(source["step1_source_copy_path"])
    try:
        for target in catalog["target_selection"]["targets"]:
            address = _selector_address(book, target["selector"])
            sheet, local = address.rsplit("!", 1)
            if target["shape"] or target["start_cells"] != [address] or book[sheet][local].data_type != "f":
                raise ValueError(f"请选择单个公式单元格或全局定义名称 · {target['selector']}")
        bases, fixed, variables = {}, {}, []
        selected = {row["address"] for row in matrix["inputs"] if row["enabled"]}
        for item in matrix.get("fixedMappings", []):
            sheet, local = item["address"].rsplit("!", 1)
            if (item["address"] in selected or book[sheet][local].value != item["value"]
                    or _selector_address(book, item["name"]) != item["address"]):
                raise ValueError(f"固定来源与工作簿或可变输入冲突 · {item['address']}")
            catalog["variables"].append({
                **catalog["variables"][0],
                "source_extents": [{"sheet": sheet, "range": local, "source_role": "raw_source"}],
                "provenance": {"description": "Named source read in the exact case traces.",
                               "source_defined_names": [item["name"]]},
            })
        for variable in catalog["variables"]:
            if variable["role"] != "source_raw" or len(variable["source_extents"]) != 1:
                raise ValueError("当前矩阵只自动绑定工作簿内的原始标量输入。")
            for _, address in input_boundary._variable_coordinates(variable):
                sheet, local = address.rsplit("!", 1)
                cell = book[sheet][local]
                if cell.data_type in {"f", "e"}:
                    raise ValueError(f"工作簿的原始输入不能是公式或错误 · {address}")
                if address in selected:
                    _kind(cell.value)
                    bases[address] = cell.value
                else:
                    if cell.value is not None:
                        _kind(cell.value)
                    fixed[address] = {"address": address, "source_literal": cell.value, "present": True}
                variables.append({**variable, "variable_id": drafts._coordinate_id("raw", sheet, local),
                                  "logical_name": address,
                                  "logical_role": "business_input" if address in selected else "fixed_source",
                                  "kind": "scalar", "shape": [], "axes": [],
                                  "source_extents": [{"sheet": sheet, "range": local, "source_role": "raw_source"}]})
    finally:
        book.close()
    cases = _case_values(matrix, bases)
    output = _new_dir(root, "matrix-boundary-")
    requests = output / "requests"
    requests.mkdir()
    request_refs = []
    for meta, values in cases:
        request = {"inputs": {key: {"axes": [], "values": value} for key, value in values.items()},
                   "external_data": {}}
        request_refs.append(_ref(_write(requests / f"{meta['id']}.json", request)))
    request_fields = [
        {"name": item["logical_name"], "variable_id": item["variable_id"], "source_cells": [item["logical_name"]]}
        for item in variables if item["logical_name"] in selected
    ]
    catalog["variables"] = variables
    generic_review = ("Confirm each object's business role and consumers. "
                      "Split or combine extents using source evidence.")
    catalog["open_questions"] = [question for question in catalog["open_questions"] if question != generic_review]
    catalog["sample_boundary"] = {
        "schema_version": "step3.sample_boundary.v1", "case_selection": "listed",
        "source_workbook_sha256": source["workbook_sha256"], "request_cases": request_refs,
        "matrix_cases": [meta for meta, _ in cases], "matrix_seed": matrix["seed"],
        "case_axes": {key: list(dict.fromkeys(values[key] for _, values in cases)) for key in bases},
        "request_fields": request_fields, "external_vectors": [],
        "fixed_source_fields": [], "fixed_source_literals": list(fixed.values()),
    }
    log(f"提交 {len(cases)} 个情景、{len(request_fields)} 个变化输入及 {len(fixed)} 个固定源值。")
    return input_boundary.create_input_boundary(
        analysis, root, targets_path, _write(output / "input_catalog.json", catalog))


def _case_map(boundary, trace, profile, static_plan, fields, dependencies):
    followers = {}
    for cell in trace["cells"]:
        if cell["role"] == "calculated_array_formula":
            sheet = cell["address"].rsplit("!", 1)[0]
            followers.setdefault((sheet, cell["array_ref"]), []).append(cell["address"])
    arrays = [item for group in static_plan.get("array_mappings", []) for item in group["instances"]
              if (item["anchor"].rsplit("!", 1)[0], item["array_ref"]) in followers]
    mapping, findings = drafts._semantic_draft(
        boundary, {"arrays": arrays, "unknowns": []}, profile["families"], fields, dependencies)
    if (findings["unmapped_inputs"] or findings["unmapped_families"] or findings["unmapped_arrays"]
            or len(arrays) != len(followers)):
        raise ValueError("情景包含需要明确语义映射的公式族或数组公式。")
    for group in mapping["array_mappings"]:
        for item in group["instances"]:
            item["source_members"] = followers[item["anchor"].rsplit("!", 1)[0], item["array_ref"]]
    variables = {item["variable_id"]: item for item in mapping["variables"]}
    family_members = {row["family_id"]: row["source_members"] for row in profile["families"]}
    index = implementation.build_source_cell_index({
        "variables": variables,
        "array_mappings": mapping["array_mappings"],
        "source_mappings": [{**row, "source_members": family_members[row["source_family_id"]]}
                            for row in mapping["source_mappings"]],
    })
    requested_names = {target["selector"]: target["start_cells"][0]
                       for target in boundary["target_selection"]["targets"] if "!" not in target["selector"]}
    names = {(row.get("scope", "workbook"), row["name"]): row.get("destination", row.get("definition"))
             for row in trace["names"]}
    for name, address in requested_names.items():
        names.setdefault(("workbook", name), address)
    named = []
    for (scope, name), address in names.items():
        reference = implementation._canonical_reference(address)
        if reference is None:
            raise ValueError(f"情景公式的定义名称需要明确源坐标 · {name}")
        sheet, row, col, end_row, end_col = reference
        item = {"name": name, "scope": scope, "source_ref": address,
                "resolution": "Use the workbook-defined reference."}
        if (row, col) == (end_row, end_col):
            matches = index.get((sheet, row, col), [])
            if len(matches) != 1:
                raise ValueError(f"定义名称需要唯一的逻辑对象 · {name} · {address} · 匹配到 {len(matches)} 个对象")
            cell = matches[0]
            item.update(kind="scalar", variable_id=cell.variable_id)
            if cell.indices:
                item.update(kind="variable_coordinate", indices=list(cell.indices))
        else:
            item.update(kind="range", table_binding={"kind": "header_vector" if row == end_row else "table"})
        named.append(item)
    ranges = [{"variable_id": key, "source_ref": extent["ref"], "role": extent["role"],
               "coordinate_mapping": extent["coordinate_mapping"]}
              for key, variable in variables.items() for extent in variable["source_extents"]]
    mappings = mapping["source_mappings"]
    return {**mapping, "schema_version": "step3.semantic_map.input.v1",
            "source": static_plan["source"], "selection_basis": "exact_case",
            "reference_resolution": {"cell_ranges": ranges, "named_references": named},
            "execution_plan": {"constraints": ["Preserve the source formula dependencies."],
                               "passes": [{"pass_id": "calculate", "module_id": "calculation", "order": 0,
                                           "purpose": "Evaluate the selected source formulas.",
                                           "source_family_ids": [row["source_family_id"] for row in mappings],
                                           "variable_ids": sorted({row["variable_id"] for row in mappings})}]}}


def prepare_semantics(root: Path, analysis: Path, log, *, initial: Path | None = None) -> Path:
    from excel_to_act.views.studio_actions import _checked, _evidence_dir

    _, manifest = workflow.load_workflow(root)
    _, boundary_path, _ = input_boundary.confirmed_boundary_reference(root, manifest)
    boundary = workflow.read_json(boundary_path)
    sample = boundary["sample_boundary"]
    source = Path(manifest["source"]["step1_source_copy_path"])
    source_hash = manifest["source"]["workbook_sha256"]
    path = design_path(root, manifest)
    design = workflow.read_json(initial or path)
    targets = [target["selector"] for target in design["targets"]]
    output = _evidence_dir(root, "matrix-")
    runs = output / "case-runs"
    runs.mkdir()
    cases = []
    total = len(sample["matrix_cases"])

    def progress(phase, completed):
        current = sample["matrix_cases"][completed]["id"] if completed < total else None
        log({"phase": phase, "completed": completed, "total": total, "caseId": current})

    for index, (meta, ref) in enumerate(zip(sample["matrix_cases"], sample["request_cases"], strict=True), 1):
        progress("excel", index - 1)
        name = meta["id"]
        folder = runs / name
        folder.mkdir()
        request = workflow.read_json(exact_cases._ref(ref, "confirmed public request")[0])
        overrides = []
        for field in sample["request_fields"]:
            sheet, address = field["source_cells"][0].rsplit("!", 1)
            value = request["inputs"][field["name"]]["values"]
            overrides.append({"sheet": sheet, "address": address,
                              "qualified_address": f"{sheet}!{address}", "value": value})
        digest = exact_cases._digest(overrides)
        raw = _write(folder / "raw.json", {"scenario_id": name, "source_sha256": source_hash,
                                           "input_sha256": digest, "input_overrides": overrides})
        log(f"Excel FullRebuild {index}/{len(sample['matrix_cases'])} · {name}")
        oracle = _checked(capture_excel_oracle(
            source, folder / "native", targets=targets, ranges=[], input_sha256=digest, scenario_id=name,
            input_overrides=[{"address": row["qualified_address"], "value": row["value"]} for row in overrides]), log)
        for target in targets:
            record = oracle["named_targets"][target]
            value = record["value"]
            if record.get("excel_error") is not None or type(value) not in {int, float} or not isfinite(value):
                raise ValueError(f"{name}: Excel 输出 {target} 必须是有限的数值标量，才能生成完整的对账报告。")
        cases.append({"case_id": name, "raw_request": _ref(raw), "public_request": ref,
                      "native_oracle": _ref(folder / "native" / "excel_oracle.json")})
    progress("trace", 0)
    log("正在逐情景追踪公式依赖。")
    case_input = _write(output / "case-input.json", {"schema_version": "step3.exact_cases.manifest.v1",
                                                    "cases": cases})
    result = exact_cases.produce_exact_cases(root, case_input, output / "sealed",
                                             on_traced=lambda n: progress("trace", n))
    sealed = Path(_checked(result, log)["artifact"])
    progress("mapping", 0)
    fields, dependencies, static = (workflow.read_json(analysis / file) for file in
                                   ("fields.json", "dependencies.json", "semantic_plan.json"))
    check = semantic.case_plan_checker(analysis)
    refs = []
    for case in workflow.read_json(sealed)["cases"]:
        name = case["case_id"]
        folder = runs / name
        log(f"检查逐情景公式计划 · {name}")
        profile = Path(_checked(profiling.profile_exact_case(analysis, sealed, name, folder / "profile"),
                                log)["profile"])
        trace = workflow.read_json(Path(case["trace"]["path"]))
        mapping = _case_map(boundary, trace, workflow.read_json(profile), static, fields, dependencies)
        mapping.update(case_id=name, case_manifest=_ref(sealed), source_family_profile=_ref(profile),
                       exact_case_trace=case["trace"])
        map_path = _write(folder / "map.json", mapping)
        plan = Path(_checked(semantic.build_case_semantic_plan(analysis, map_path, folder / "plan"),
                             log)["semantic_plan"])
        check(plan)
        refs.append({**{key: case[key] for key in ("trace", "producer", "raw_request", "public_request")},
                     "plan": _ref(plan), "profile": _ref(profile)})
        progress("mapping", len(refs))
    log({"phase": "design", "total": total})
    log("正在准备设计草稿。")
    axes = sample["case_axes"]
    groups = {kind: [row["id"] for row in sample["matrix_cases"] if row["kind"] == kind]
              for kind in ("boundary", "random")}
    groups = {key: ids for key, ids in groups.items() if ids}
    if "random" in groups:
        groups["seed"] = sample["matrix_seed"]
    design["tool_interface"] = {
        "objects": [
            {"variable_id": row["variable_id"],
             "mutability": "mutable" if (name := row["logical_name"]) in axes else "immutable",
             "value_type": _kind(axes[name][0]) if name in axes else "unknown",
             "required": name in axes, "default_policy": {"status": "none" if name in axes else "saved"},
             "allowed_range": {"status": "enum", "values": axes[name]} if name in axes else {"status": "unbounded"}}
            for row in boundary["variables"]
        ],
        "support_domain": {"status": "exact_cases", "trace_binding": "post_discovery",
                           "external_policy": {}, "tolerances": {"absolute": 1e-12, "relative": 1e-12},
                           "cases": refs, **({"variation_groups": groups} if groups else {})},
    }
    for target in design["targets"]:
        target.update(value_type="number", allowed_range={"status": "unbounded"})
    design["validation_plan"] = [
        {"case_id": row["id"], "scope": row["kind"], "compare": targets} for row in sample["matrix_cases"]
    ]
    _validate_design_content(design)
    workflow._atomic_write(path, workflow.json_bytes(design))
    return path
