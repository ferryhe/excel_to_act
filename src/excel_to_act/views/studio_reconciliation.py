"""Read one saved or failed reconciliation case without running the model."""

import ast
from collections import Counter, defaultdict
from itertools import product
import json
import math
from pathlib import Path
import re

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step4.modular_bundle import _canonical_hash
from excel_to_act.steps.step5.workflow import _active_dependency_graph, _address_key, _matches, _value_has_shape


_SCHEMA = "step5.validation_report.v1"
_CHANGED = "对账证据缺失或已发生变化，请刷新。"


class ExecutionError(ValueError):
    def __init__(self, stage, reason):
        super().__init__(reason)
        self.stage = stage


def failure_evidence(result):
    if result.get("tool") == "step5.reconcile":
        return {"stage": "reconcile", "case_id": None, "completed_case_count": 0,
                "baseline_revision": result.get("revision"), "baseline_artifact": result.get("artifact")}
    if result.get("tool") != "step5.run-variations":
        return None
    saved = {key: result.get(key) for key in ("stage", "case_id", "completed_case_count")}
    if saved["stage"] == "reconcile":
        attempt = result.get("result") or {}
        path = (result.get("evidence") or {}).get("case_report")
        digest = attempt.get("artifact_sha256")
        if isinstance(path, str) and isinstance(digest, str) and attempt.get("artifact") == path:
            saved["report"] = {"path": path, "sha256": digest}
    return saved


def _stamp(path):
    try:
        s = path.stat()
        return s.st_mtime_ns, s.st_ctime_ns, s.st_size, s.st_ino
    except FileNotFoundError:
        return None


def unchanged(stamps):
    return all(_stamp(path) == stamp for path, stamp in stamps.items())


class _Evidence:
    def __init__(self):
        self.stamps = {}
        self._verified = {}

    def present(self, path):
        path = Path(path)
        self.stamps[path] = _stamp(path)
        return self.stamps[path] is not None

    def read(self, path, sha=None, *, text=False, verify_only=False):
        path = Path(path)
        if verify_only and sha and self._verified.get(path) == sha:
            return None
        if not self.present(path):
            raise ValueError(_CHANGED)
        before = self.stamps[path]
        content = None if verify_only else path.read_bytes()
        digest = workflow.hash_file(path) if verify_only else workflow.hash_bytes(content)
        if (sha is not None and digest != sha) or _stamp(path) != before:
            raise ValueError(_CHANGED)
        self._verified[path] = digest
        if verify_only:
            return None
        if text:
            return content.decode("utf-8")
        value = json.loads(content)
        if not isinstance(value, dict):
            raise ValueError(_CHANGED)
        return value

    def ref(self, ref, *, parent=None, **kwargs):
        path = Path(ref["path"])
        if parent and not path.resolve().is_relative_to(parent):
            raise ValueError(_CHANGED)
        if not ref.get("sha256"):
            raise ValueError(_CHANGED)
        return self.read(path, ref["sha256"], **kwargs)


def _artifact(evidence, root, revision):
    artifact = revision["artifact"]
    evidence.ref({"path": root / artifact["md"], "sha256": artifact["md_sha256"]},
                 parent=root, verify_only=True)
    return evidence.ref({"path": root / artifact["json"], "sha256": artifact["json_sha256"]}, parent=root)


def _key(address):
    try:
        return _address_key(address) if isinstance(address, str) else None
    except ValueError:
        return None


def _bound_receipt(record, receipt, layout, generation, model_sha, source_sha, evidence, root):
    stage4_sha = generation["sha"]
    if (receipt.get("schema_version") != _SCHEMA or receipt.get("source_sha256") != source_sha
            or receipt.get("stage4_artifact_sha256") != stage4_sha
            or receipt.get("stage4_bundle_manifest_sha256", model_sha) != model_sha):
        raise ValueError(_CHANGED)
    exact = receipt.get("exact_case")
    if record or exact:
        contract = layout.get("variable_contract") or {}
        refs, variant = (exact or {}).get("references"), (exact or {}).get("variant")
        cases, variants = (contract.get("support_domain") or {}).get("cases", []), contract.get("verified_cases", [])
        if (not refs or not variant or sum((case, proof) == (refs, variant)
                                           for case, proof in zip(cases, variants)) != 1
                or receipt.get("input_sha256") != variant.get("input_sha256")
                or receipt.get("dependency_sha256") != variant.get("dependency_sha256")
                or receipt.get("stage4_bundle_manifest_sha256") != model_sha
                or receipt.get("stage3_design_sha256") != generation.get("design_sha")
                or receipt.get("tolerances") != (contract.get("support_domain") or {}).get("tolerances")
                or (record and (exact.get("case_id") != record.get("case_id")
                                or receipt["input_sha256"] != record.get("input_sha256")
                                or refs["public_request"]["sha256"] != record.get("request_sha256")
                                or refs["trace"]["sha256"] != record.get("trace_sha256")))):
            raise ValueError(_CHANGED)
        for ref in (refs["public_request"], refs["raw_request"]):
            evidence.ref(ref, verify_only=True)
    else:
        refs, variant = {}, {}

    validation_ref, oracle_ref = receipt.get("standalone_validation"), receipt.get("oracle")
    if (record and ({k: (validation_ref or {}).get(k) for k in ("path", "sha256")} != record.get("validation")
                    or {k: (oracle_ref or {}).get(k) for k in ("path", "sha256")} != record.get("native_oracle"))):
        raise ValueError(_CHANGED)
    if validation_ref:
        validation = evidence.ref(validation_ref, parent=root / "stage5")
        if (validation.get("source_sha256", source_sha) != source_sha
                or validation.get("stage4_artifact_sha256", stage4_sha) != stage4_sha
                or (exact and (validation.get("input_sha256") != receipt["input_sha256"]
                               or validation.get("dependency_sha256") != receipt["dependency_sha256"]
                               or validation.get("request_sha256") != refs["public_request"]["sha256"]))
                or (validation.get("bundle_files") is not None
                    and validation["bundle_files"] != generation["bundle"]["files"])):
            raise ValueError(_CHANGED)
        if validation.get("result_path"):
            result_ref = {"path": validation["result_path"], "sha256": validation.get("result_sha256")}
            if ((record and result_ref != record.get("model_result"))
                    or (validation_ref.get("result_sha256") and result_ref["sha256"] != validation_ref["result_sha256"])):
                raise ValueError(_CHANGED)
            evidence.ref(result_ref, parent=root / "stage5", verify_only=True)
    if oracle_ref:
        evidence.ref(oracle_ref, parent=root / "stage5", verify_only=True)

    trace_ref = refs.get("trace", generation.get("active_trace"))
    trace = evidence.ref(trace_ref) if trace_ref else {}
    if trace and (trace.get("source_sha256") != source_sha or (exact and (
            trace.get("case_id") != exact.get("case_id") or trace_ref["sha256"] != variant.get("trace_sha256")
            or trace.get("request_sha256") != refs["raw_request"]["sha256"]
            or trace.get("producer_sha256") != variant.get("producer_sha256")
            or trace.get("input_sha256") != variant.get("raw_input_sha256")))):
        raise ValueError(_CHANGED)
    plan_ref = refs.get("plan") or generation.get("semantic_plan")
    plan = evidence.ref(plan_ref) if plan_ref else {}
    return variant, trace, plan


def _values(record, shape, coordinates, receipt):
    if not isinstance(record, dict):
        return [(coordinate, None, None, None, "comparison_missing") for coordinate in coordinates]
    values = {key: record.get(key) for key in ("excel", "model")}
    if not all(_value_has_shape(value, shape) for value in values.values()):
        return [(coordinate, None, None, None, "shape_mismatch") for coordinate in coordinates]
    tolerances = receipt.get("tolerances") or {}
    can_compare = all(type(tolerances.get(field)) in (int, float) for field in ("absolute", "relative"))

    def at(value, index):
        for offset in index:
            value = value[offset]
        return value

    rows = []
    for index in coordinates:
        excel, python = (at(values[key], index) for key in ("excel", "model"))
        if excel is None or python is None:
            matched, reason = None, "value_missing"
        elif not shape and type(record.get("matched")) is bool:
            matched, reason = record["matched"], None
        elif can_compare:
            matched, reason = _matches(python, excel, tolerances["absolute"], tolerances["relative"]), None
        else:
            matched, reason = None, "tolerance_missing"
        rows.append((index, excel, python, matched, reason))
    return rows


def _axis_keys(axes, indices):
    if indices is None or len(axes) != len(indices):
        return None
    keys = []
    for axis, index in zip(axes, indices, strict=True):
        values = axis.get("keys") if isinstance(axis, dict) else None
        if not isinstance(values, list) or not 0 <= index < len(values):
            return None
        keys.append(values[index])
    return keys


def _business_keys(axes, indices, output_axes, coordinate):
    logical = _axis_keys(axes, indices)
    approved = _axis_keys(output_axes, coordinate)
    if approved and indices is not None and len(axes) == len(indices):
        start = len(axes) - len(approved)
        for axis, index, key in zip(axes[start:], indices[start:], approved, strict=True):
            recorded = _axis_keys([axis], [index])
            if recorded is not None and (type(recorded[0]) is not type(key) or recorded[0] != key):
                return None
    return logical if logical is not None else approved or None


def _delta(excel, python):
    if type(excel) in (int, float) and type(python) in (int, float):
        value = python - excel
        if math.isfinite(value):
            return value


def _target_rows(names, design, layout, source_map, metadata, plan, trace, receipt):
    results, tolerances = receipt.get("target_results") or {}, receipt.get("tolerances") or {}
    names = list(dict.fromkeys([*names, *results]))
    specs = {item["selector"]: item for item in design.get("targets", [])}
    bindings = layout.get("target_bindings") or {}
    variables = plan.get("variables") or {}
    if isinstance(variables, list):
        variables = {item["variable_id"]: item for item in variables}
    formulas = metadata.get("formula_cells", source_map.get("formula_cells", layout.get("formula_cells", [])))
    locations = defaultdict(set)
    for item in [*formulas, *layout.get("raw_bindings", []), *metadata.get("fixed_raw_bindings", [])]:
        addr = item.get("address")
        if _key(addr):
            locations[item["variable_id"], tuple(item["indices"])].add(_key(addr))
    cells = {_key(item.get("address")): item for item in trace.get("cells", [])}
    targets, rows, roots = [], [], {}
    for name in names:
        spec = specs.get(name) or {}
        targets.append({"selector": name, "label": spec.get("label") or name, "target_id": spec.get("target_id")})
        shape = spec.get("shape") or []
        if len(shape) > 2 or any(type(size) is not int or size < 1 for size in shape):
            shape = []
        coordinates = list(product(*(range(size) for size in shape)))
        var = bindings.get(name)
        target_indices = layout.get("target_indices", {}).get(name, [])
        named = (metadata.get("named_bindings", layout.get("named_bindings", {})) or {}).get(name.casefold())
        consistent = not named or (named.get("variable_id") == var and named.get("indices", []) == target_indices)
        selected_roots = set()
        for index, excel, python, matched, reason in _values(results.get(name), shape, coordinates, receipt):
            indices = [*target_indices, *index] if var and consistent else list(index) if shape and not var else None
            proved = locations[var, tuple(indices)] if var and indices is not None else set()
            address = next(iter(proved)) if len(proved) == 1 else None
            declared = spec.get("start_cells") or []
            flat = index[0] if len(index) == 1 else index[0] * shape[1] + index[1] if index else 0
            if not var and len(declared) == len(coordinates):
                address = _key(declared[flat])
            if address:
                selected_roots.add(address)
            keys = _business_keys(variables.get(var, {}).get("axes") or [], indices, spec.get("axes") or [], index)
            rows.append({"target": name, "indices": indices, "business_keys": keys,
                         "address": (cells.get(address) or {}).get("address", address),
                         "excel": excel, "python": python, "delta": _delta(excel, python), "matched": matched,
                         "abs_tol": tolerances.get("absolute"), "rel_tol": tolerances.get("relative"),
                         "variable_id": var if consistent else None, "reason": reason,
                         "source_reason": None if address else "source_unmapped",
                         "indices_reason": None if indices is not None else "indices_unavailable",
                         "business_keys_reason": None if keys is not None else "keys_unavailable"})
        roots[name] = selected_roots if len(selected_roots) == len(coordinates) else set()
    return targets, rows, roots, cells


def _dependencies(trace, roots, cells, variables, targets, bindings):
    try:
        graph = _active_dependency_graph(trace, cells)
    except (KeyError, TypeError, ValueError):
        graph = {}
    reads = {}
    for target, starts in roots.items():
        if not starts or not starts <= graph.keys():
            continue
        visited = set()
        queue = list(starts)
        while queue:
            cell = queue.pop()
            if cell not in visited:
                visited.add(cell)
                queue.extend(graph[cell])
        reads[target] = visited
    counts = Counter(cell for nodes in reads.values() for cell in nodes)
    address_to_variable = {_key(item.get("address")): item.get("variable_id") for item in bindings}
    result = {}
    for target in targets:
        name, identifier = target["selector"], target["target_id"]
        scoped = reads.get(name)
        observed = None
        if scoped is not None:
            grouped = defaultdict(list)
            for cell in sorted(scoped - roots[name]):
                if cells[cell].get("role") in {"source_value", "external_boundary_input"}:
                    sharing = (counts[cell] > 1) if counts[cell] > 1 or len(reads) == len(targets) else None
                    grouped[address_to_variable.get(cell), sharing].append(cells[cell].get("address", cell))
            observed = [{"variable_id": variable, "shared": shared, "addresses": addresses}
                        for (variable, shared), addresses in grouped.items()]
        configured = None if variables is None or not identifier else [
            {"variable_id": item["variable_id"], "label": item.get("logical_name") or item["variable_id"],
             "consumer_targets": item["consumer_targets"]}
            for item in variables if identifier in item.get("consumer_targets", [])
        ]
        result[name] = {"configured": configured, "active_reads": observed,
                        "reason": "active_trace_unavailable" if scoped is None else None}
    return result, reads


def _mismatch_sample(item):
    return {key: item[key] for key in ("kind", "target", "address", "model", "excel", "reason") if key in item}


def _first(receipt, reads, find_function):
    item = receipt.get("first_divergence")
    if not isinstance(item, dict):
        if item is None and receipt.get("mismatch_count"):
            return {"status": "unresolved", "reason": "first_divergence_unavailable"}
        return None
    shown = {key: item[key] for key in ("status", "reason", "address", "model", "excel", "source_formula",
                                        "excel_formula", "affected_path_ids") if key in item}
    key = _key(item.get("address"))
    if item.get("status") == "located" and key:
        shown["targets"] = [name for name, scoped in reads.items() if key in scoped]
        shown["generated_function"] = find_function(key)
        if not shown["generated_function"]:
            shown["function_reason"] = "generated_function_unavailable"
    if item.get("mismatch"):
        shown["mismatch"] = _mismatch_sample(item["mismatch"])
    return shown


def _program(bundle, module, export):
    seen = set()
    while module not in seen:
        seen.add(module)
        filename = module + ".py"
        code = bundle(filename, text=True)
        if code is None:
            if len(seen) == 1:
                return None, None
            break
        alias = re.fullmatch(rf"from (\w+) import {export}\s*", code)
        if not alias:
            return filename, code
        module = alias[1]
    raise ValueError(_CHANGED)


def _subscripts(node, name):
    parts = []
    while isinstance(node, ast.Subscript):
        parts.append(node.slice)
        node = node.value
    return parts[::-1] if isinstance(node, ast.Name) and node.id == name else None


def _literal_int(node):
    if isinstance(node, ast.Constant) and type(node.value) is int:
        return node.value
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, ast.USub):
        value = _literal_int(node.operand)
        return -value if value is not None else None


def _loop_offset(node, axis):
    if isinstance(node, ast.Name) and node.id == axis:
        return 0
    if (isinstance(node, ast.BinOp) and isinstance(node.left, ast.Name)
            and node.left.id == axis and isinstance(node.op, (ast.Add, ast.Sub))):
        value = _literal_int(node.right)
        if value is not None:
            return value if isinstance(node.op, ast.Add) else -value


def _group_guard(test, axis, index):
    match test:
        case ast.Compare(left=ast.Name(id=name), ops=[ast.In()], comparators=[ast.Tuple(elts=points)]) if name == axis:
            values = [_literal_int(point) for point in points]
            if None not in values:
                return index in values
        case ast.Compare(left=lower, ops=[ast.LtE(), ast.Lt()], comparators=[ast.Name(id=name), upper]) if name == axis:
            start, stop = _literal_int(lower), _literal_int(upper)
            if start is not None and stop is not None:
                return start <= index < stop


def _pending_write(node):
    match node:
        case ast.Expr(value=ast.Call(func=ast.Attribute(value=ast.Name(id="_pending"), attr="append"),
                                     args=[ast.Tuple(elts=[ast.Constant() as variable, ast.Tuple(elts=indices), value])],
                                     keywords=[])):
            return [variable, *indices], value


_PENDING_STORE = ast.dump(ast.parse("for _variable_id, _indices, _value in _pending:\n"
                                    "    _store(_variable_id, _indices, _value)").body[0])


def _pending_commits(body, member):
    def appends(node):
        if isinstance(node, ast.If):
            return not node.orelse and all(_pending_write(child) is not None for child in node.body)
        return _pending_write(node) is not None

    # The emitted batch itself binds each buffered result to the final write.
    start = body.index(member)
    stop = start + 1
    while start and appends(body[start - 1]):
        start -= 1
    while stop < len(body) and appends(body[stop]):
        stop += 1
    if start and stop < len(body):
        match body[start - 1]:
            case ast.Assign(targets=[ast.Name(id="_pending")], value=ast.List(elts=[])):
                return ast.dump(body[stop]) == _PENDING_STORE
    return False


def _writes_coordinate(parts, coordinate, assignment, parents, *, buffered=False, whole_array=False):
    if not parts or not isinstance(parts[0], ast.Constant) or parts[0].value != coordinate[0]:
        return False
    if len(parts) != len(coordinate):
        if whole_array and len(parts) == 1:
            match assignment:
                case ast.Assign(targets=[_], value=ast.Call(func=ast.Subscript(value=ast.Name(id="family_functions"),
                                                                             slice=ast.Constant(value=str())),
                                                            args=[ast.Name(id="values"), ast.List(), *offsets], keywords=[])):
                    if len(offsets) == len(coordinate) - 1 and all(_literal_int(arg) == 0 for arg in offsets):
                        return True
        return None
    guards, context = [], assignment
    loop = loop_member = None
    while not isinstance(context, ast.FunctionDef):
        node = parents[context]
        if isinstance(node, ast.For):
            if loop or context not in node.body:
                return None
            loop, loop_member = node, context
        elif isinstance(node, ast.If):
            if context not in node.body:
                return None
            guards.append(node.test)
        elif not isinstance(node, ast.FunctionDef):
            return None
        context = node
    axis = loop.target.id if loop and isinstance(loop.target, ast.Name) else None
    points = set()
    for part, expected in zip(parts[1:], coordinate[1:], strict=True):
        literal = _literal_int(part)
        if literal is not None:
            if literal != expected:
                return False
        else:
            offset = _loop_offset(part, axis)
            if offset is None:
                return None
            points.add(expected - offset)
    if not loop:
        return None if guards or buffered else True
    if len(points) > 1:
        return False
    match loop.iter:
        case ast.Call(func=ast.Name(id="range"), args=[lower, upper], keywords=[]) if len(points) == 1:
            start, stop = _literal_int(lower), _literal_int(upper)
            if start is not None and stop is not None:
                point = points.pop()
                if not start <= point < stop:
                    return False
                applies = [_group_guard(test, axis, point) for test in guards]
                if False in applies:
                    return False
                if None not in applies and (not buffered or _pending_commits(loop.body, loop_member)):
                    return True
    return None


def _bound_array(cell, records, shape):
    indices = cell["indices"]
    if (not isinstance(shape, list) or len(shape) not in (1, 2) or len(indices) != len(shape)
            or not all(type(index) is int and type(size) is int and 0 <= index < size
                       for index, size in zip(indices, shape, strict=True))):
        return False
    role = cell.get("role")
    if role not in ("ordinary_formula", "array_follower"):
        return False
    anchor = _key(cell.get("array_anchor") if role == "array_follower" else cell["address"])
    if not anchor:
        return False
    members = [record for record in records if record["variable_id"] == cell["variable_id"]]
    anchors = [record for record in members if _key(record["address"]) == anchor]
    return (len(anchors) == 1 and anchors[0].get("role") == "ordinary_formula"
            and anchors[0]["indices"] == [0] * len(shape)
            and any(record.get("role") == "array_follower" and _key(record.get("array_anchor")) == anchor
                    for record in members))


def _variant_function(key, pricing, metadata, variable_shapes=None):
    formula_cells = metadata.get("formula_cells", [])
    cells = [item for item in formula_cells if _key(item["address"]) == key]
    if len(cells) != 1 or not pricing:
        return None
    cell = cells[0]
    coordinate = [cell["variable_id"], *cell["indices"]]
    shapes = {**(variable_shapes or {}), **metadata.get("extra_variable_shapes", {}),
              **metadata.get("resized_derived_shapes", {})}
    array = _bound_array(cell, formula_cells, shapes.get(cell["variable_id"]))
    driver = next((node for node in ast.parse(pricing).body
                   if isinstance(node, ast.FunctionDef) and node.name == "run_pricing"), None)
    if driver is None:
        return None
    parents = {child: parent for parent in ast.walk(driver) for child in ast.iter_child_nodes(parent)}
    writes = []
    for node in parents:
        if isinstance(node, ast.Assign):
            matches = [_writes_coordinate(_subscripts(target, "values"), coordinate, node, parents,
                                          whole_array=array and parents[node] is driver)
                       for target in node.targets]
            if None in matches:
                return None
            if True in matches:
                writes.append(node.value)
        elif pending := _pending_write(node):
            parts, value = pending
            match = _writes_coordinate(parts, coordinate, node, parents, buffered=True)
            if match is None:
                return None
            if match:
                writes.append(value)
    if len(writes) == 1 and isinstance(writes[0], ast.Call):
        names = _subscripts(writes[0].func, "family_functions")
        if names and len(names) == 1 and isinstance(names[0], ast.Constant) and isinstance(names[0].value, str):
            return names[0].value


def _family_function(key, family, source_map):
    maps = family.get("families") or source_map.get("source_mappings") or []
    ids = {mapping.get("source_family_id") for mapping in maps
           if any(_key(address) == key for address in mapping.get("source_members", []))}
    if len(ids) != 1:
        return None
    identifier = next(iter(ids))
    return next((item["function_name"] for item in family.get("member_function_exceptions", [])
                 if item.get("source_family_id") == identifier and _key(item.get("address")) == key),
                family.get("source_family_to_function", {}).get(identifier))


def _generated_function(key, pricing, formulas, variant_id, metadata, family, source_map, *, variable_shapes=None):
    function = (_variant_function(key, pricing, metadata, variable_shapes) if variant_id
                else _family_function(key, family, source_map))
    filename, code = formulas
    if not function or not code:
        return None
    program = ast.parse(code)
    implementation = function
    for statement in program.body:
        if (isinstance(statement, ast.Assign) and isinstance(statement.value, ast.Dict)
                and any(isinstance(target, ast.Name) and target.id == "FAMILY_FUNCTIONS" for target in statement.targets)):
            for alias, value in zip(statement.value.keys, statement.value.values, strict=True):
                if isinstance(alias, ast.Constant) and alias.value == function:
                    bound = value.elts[0] if isinstance(value, ast.Tuple) and value.elts else value
                    if isinstance(bound, ast.Call):
                        bound = bound.func
                    if isinstance(bound, ast.Name):
                        implementation = bound.id
    node = next((node for node in program.body
                 if isinstance(node, ast.FunctionDef) and node.name == implementation), None)
    if node:
        return {"name": function, "module": filename, "line": node.lineno,
                "code": ast.get_source_segment(code, node)}


def detail(root, revision, report_sha, case_id, manifest_sha, job):
    evidence = _Evidence()
    manifest_path = root / workflow.MANIFEST_NAME
    manifest = evidence.read(manifest_path, manifest_sha)
    manifest_sha = evidence._verified[manifest_path]
    if workflow.workflow_origin(manifest) != "native":
        raise ValueError("当前项目没有正式 Excel 对账证据。")
    saved = workflow.current_revision(manifest, 5)
    gen = workflow.current_revision(manifest, 4)
    previous = workflow.current_revision(manifest, 3)
    failure = job.reconciliation_failure if job else None
    payload = {"project": root.parent.name, "manifest": manifest_sha, "revision": (saved or {}).get("revision"),
               "report_sha": None, "model_sha": None, "case_id": case_id, "rows": [], "targets": [],
               "status": "evidence_missing", "scope": "failed_run" if job else None, "mismatch_count": None,
               "mismatch_examples": [], "truncated": None, "first_divergence": None, "dependencies": {}}
    if job:
        root_case = failure.get("case_id")
        if job.reconciliation_manifest != manifest_sha or (case_id and case_id != root_case):
            raise ValueError("对账任务已失效，请重新执行或选择已保存的报告。")
        payload.update({key: failure[key] for key in ("stage", "reason", "completed_case_count")},
                       job_id=job.id, case_id=root_case, status="failed")
    elif (not saved or str(saved["revision"]) != str(revision) or saved["artifact"]["json_sha256"] != report_sha
          or workflow.upstream_revision_changes(manifest, saved)):
        raise ValueError("对账报告已失效，请刷新。")

    def finish():
        return evidence.stamps, payload, workflow.hash_bytes(workflow.json_bytes(payload))

    baseline = bool(job and failure.get("baseline_artifact"))
    if baseline and (not saved or saved["revision"] != failure["baseline_revision"]
                     or saved["artifact"] != failure["baseline_artifact"]):
        raise ValueError(_CHANGED)
    if job:
        model = gen["artifact"]["json_sha256"] if gen else ""
        if job.reconciliation_model != model:
            raise ValueError(_CHANGED)
        ref = failure.get("report")
        if ref and not Path(ref["path"]).resolve().is_relative_to(root / "stage5" / "cases"):
            raise ValueError(_CHANGED)
        if not baseline and (not ref or not evidence.present(ref["path"])):
            payload["evidence_reason"] = "case_receipt_unavailable"
            return finish()
    if not gen or workflow.upstream_revision_changes(manifest, gen):
        raise ValueError(_CHANGED)
    source = manifest["source"]
    source_sha = source["workbook_sha256"]
    generation = _artifact(evidence, root, gen)
    generation["sha"] = gen["artifact"]["json_sha256"]
    generation["design_sha"] = (previous or {}).get("artifact", {}).get("json_sha256")
    if generation.get("source_sha256", source_sha) != source_sha:
        raise ValueError(_CHANGED)
    workbook = gen.get("input_files", {}).get("source_workbook")
    if workbook:
        if workbook.get("sha256") != source_sha:
            raise ValueError(_CHANGED)
        evidence.ref(workbook, verify_only=True)
    folder = Path(generation["bundle"]["path"]).resolve()
    files = generation["bundle"]["files"]

    def bundle(name, **kwargs):
        if name in files:
            return evidence.ref({"path": folder / name, "sha256": files[name]}, parent=folder, **kwargs)

    if not folder.is_relative_to(root / "stage4"):
        raise ValueError(_CHANGED)
    model = bundle("model_manifest.json")
    model_sha = files.get("model_manifest.json")
    if not model or model.get("source_sha256") != source_sha or any(
            files.get(name) != sha for name, sha in model.get("files", {}).items()):
        raise ValueError(_CHANGED)
    payload["model_sha"] = model_sha

    record = None
    if baseline:
        ref, receipt = None, _artifact(evidence, root, saved)
        payload["report_sha"] = saved["artifact"]["json_sha256"]
    elif job:
        ref = failure["report"]
    else:
        saved_report = _artifact(evidence, root, saved)
        if (saved_report.get("schema_version") != _SCHEMA
                or saved_report.get("stage4_artifact_sha256") != generation["sha"]
                or saved_report.get("source_sha256") != source_sha
                or saved_report.get("stage4_bundle_manifest_sha256", model_sha) != model_sha):
            raise ValueError(_CHANGED)
        payload["report_sha"] = report_sha
        payload["approval"] = {r["reviewer"]: r["decision"] for r in saved.get("decisions", [])
                               if r.get("artifact_sha256") == report_sha
                               and r.get("artifact_md_sha256") == saved["artifact"]["md_sha256"]}
        if saved_report.get("execution_mode") == "exact_cases":
            payload["scope"] = "exact_cases"
            cases = saved_report.get("cases") or []
            if not cases:
                payload["reason"] = "case_receipt_unavailable"
                return finish()
            if not case_id and len(cases) == 1:
                payload["case_id"] = case_id = cases[0]["case_id"]
            selected = [item for item in cases if item.get("case_id") == case_id]
            if len(selected) != 1:
                raise ValueError("请选择当前报告中的一个情景。")
            record = selected[0]
            ref = record.get("report")
        else:
            if case_id:
                raise ValueError("保存情景没有独立回执可供选择。")
            payload["scope"] = "baseline_only" if saved_report.get("acceptance_scope") == "baseline_only" else "saved_scenario"
            receipt = saved_report
            ref = None
    if (job and not baseline) or record:
        if ref and not Path(ref["path"]).resolve().is_relative_to(root / "stage5" / "cases"):
            raise ValueError(_CHANGED)
        if not ref or not evidence.present(ref["path"]):
            payload["evidence_reason"] = "case_receipt_unavailable"
            return finish()
        if record and not any((ref.get("path"), ref.get("sha256")) == (item.get("path"), item.get("sha256"))
                              for item in saved.get("input_files", {}).values()):
            raise ValueError(_CHANGED)
        receipt = evidence.ref(ref, parent=root / "stage5" / "cases")
        if job:
            if (receipt.get("exact_case") or {}).get("case_id") != payload["case_id"]:
                raise ValueError(_CHANGED)
            payload["report_sha"] = ref["sha256"]
    layout = bundle("input_layout.json") or {}
    generation["semantic_plan"] = gen.get("input_files", {}).get("semantic_plan")
    variant, trace, plan = _bound_receipt(record, receipt, layout, generation, model_sha, source_sha, evidence, root)
    variant_id = variant.get("variant_id")
    metadata = {}
    if variant_id:
        metadata = bundle(f"variant_{variant_id}.json") or {}
        if (not metadata or metadata.get("source_sha256") != source_sha
                or metadata.get("trace_sha256") != variant.get("trace_sha256")
                or metadata.get("driver_sha256") != variant.get("driver_sha256")
                or _canonical_hash(metadata) != variant.get("variant_metadata_sha256")):
            raise ValueError(_CHANGED)
    suffix = f"_{variant_id}" if variant_id else ""
    for name in ("model.py", "runtime.py", "modular_runtime.py", "input_adapter.py", "source_values.json",
                 "adapter_metadata.json", "external_values.json", "private_fixed_literals.json"):
        bundle(name, verify_only=True)
    _, pricing = _program(bundle, f"pricing{suffix}", "run_pricing")
    formulas = _program(bundle, f"formula_families{suffix}", "FAMILY_FUNCTIONS")
    source_map, family = bundle("source_map.json") or {}, bundle("family_manifest.json") or {}
    design = _artifact(evidence, root, previous).get("design", {}) if previous else {}
    boundary = ((previous or {}).get("input_files") or {}).get("confirmed_input_boundary_json")
    variables = evidence.ref(boundary).get("variables") if boundary else design.get("variables")
    targets, rows, roots, cells = _target_rows(generation.get("target_names") or [], design, layout, source_map,
                                               metadata, plan, trace, receipt)
    dependencies, reads = _dependencies(trace, roots, cells, variables, targets, layout.get("raw_bindings", []))
    samples = receipt.get("mismatch_examples") or []
    total = receipt.get("mismatch_count")
    payload.update(case_report_sha=ref["sha256"] if ref else payload["report_sha"], variant_id=variant_id, rows=rows,
                   targets=targets, dependencies=dependencies, receipt_status=receipt.get("status"),
                   mismatch_count=total, mismatch_examples=[_mismatch_sample(item) for item in samples[:50]],
                   truncated=total > min(len(samples), 50) if type(total) is int else None,
                   first_divergence=_first(receipt, reads, lambda key: _generated_function(
                       key, pricing, formulas, variant_id, metadata, family, source_map,
                       variable_shapes=layout.get("variable_shapes"))))
    if not job:
        payload["status"] = receipt.get("status") or "unknown"
    return finish()
