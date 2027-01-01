"""Plan unconditional precedents and prove conflicting IF guards from bound operators."""

import ast
from collections import defaultdict
from hashlib import sha256
import json
from struct import calcsize
import sys

from openpyxl.utils.cell import get_column_letter

from excel_to_act.references import static_range
from excel_to_act.steps.calculation_scope import VERSION as SCOPE_EVIDENCE_VERSION
from excel_to_act.steps.step3.calculation import CalculationBlocked, ExcelError, OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step3.operators import ARRAY_AGGREGATES
from excel_to_act.steps.step4.modular_runtime import CONDITIONAL_AGGREGATES, criteria_range_operand


CONSTRAINTS_VERSION = "step5.execution_constraints.v1"


def constraint_json(value):
    return json.dumps(value, allow_nan=False, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def constraint_digest(value):
    return sha256(constraint_json(value).encode()).hexdigest()


_DIGEST_FRAGMENTS = 4096
_DIGEST_CHARS = 16 * 1024
_POINTER_BYTES = calcsize("P")
_STRING_OVERHEAD = sys.getsizeof("\U0001f642")
_ORDER_ITEM_BYTES = sys.getsizeof((None, None)) + 2 * _POINTER_BYTES


def constraint_digest_buffer_bytes(*values):
    """Bound the overlapping ordering and fragment buffers of sequential canonical digests."""
    def scalar_chars(value):
        if isinstance(value, str):
            return 6 * len(value) + 3
        if type(value) is int:
            return value.bit_length() + 3
        return 32

    def profile(value):
        if isinstance(value, dict):
            ordering = widest = converted_key = 0
            for key, child in value.items():
                child_ordering, child_widest = profile(child)
                ordering = max(ordering, child_ordering)
                key_chars = scalar_chars(key)
                widest = max(widest, child_widest, key_chars)
                if not isinstance(key, str):
                    converted_key = max(converted_key, _STRING_OVERHEAD + 4 * key_chars)
            # JSONEncoder keeps a sorted items list alive while it encodes nested values.
            owned = sys.getsizeof([]) + len(value) * _ORDER_ITEM_BYTES + converted_key
            return owned + ordering + 1024, widest
        if isinstance(value, (list, tuple)):
            ordering = widest = 0
            for child in value:
                child_ordering, child_widest = profile(child)
                ordering = max(ordering, child_ordering)
                widest = max(widest, child_widest)
            return ordering + 1024, widest
        return 0, scalar_chars(value)

    groups = sys.getsizeof([]) + _DIGEST_FRAGMENTS * (_STRING_OVERHEAD + 2 * _POINTER_BYTES)
    # Fragment text, joined Unicode, and UTF-8 bytes may coexist.
    chunk = groups + 12 * _DIGEST_CHARS + _STRING_OVERHEAD + sys.getsizeof(b"")
    # One encoder fragment and its string prefix can be produced before the next flush.
    outstanding = max((order + 8 * widest for order, widest in map(profile, values)), default=0)
    return chunk + outstanding


def streaming_constraint_digest(value):
    """Hash the canonical constraint JSON without materializing the serialized document."""
    encoder = json.JSONEncoder(ensure_ascii=False, allow_nan=False, sort_keys=True, separators=(",", ":"))
    digest = sha256()
    chunk = []
    chars = 0
    for fragment in encoder.iterencode(value):
        if len(chunk) == _DIGEST_FRAGMENTS or chars + len(fragment) > _DIGEST_CHARS:
            digest.update("".join(chunk).encode())
            chunk.clear()
            chars = 0
        if len(fragment) > _DIGEST_CHARS:
            for start in range(0, len(fragment), _DIGEST_CHARS):
                digest.update(fragment[start:start + _DIGEST_CHARS].encode())
        else:
            chunk.append(fragment)
            chars += len(fragment)
        del fragment
    digest.update("".join(chunk).encode())
    return digest.hexdigest()


def operation_facts(tree):
    """Record both conditional arms, physical reads, and the operations that constrain order."""
    reads, barriers = [], set()

    def visit(node, guard=()):
        kind, *args = node
        if kind in {"reference", "columns"}:
            address = args[0].address.casefold()
            reads.append({"address": address, "guard": guard})
            return kind, address
        if kind == "range":
            barriers.add("dynamic_read")
            return kind, *(visit(child, guard) for child in args)
        if kind == "name":
            return kind, args[0].casefold()
        if kind == "literal" and isinstance(args[0], ExcelError):
            barriers.add("possible_error")
            return "error", args[0].code
        if kind in {"unary", "binary"}:
            if args[0] in {"/", "^"}:
                barriers.add("possible_error")
            return kind, args[0], *(visit(child, guard) for child in args[1:])
        if kind == "array":
            return kind, tuple(tuple(visit(child, guard) for child in row) for row in args[0])
        if kind != "call":
            return node
        op, children = args[:2]
        op = op.upper().removeprefix("_XLFN.")
        if op in {"IF", "IFERROR", "IFNA"}:
            barriers.add("short_circuit")
            paths = ("condition", "true", "false") if op == "IF" else ("value", "on_error")
            return kind, op, tuple(visit(child, (*guard, f"{op}.{paths[index]}"))
                                   for index, child in enumerate(children))
        if op in {"INDEX", "INDIRECT", "OFFSET", "LOOKUP", "MATCH", "VLOOKUP", "HLOOKUP", "XLOOKUP"}:
            barriers.add("dynamic_read")
        if op.startswith(("SUM", "COUNT", "AVERAGE")):
            barriers.add("aggregation_order")
        if op in {"MOD", "ROUND"}:
            barriers.add("possible_error")
        return kind, op, tuple(visit(child, guard) for child in children)

    operation = visit(tree)
    return {"operation_sha256": constraint_digest(operation),
            "reads": [{"address": read["address"], "guard": list(read["guard"])} for read in reads],
            "ordered_barriers": sorted(barriers)}


def execution_constraints(scope, binding, groups, targets, schedule, candidates):
    """Keep potential strategies versioned and separate from the selected execution."""
    return {"schema_version": CONSTRAINTS_VERSION, "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
            "scope": scope, "binding": binding, "groups": groups, "targets": targets,
            "schedule": schedule, "candidates": candidates}


def bound_operations(programs, addresses):
    return {address: operation_facts(programs[address]) for address in sorted(addresses)}


def _contains(outer, inner):
    return (outer is not None and inner is not None and outer.sheet.casefold() == inner.sheet.casefold()
            and outer.min_row <= inner.min_row <= inner.max_row <= outer.max_row
            and outer.min_col <= inner.min_col <= inner.max_col <= outer.max_col)


def formal_execution_constraints(scope, binding, calculation, compiled, cells, targets):
    """Project Step 4 evidence only onto matching cells and logical bindings in this variant."""
    from excel_to_act.steps.step4.exact_case_schedule import grouped_cell_order
    from excel_to_act.steps.step4.modular_compiler import _RectangleBinding

    members = compiled["formula_members"]
    ordinary = [cell for cell in cells if cell["role"] == "ordinary_formula"]
    grouped_steps = compiled["calculation_steps"]
    steps = compiled.get("rendered_hybrid_steps", grouped_steps)
    python_order = compiled.get("python_group_order", {})
    ordered = grouped_cell_order(steps, ordinary, python_order=python_order)
    programs = {address: member["formula"] for address, member in members.items()}
    operations = bound_operations(programs, members)
    groups = {}
    for cell in ordered:
        address, owner = cell["address"], cell["variable_id"]
        member = members[address]
        group = groups.setdefault(owner, {"members": [], "dependencies": set(), "ordered_barriers": set()})
        bound_refs = {}
        for ref, refs in member["reference_bindings"].items():
            if isinstance(refs, _RectangleBinding):
                points = (refs.first,)
                geometry = [refs.logical_shape, refs.dimensions]
            else:
                points = tuple(point for row in refs for point in row)
                geometry = list(ref.shape)
            group["dependencies"].update(point.variable_id for point in points
                                         if point.role not in {"source_literal", "adapter_metadata"})
            bound_refs[ref.address.casefold()] = [geometry, [
                [point.variable_id, list(point.indices), point.role, point.source_address] for point in points]]
        group["dependencies"].update(_variables(member["named_bindings"]))
        facts = operations[address]
        group["members"].append({**cell, **facts, "family": member["source_family_id"],
                                 "reference_bindings": bound_refs, "named_bindings": member["named_bindings"]})
        group["ordered_barriers"].update(facts["ordered_barriers"])
    for cell in cells:
        if cell["role"] == "array_follower":
            group = groups[cell["variable_id"]]
            group["members"].append(cell)
            group["ordered_barriers"].add("array_binding")

    classification = calculation.get("objects", {})
    scope_evidence = calculation.get("scope_evidence") or {}
    inputs = scope_evidence.get("inputs", {})
    if (scope_evidence.get("basis") == "approved_static_programs"
            and calculation.get("summary", {}).get("operator_semantics_version") != OPERATOR_SEMANTICS_VERSION):
        raise CalculationBlocked("Step 4 execution evidence uses stale operator semantics")
    reuse, rejected = [], {}
    for owner, group in groups.items():
        actual = group["dependencies"]
        group.update(dependencies=sorted(actual), ordered_barriers=sorted(group["ordered_barriers"]))
        evidence = classification.get(owner, {}).get("scope_evidence") or {}
        locations = tuple(static_range(address, "") for address in evidence.get("sources", ()))
        if (evidence.get("schema_version") != SCOPE_EVIDENCE_VERSION
                or not all(any(_contains(region, static_range(cell["address"], "")) for region in locations)
                           for cell in group["members"])):
            rejected[owner] = ["no Step 4 evidence for the bound source extent and object"]
            continue
        dependency = evidence["dependencies"]
        known = classification.keys() | inputs.keys()
        unlisted = actual - set(dependency["direct"])
        if unlisted & known and evidence["reuse"]["status"] == "candidate" and scope["kind"] != "exact_case":
            raise CalculationBlocked(f"{owner}: Step 4 dependencies conflict with current formula bindings")
        group["step4"] = {key: value for key, value in evidence.items()
                          if key in {"dependencies", "geometry", "schedule", "variation", "reuse", "retention"}}
        if "array_binding" in group["ordered_barriers"]:
            rejected[owner] = ["array binding retained"]
        elif evidence["reuse"]["status"] != "candidate":
            rejected[owner] = evidence["reuse"]["reasons"]
        elif unlisted or scope["kind"] == "exact_case":
            rejected[owner] = ["bound reads are outside the Step 4 proof for this request"]
        else:
            reuse.append(owner)

    output_bounds = scope_evidence.get("outputs", {})
    output_rows, bounded, denied = [], [], {}
    for ordinal, (name, (owner, indices)) in enumerate(targets.items()):
        output = {"name": name, "variable_id": owner, "indices": list(indices), "ordinal": ordinal}
        record = next((row for row in output_bounds.values() if owner in row["refs"] and any(
            _contains(static_range(start, ""), static_range(cell["address"], ""))
            for cell in groups.get(owner, {}).get("members", ()) if cell["indices"] == list(indices)
            for start in row["start_cells"])), None)
        candidate = record["target_only"] if record else {}
        used_groups = {owner}
        if record:
            used_groups.update(classification.keys() & set(record["upstream_objects"]))
        proved_groups = all("step4" in groups.get(key, {}) for key in used_groups)
        if candidate.get("status") == "candidate" and proved_groups and scope["kind"] != "exact_case":
            output["target_only"] = candidate
            bounded.append(name)
        else:
            denied[name] = candidate.get("reasons") or ["no bound termination proof for this output"]
        output_rows.append(output)

    loop_fields = ("loop_axis", "loop_dimension", "loop_start", "loop_stop")
    schedule = {"ordered_members": [cell["address"] for cell in ordered],
                "loop_steps": [{field: step[field] for field in loop_fields}
                               for step in steps if step["loop_axis"] is not None],
                "array_followers": [cell for cell in cells if cell["role"] == "array_follower"],
                "request_position": "retain original request and output order",
                "shard_boundaries": "existing runtime boundaries",
                "buffers": "request-local calculation values"}
    if "rendered_hybrid_steps" in compiled:
        schedule["grouped_ordered_members"] = [
            cell["address"] for cell in grouped_cell_order(grouped_steps, ordinary, python_order=python_order)]
        segments, start = [], 0
        for step in steps:
            stop = start + sum(len(calls) for node in step["nodes"] for _, calls in node["families"])
            segment = {"start": start, "stop": stop, "pass_id": step["pass_id"], "device": "cpu"}
            if step["loop_axis"] is not None:
                segment["loop"] = {field: step[field] for field in loop_fields}
            if "hybrid_group" in step:
                segment.update(device="cuda", hybrid_group=step["hybrid_group"], fallback="cpu")
            segments.append(segment)
            start = stop
        schedule["segments"] = segments
    candidates = {
        "reuse": {"eligible": sorted(reuse), "rejections": rejected,
                  "requires": ["same bound sources and values", "same guards and observations",
                               "same verified axis and period coordinates"]},
        "terminate": {"eligible": bounded, "rejections": denied,
                      "requires": ["same verified target-only observation and original reduction order"]},
        "reorder": {"eligible": [], "rejections": ["preserve reviewed dependency and observation order"],
                    "requires": ["independent paths and observation order"]},
    }
    sealed = {**binding, "members_sha256": constraint_digest(cells),
              "operations_sha256": constraint_digest(operations)}
    return execution_constraints(scope, sealed, groups, output_rows, schedule, candidates)


def _predicate(node):
    # Limit proofs to deterministic, case-insensitive named text comparisons.
    if node[:2] == ("binary", "=") and node[2][0] == "name" and node[3][0] == "literal":
        if isinstance(node[3][1], str):
            return ((node[2][1].casefold(), node[3][1].casefold()),)
    if node[:2] == ("call", "AND"):
        tests = [_predicate(child) for child in node[2]]
        if tests and all(tests):
            return tuple(pair for test in tests for pair in test)
    return None


def _variables(binding):
    if isinstance(binding, dict):
        if "variable_id" in binding:
            yield binding["variable_id"]
        for item in binding.values():
            yield from _variables(item)
    elif isinstance(binding, list):
        for item in binding:
            yield from _variables(item)


def execution_plan(programs, calls, names, targets):
    """Use every possible read for proofs, only inevitable reads for scheduling."""
    slots = {call[0]: slot for slot, call in enumerate(calls)}
    named = {key: set(_variables(binding)) for key, binding in names.items()}
    readers = defaultdict(set)
    predicates = {}
    required = [[] for _ in calls]
    columns = defaultdict(set)
    for addr, owner, *_ in calls:
        columns[addr.rstrip("0123456789")].add(owner)

    def read(owner, guards):
        readers[owner].add((consumer, guards))

    def visit(node, guards=(), eager=True, flatten=False, geometry=False):
        kind = node[0]
        if kind in {"reference", "columns"}:
            if geometry:
                return
            ref = node[1]
            for col in range(ref.min_col, ref.max_col + 1):
                prefix = f"{ref.sheet.casefold()}!{get_column_letter(col)}"
                if ref.max_row - ref.min_row + 1 == 1_048_576:
                    for owner in columns[prefix]:
                        read(owner, guards)
                else:
                    for row in range(ref.min_row, ref.max_row + 1):
                        dep = slots.get(f"{prefix}{row}")
                        if dep is not None:
                            read(calls[dep][1], guards)
                            if eager and (flatten or ref.single):
                                required[slot].append(dep)
        elif kind == "name":
            key = node[1].casefold()
            if geometry and names.get(key, {}).get("kind") in {"table", "vector", "criteria_columns"}:
                return
            for owner in named.get(key, ()):
                read(owner, guards)
        elif kind in ("binary", "unary"):
            for arg in node[2:]:
                visit(arg, guards, eager)
        elif kind == "range":
            start, end = node[1:]
            if not (start[0] == "reference" and end[:2] == ("call", "OFFSET") and end[2]
                    and end[2][0][:2] == start[:2]):
                # A computed range may include additional cells between its endpoints.
                for owner in candidates:
                    read(owner, ())
            visit(start, guards, False)
            visit(end, guards, False)
        elif kind == "call":
            op, args = node[1:3]
            if op == "IF":
                test = _predicate(args[0])
                if test and len(node) == 4:
                    predicates[node[3]] = (consumer, test)
                visit(args[0], guards, eager)
                for i, arg in enumerate(args[1:]):
                    visit(arg, guards + ((test, i == 0),) if test else guards, False, geometry=geometry)
                return
            if op == "INDIRECT":
                text = args[0]
                suffix = (text[3][1].casefold() if text[:2] == ("binary", "&")
                          and text[3][0] == "literal" and isinstance(text[3][1], str) else "")
                for name, owners in named.items():
                    if name.endswith(suffix):
                        for owner in owners:
                            read(owner, guards)
            if op == "OFFSET":
                if len(args) == 3 and args[0][0] == "reference" and args[2] == ("literal", 0):
                    ref = args[0][1]
                    for col in range(ref.min_col, ref.max_col + 1):
                        for owner in columns[f"{ref.sheet.casefold()}!{get_column_letter(col)}"]:
                            read(owner, guards)
                else:
                    for owner in candidates:
                        read(owner, ())
            for i, arg in enumerate(args):
                if op in {"ROW", "ROWS"}:
                    visit(arg, guards, False, geometry=True)
                    continue
                if op == "COUNT" or op in CONDITIONAL_AGGREGATES and criteria_range_operand(op, i):
                    visit(arg, guards, False)
                    continue
                aggregate = op in ARRAY_AGGREGATES
                always = aggregate or (
                    i == 0 and op in ("IFERROR", "IFNA", "AND", "OR", "VLOOKUP", "MATCH"))
                visit(arg, guards, eager and always, aggregate)

    candidates = {call[1] for call in calls}
    for slot, (address, consumer, *_) in enumerate(calls):
        visit(programs[address])

    roots = set(targets.values())
    conflicts = {}
    for site, (owner, test) in predicates.items():
        incoming = readers[owner]
        if owner in roots or not incoming:
            continue
        for selected in (True, False):
            if all((test, selected) in guards for _, guards in incoming):
                outcome = "false" if selected else "true"
                conflicts[f"{site}/{outcome}"] = dict(
                    object=owner, readers=sorted({key for key, _ in incoming}),
                    condition=[list(pair) for pair in test], required=selected)
    # Iterative postorder preserves long projection chains. The demand evaluator
    # still checks cycles and resolves selected table rows and conditional arms.
    order, seen = [], set()
    for root, call in enumerate(calls):
        if call[1] not in roots:
            continue
        stack = [(root, False)]
        while stack:
            current, ready = stack.pop()
            if ready:
                order.append(current)
            elif current not in seen:
                seen.add(current)
                stack.append((current, True))
                stack.extend((child, False) for child in reversed(required[current]))
    return order, conflicts


def _helper(node):
    if isinstance(node, ast.Call) and isinstance(node.func, ast.Attribute):
        return node.func.attr
    return None


def optimize_families(functions, layout, metadata):
    """Specialize the mapped expression once per family, after binding logical axes."""
    names = layout["named_bindings"]
    groups = metadata.get("groups", {})
    contract = layout["variable_contract"]
    overrides = {spec["bindings"][0]["address"] for spec in contract["mutable"].values()}
    mutable = {x["variable_id"] for x in layout["raw_bindings"] if x["address"] in overrides}
    fixed = ({x["variable_id"] for x in layout["raw_bindings"]} - mutable
             - contract["external_specs"].keys() - {call[1] for call in layout["calls"]})
    stable = {key for key, spec in names.items() if
              (spec["kind"] == "variable" and spec["variable_id"] in fixed
               and not layout["variable_shapes"][spec["variable_id"]])
              or (spec["kind"] == "vector" and all("adapter_metadata_group" in item for item in spec["items"]))}
    slots = {"__shared__": {}, "__invariants__": {}}

    class BindLabels(ast.NodeTransformer):
        resolved = 0

        def visit_Call(self, node):
            self.generic_visit(node)
            if _helper(node) != "indirect":
                return node
            text = node.args[0].body
            if _helper(text) != "binary" or text.args[0].value != "&":
                return node
            header, suffix = text.args[1].body, text.args[2].body
            if _helper(header) != "adapter_metadata" or _helper(suffix) != "literal":
                return node
            try:
                index, = ast.literal_eval(header.args[2])
                label = groups[header.args[1].value]["values"][index]
                end = ast.literal_eval(suffix.args[0])
            except (ValueError, TypeError, IndexError, KeyError):
                return node
            if isinstance(label, str) and isinstance(end, str) and (label + end).casefold() in names:
                self.resolved += 1
                lookup = ast.parse(f"runtime.lookup_name(values, {(label + end).casefold()!r})", mode="eval").body
                resolve = node.args[1].body
                if _helper(resolve) == "reference_argument":
                    resolve.args[0] = lookup
                    return resolve
                return lookup
            return node

    class Optimize(ast.NodeTransformer):
        def visit_Call(self, node):
            helper = _helper(node)
            if helper == "lookup_name" and isinstance(node.args[1], ast.Constant):
                spec = names[node.args[1].value]
                if spec["kind"] == "variable" and spec["variable_id"] in layout["variable_shapes"]:
                    return ast.Subscript(node.args[0], ast.Constant(spec["variable_id"]), ast.Load())
            if helper in {"match", "excel_if", "excel_and", "excel_or", "binary"}:
                nodes = list(ast.walk(node))
                if not any(isinstance(n, ast.Name) and n.id not in {"values", "runtime"} for n in nodes):
                    # Branch masks and all policy/scenario values are request-local.
                    shared = all(_helper(n) in {None, "literal", "adapter_metadata", "match", "binary"}
                                 or (_helper(n) == "lookup_name" and n.args[1].value in stable) for n in nodes)
                    cache = "__shared__" if shared else "__invariants__"
                    expression = ast.unparse(node)
                    key = slots[cache].setdefault(expression, len(slots[cache]))
                    return ast.parse(f"runtime.once(values[{cache!r}], {key}, lambda: {expression})", mode="eval").body
            self.generic_visit(node)
            if helper == "binary":
                operands = []
                for arg in node.args[1:]:
                    value = arg.body
                    if _helper(value) == "logical_reference" and not value.args[2].elts:
                        item = value.args[0]
                        for index in value.args[1].elts:
                            item = ast.Subscript(item, index, ast.Load())
                        value = item
                    operands.append(ast.Call(ast.Attribute(ast.Name("runtime", ast.Load()), "reference_value",
                                                         ast.Load()), [value], []))
                node.func.attr = "binary_values"
                node.args[1:] = operands
            return node

    labels = BindLabels()
    optimize = Optimize()
    for key, source in functions.items():
        tree = optimize.visit(labels.visit(ast.parse(source)))
        functions[key] = ast.unparse(tree) + "\n"
    return dict(bound_labels=labels.resolved, shared_expressions=len(slots["__shared__"]),
                request_expressions=len(slots["__invariants__"]))
