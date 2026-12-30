"""Select independently parallel numeric work in the checked Python calculation order."""

from collections import defaultdict, namedtuple
from itertools import groupby
import json
from math import isfinite
from pathlib import Path
from sys import float_info

from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter

from excel_to_act.references import CellRange
from excel_to_act.steps.step3.calculation import ExcelError as SourceError, _parse_reference
from excel_to_act.steps.step4.gpu_program import _cuda_expression
from excel_to_act.steps.step4.modular_compiler import _RectangleBinding, _address_key
from excel_to_act.steps.step4.modular_runtime import COMPARE_ORDERS, ExcelError, index_window

_Vector = namedtuple("_Vector", "expression addresses inputs bindings")


def _pack(columns, width):
    """Compress equal bindings along either axis, never equal observed values."""
    flat = tuple(item for column in columns for item in column)
    if all(item == flat[0] for item in flat):
        return flat[:1], "0"
    if all(column == columns[0] for column in columns):
        return columns[0], "i" if len(columns) == 1 else f"i % {width}"
    if all(all(item == column[0] for item in column) for column in columns):
        return tuple(column[0] for column in columns), f"i / {width}"
    return flat, "i"


def _kernel(vectors):
    first = vectors[0]
    width = len(first.addresses)
    outputs = {v.addresses: index for index, v in enumerate(vectors)}
    internal = set().union(*outputs)
    parallel = all(v.expression == first.expression and all(internal.isdisjoint(c) for c in v.inputs)
                   for v in vectors)
    lanes = width * len(vectors) if parallel else width
    if parallel:
        stages = [(first.expression, zip(*(v.inputs for v in vectors), strict=True))]
    else:
        stages = [(v.expression, [(column,) for column in v.inputs]) for v in vectors]
    bindings = {key: value for v in vectors for key, value in v.bindings.items()}
    packed, slots, functions, body = [], {}, [], []
    for stage, (expr, operands) in enumerate(stages):
        args = []
        for columns in operands:
            keys, index = _pack(columns, width)
            if not internal.isdisjoint(keys):
                producer = outputs.get(keys)
                if producer is None or producer >= stage or index != "i":
                    return None  # A cross-point or unproven edge cannot be fused.
                args.append(f"y{producer}")
            else:
                if keys not in slots:
                    slots[keys] = len(packed)
                    packed.extend(bindings[key] for key in keys)
                args.append(f"x[{slots[keys]} + {index}]")
        params = ", ".join(f"double x{i}" for i in range(len(args)))
        functions.append(f"__device__ double f{stage}({params}) {{ return {expr}; }}")
        body.append(f"double y{stage} = f{stage}({', '.join(args)});")
        body.append(f"out[{stage * lanes} + i] = y{stage};")
    source = "\n".join([*functions, 'extern "C" __global__ void calculate(const double* x, double* out) {',
                        "int i = blockIdx.x * blockDim.x + threadIdx.x;",
                        f"if (i >= {lanes}) return;", *body, "}"])
    return source, packed, lanes


def _match_prefix(match, length):
    """Union the searched prefixes of one scalar or rectangular MATCH observation."""
    mode = match.get("match_type")
    if type(mode) is not int:
        return 0
    if mode in (-1, 1):
        return length  # Approximate searches retain their original range dependency.
    if mode != 0 or "lookup_value" not in match or "matched_index" not in match:
        return 0
    keys, positions = match["lookup_value"], match["matched_index"]
    if not isinstance(keys, list):
        keys, positions = [[keys]], [[positions]]
    if not isinstance(positions, list) or not keys or len(keys) != len(positions) or not isinstance(keys[0], list):
        return 0
    width, end = len(keys[0]), 0
    for row, indices in zip(keys, positions, strict=True):
        if not isinstance(row, list) or not isinstance(indices, list) or len(row) != width or len(indices) != width:
            return 0
        for key, index in zip(row, indices, strict=True):
            if isinstance(key, dict):
                if "excel_error" not in key or key != index:
                    return 0
                continue  # A propagated error key never searches the vector.
            if isinstance(key, list):
                return 0
            if index == {"excel_error": "#N/A"}:
                end = length  # A genuine miss exhausted the candidates.
            elif type(index) is int and 1 <= index <= length:
                end = max(end, index)
            else:
                return 0
    return end


def _number_literal(node):
    return node[0] == "literal" and type(node[1]) in (int, float) and isfinite(node[1])


def _locked_number(node, member, locked_inputs):
    if _number_literal(node):
        return node[1]
    if node[0] == "reference" and node[1].single:
        binding = member["reference_bindings"].get(node[1])
        if binding and binding[0][0].role == "raw_input":
            return locked_inputs.get(_address_key(node[1].address))


def _caught_fallback(event):
    error = event.get("caught_error")
    return (event.get("selected_argument") == 2 and bool(error)
            and (event.get("function") == "IFERROR" or event.get("function") == "IFNA" and error == "#N/A"))


def _observed_reads(member, key, branches, resolve_name, lookups, windows, locked_inputs, fixed_error=None):
    """Return the remaining MATCH observations, [] for no use, or None for a full read."""
    events = iter(branches)
    valid = True
    uses, discarded = [], set()
    matches = lookups.get(key, ())

    def bound_range(node):
        if node[0] == "reference":
            return node[1]
        if node[0] == "name" and node[1].casefold() in member["named_bindings"]:
            return resolve_name(node[1], member["source_ref"].sheet)

    def selector(node):
        if node[0] in ("literal", "reference"):
            return _locked_number(node, member, locked_inputs)
        if node[:2] == ("call", "MATCH") and (candidates := bound_range(node[2][1])):
            records = lookups.get(candidates.address.casefold(), ())
            if len(records) == 1 and 1 in candidates.shape:
                match = records[0]
                position = match.get("matched_index")
                if (type(match.get("match_type")) is int and match["match_type"] == 0 and "lookup_value" in match
                        and not isinstance(match["lookup_value"], (list, dict))
                        and type(position) is int and 1 <= position <= max(candidates.shape)):
                    return position

    def selected_window(args):
        ref = bound_range(args[0])
        if not ref:
            return None
        positions = [selector(arg) for arg in args[1:]]
        if None in positions:
            return None
        window = index_window(ref.shape, positions[0], positions[1:])
        if isinstance(window, ExcelError):
            return None
        (r, c), (height, width), _ = window
        row, col = ref.min_row + r, ref.min_col + c
        selected = CellRange(ref.sheet, row, col, row + height - 1, col + width - 1)
        return selected if selected.address.casefold() in windows else None

    def record(ref, conditional, use):
        if use and ref and ref.address.casefold() == key:
            uses.append("branch" if conditional and use == "value" else use)

    def visit(node, conditional=False, use="value", count_operand=False):
        nonlocal valid
        if node[0] in ("reference", "name"):
            record(bound_range(node), conditional, use)
        elif node[0] == "call":
            name = node[1].upper().removeprefix("_XLFN.")
            args = node[2]
            if name in ("IF", "IFERROR", "IFNA"):
                # The decision follows its condition or primary value, even for nested calls.
                start = len(uses)
                visit(args[0], conditional, "value" if name == "IF" else use)
                event = next(events, {})
                arm = event.get("selected_argument")
                site = node[3] if len(node) > 3 else None
                if (event.get("function") != name or "selected_argument" not in event or event.get("array_condition")
                        or (site and event.get("site") and site.rsplit(":", 2)[-2:] != event["site"].rsplit(":", 2)[-2:])):
                    valid = False
                elif count_operand and name != "IF" and args[0][0] == "reference" and not args[0][1].single:
                    valid = False  # COUNT on an error array can execute the fallback before its event.
                elif arm is None and name == "IF" and (len(args) == 2 or event.get("condition_error")):
                    return
                elif type(arm) is not int or arm not in (1, 2) or (name == "IF" and arm >= len(args)):
                    valid = False
                elif name == "IF" or arm == 2:
                    if fixed_error and _caught_fallback(event) and fixed_error(args[0], event["caught_error"], name):
                        # Only this occurrence is discarded. The fallback can read the same range.
                        discarded.update(range(start, len(uses)))
                    visit(args[arm if name == "IF" else 1], True, use)
                return
            if name == "INDEX" and (selected := selected_window(args)):
                # The source supplies geometry. MATCH still observes its own search prefix.
                for arg in args[1:]:
                    visit(arg, conditional)
                record(selected, conditional, use)
                return
            static_index = name == "INDEX" and all(_number_literal(a) and a[1] >= 1 for a in args[1:])
            for index, arg in enumerate(args):
                # These arguments can be skipped on an earlier error. Do not guess their decisions.
                if (name in ("OFFSET", "INDIRECT") and index) or (name == "MATCH" and index == 2):
                    if arg[0] not in ("literal", "reference", "name"):
                        valid = False
                    continue
                operand = "match" if name == "MATCH" and index == 1 else "value"
                if name in ("ROW", "ROWS", "OFFSET") or static_index and index == 0:
                    operand = None
                visit(arg, conditional, operand, name == "COUNT")
        elif node[0] in ("binary", "unary"):
            for arg in node[2:]:
                visit(arg, conditional)

    visit(member["formula"])
    # A selected arm and a discarded occurrence both need a complete, consistent replay.
    complete = valid and next(events, None) is None
    if not complete:
        discarded.clear()
    if any(i not in discarded and (use == "value" or complete and use == "branch")
           for i, use in enumerate(uses)):
        return None
    if discarded:
        candidates = [i for i, use in enumerate(uses) if use == "match"]
        if len(candidates) == len(matches):
            return [m for i, m in zip(candidates, matches, strict=True) if i not in discarded]
    return matches or None


def _pointwise(node):
    if node[0] in ("reference", "literal"):
        return True
    return node[0] in ("unary", "binary") and all(_pointwise(arg) for arg in node[2:])


def _array_if(node, ref):
    """A same-shape comparison controls only the corresponding pair of constant outcomes."""
    if node[:2] != ("call", "IF") or len(node[2]) != 3:
        return False
    condition, yes, no = node[2]
    if (condition[0] != "binary" or condition[1] not in COMPARE_ORDERS
            or not _number_literal(yes) or not _number_literal(no) or yes[1] == no[1]):
        return False
    left, right = condition[2:]
    if _number_literal(left):
        left, right = right, left
    return left[0] == "reference" and left[1] == ref and _number_literal(right)


class HybridPlan:
    def __init__(self, trace, targets, formula_cells, scenario_guard):
        ordinals = defaultdict(list)
        for ordinal, coordinate in enumerate(targets.values()):
            ordinals[coordinate].append(ordinal)
        self.targets = {}
        self.reads = defaultdict(set)
        self.consumers = defaultdict(set)
        self.followers = defaultdict(list)
        self.matches = defaultdict(dict)
        self.windows = defaultdict(set)
        for cell in formula_cells:
            address = cell["address"]
            self.targets[address] = ordinals.get((cell["variable_id"], tuple(cell["indices"])), ())
            if "array_anchor" in cell:
                self.followers[cell["array_anchor"]].append(address)
        for lookup in trace.get("lookups", []):
            if lookup.get("function") == "MATCH" and lookup.get("lookup_range"):
                owner = _address_key(lookup["formula_cell"])
                self.matches[owner].setdefault(lookup["lookup_range"].casefold(), []).append(lookup)
        self.branches = defaultdict(list)
        self.fallbacks = set()
        for branch in trace.get("branches", []):
            owner = _address_key(branch["formula_cell"])
            self.branches[owner].append(branch)
            if _caught_fallback(branch):
                self.fallbacks.add(owner)
        self.locked_inputs, self.locked_errors, self.numeric_outputs = {}, {}, {}
        if self.fallbacks or self.matches:
            for cell in trace.get("cells", []):
                value = cell.get("value")
                address = _address_key(cell["address"])
                if cell.get("role") == "source_value":
                    locked = scenario_guard.get(address)
                    if (type(value) in (int, float) and type(locked) in (int, float)
                            and value == locked and isfinite(value)):
                        self.locked_inputs[address] = value
                    elif isinstance(value, dict) and "excel_error" in value and value == locked:
                        self.locked_errors[address] = value["excel_error"]
                elif (self.fallbacks and cell.get("role") == "calculated_formula"
                      and type(value) in (int, float) and isfinite(value)):
                    self.numeric_outputs[address] = value
        for edge in trace.get("edges", []):
            owner = _address_key(edge["consumer"])
            if ((owner in self.matches or owner in self.fallbacks)
                    and edge.get("relationship") in ("cell_reference", "range_read")):
                self.windows[owner].add(edge["prerequisite"].casefold())
            if edge.get("relationship") == "cell_reference" and ":" not in edge["prerequisite"]:
                self.reads[owner].add(_address_key(edge["prerequisite"]))
            elif self.numeric_outputs:
                self.numeric_outputs.pop(owner, None)
        self.groups = []

    def _fixed_error(self, node, caught, member, members, handler="IFERROR"):
        """Only propagate proven errors through ordinary scalar arithmetic."""
        if node[0] == "literal":
            return isinstance(node[1], SourceError) and node[1].code == caught
        if node[0] == "reference" and node[1].single:
            binding = member["reference_bindings"].get(node[1])
            return (binding is not None and binding[0][0].role == "raw_input"
                    and self.locked_errors.get(_address_key(node[1].address)) == caught)
        if node[0] != "binary" or node[1] not in ("+", "-", "*", "/"):
            return False
        if node[1] == "/" and caught == "#DIV/0!" and self._fixed_zero(node[3], member, members):
            return True
        left, right = node[2:]
        if self._fixed_error(left, caught, member, members, handler):
            return True
        if not self._fixed_error(right, caught, member, members, handler):
            return False
        # IFNA cannot discard an earlier operand that can report a different error.
        return (handler == "IFERROR" or _locked_number(left, member, self.locked_inputs) is not None
                or self._finite_sum(left, member, members))

    def _finite_sum(self, node, member, members):
        """Bound a direct SUM over locked numbers and their independent FP64 operations."""
        if node[:2] != ("call", "SUM") or len(node[2]) != 1 or node[2][0][0] != "reference":
            return False
        ref = node[2][0][1]
        binding = member["reference_bindings"].get(ref)
        if binding is None:
            return False
        height, width = ref.shape
        compact = isinstance(binding, _RectangleBinding)
        if not compact and (len(binding) != height or any(len(row) != width for row in binding)):
            return False
        # Leave a factor of two for sequential rounding, without replaying the sum.
        limit = float_info.max / (2 * height * width)
        for r in range(height):
            for c in range(width):
                address = f"{ref.sheet.casefold()}!{get_column_letter(ref.min_col + c)}{ref.min_row + r}"
                # A compact rectangle already proves a unique, unit-stride binding at every point.
                cell = binding.first if compact else binding[r][c]
                if cell.role == "raw_input":
                    value = self.locked_inputs.get(address)
                else:
                    source = members.get(address)
                    if (cell.role != "formula_output" or not source or source["variable_id"] != cell.variable_id
                            or (not compact and cell.indices != source["indices"])
                            or not self._only_locked_inputs(source)
                            or self._numeric_operation(source, self.locked_inputs.keys()) is None):
                        return False
                    value = self.numeric_outputs.get(address)
                if value is None or abs(value) > limit:
                    return False
        return True

    def _fixed_zero(self, node, member, members):
        if node[0] == "unary" and node[1] in ("+", "-") and node[2][0] == "literal":
            node = node[2]
        if node[0] == "literal":
            return type(node[1]) in (int, float) and node[1] == 0
        if node[0] != "reference" or not node[1].single:
            return False
        binding = member["reference_bindings"].get(node[1])
        if not binding:
            return False
        cell, address = binding[0][0], _address_key(node[1].address)
        if cell.role == "raw_input":
            return self.locked_inputs.get(address) == 0
        # An observed zero alone proves nothing. A scalar derived only from locked raw
        # inputs cannot depend on the device, even if another formula has the same value.
        source = members.get(address)
        if (cell.role != "formula_output" or self.numeric_outputs.get(address) != 0 or not source
                or cell.variable_id != source["variable_id"] or cell.indices != source["indices"]
                or source["axes"] or source["indices"] or source["shape"] or source["single_cell_array"]
                or not _pointwise(source["formula"])):
            return False
        return self._only_locked_inputs(source)

    def _only_locked_inputs(self, source):
        raw = {_address_key(ref.address) for ref, rows in source["reference_bindings"].items()
               if ref.single and rows[0][0].role == "raw_input"}
        return (bool(raw) and len(raw) == len(source["reference_bindings"]) and raw == self.reads[source["address"]]
                and raw <= self.locked_inputs.keys())

    def record_reads(self, resolve_name, members, owner, edge, reads):
        """Narrow only contribution edges. The compiler still schedules the full dependency."""
        member = members.get(owner)
        if member and member["shape"]:
            self._array_reads(member, edge, reads)
            return
        relationship = edge.get("relationship")
        fallback = member and owner in self.fallbacks and not member["single_cell_array"]
        if member and (relationship == "range_read" or fallback and relationship in ("cell_reference", "lookup_table")):
            key = edge["prerequisite"].casefold()
            lookups = self.matches.get(owner, {})
            matches = None
            if key in lookups or fallback:
                def fixed_error(node, caught, handler):
                    return self._fixed_error(node, caught, member, members, handler)

                matches = _observed_reads(member, key, self.branches[owner], resolve_name, lookups,
                                          self.windows[owner], self.locked_inputs, fixed_error if fallback else None)
                if matches == []:
                    return
            if matches:
                ref = _parse_reference(edge["prerequisite"], "Main")
                if ref and 1 in ref.shape:
                    length = max(ref.shape)
                    end = max(_match_prefix(match, length) for match in matches)
                    if not end:
                        return
                    if end < length:
                        for address in reads:
                            row, col = coordinate_to_tuple(address.rsplit("!", 1)[1])
                            offset = row - ref.min_row if ref.shape[0] > 1 else col - ref.min_col
                            if offset < end:
                                self.consumers[address].add(owner)
                        return
        for address in reads:
            self.consumers[address].add(owner)

    def _array_reads(self, member, edge, reads):
        # Atomic CPU array assignment does not imply cross-element data flow.
        key = edge["prerequisite"].casefold()
        ref = next((r for r in member["reference_bindings"] if r.address.casefold() == key), None)
        if ref is None or any(n not in (1, size) for n, size in zip(ref.shape, member["shape"], strict=True)):
            return
        if not _pointwise(member["formula"]):
            events = self.branches[member["address"]]
            if (ref.shape != member["shape"] or not _array_if(member["formula"], ref)
                    or len(events) != 1 or events[0].get("function") != "IF" or events[0].get("array_condition") is not True):
                return
        anchor = member["source_ref"]
        active = set(reads)
        owner = member["address"]
        for output in (owner, *self.followers[owner]):
            r, c = coordinate_to_tuple(output.rsplit("!", 1)[1])
            row = ref.min_row + (r - anchor.min_row if ref.shape[0] > 1 else 0)
            col = ref.min_col + (c - anchor.min_col if ref.shape[1] > 1 else 0)
            source = f"{ref.sheet.casefold()}!{get_column_letter(col)}{row}"
            if source in active:
                self.consumers[source].add(output)

    def _numeric_operation(self, member, available):
        if member["single_cell_array"] or member["shape"] or member["formula"][0] != "binary":
            return None
        try:
            expression, reads = _cuda_expression(member["formula"], sumproduct=False)
        except (ValueError, OverflowError):
            return None
        actual = self.reads[member["address"]]
        return (expression, reads) if set(reads) == actual and actual <= available else None

    def _vector(self, calls, members, available):
        expressions, addresses, inputs, bindings = set(), [], [], {}
        for call in calls:
            key = call["address"]
            member = members[key]
            operation = self._numeric_operation(member, available)
            if operation is None:
                return None
            expression, reads = operation
            expressions.add(expression)
            if len(expressions) > 1:
                return None
            for ref, rows in member["reference_bindings"].items():
                cell = rows[0][0]
                if cell.role not in ("raw_input", "formula_output"):
                    return None
                address = _address_key(ref.address)
                coordinate = (cell.variable_id, cell.indices, cell.role == "raw_input")
                if address in members and coordinate != (members[address]["variable_id"], members[address]["indices"], False):
                    return None
                bindings[address] = coordinate
            if not self.reads[key] <= bindings.keys():
                return None
            addresses.append(key)
            inputs.append(reads)
        return _Vector(expressions.pop(), tuple(addresses), tuple(zip(*inputs, strict=True)), bindings)

    def _links(self, vectors):
        def target_ids(addresses):
            return sorted(index for key in addresses for index in self.targets[key])

        direct = {key for v in vectors for key in v.addresses}
        seen = direct.copy()
        pending = list(direct)
        while pending:
            for key in self.consumers.get(pending.pop(), ()):
                if key not in seen and key in self.targets:
                    seen.add(key)
                    pending.append(key)
        return target_ids(direct), target_ids(seen - direct)

    def _candidate(self, record, vectors, members):
        kernel = _kernel(vectors)
        if kernel is None:
            return "ordered"
        source, inputs, lanes = kernel
        count = record["members"]
        ops = sum(v.expression.count("__d") * len(v.addresses) for v in vectors)
        # Conservative warm costs in ns. Include packing, validation, writeback and synchronous transfers.
        host_ns = 600 * ops
        device_ns = 150_000 + 180 * len(inputs) + 55 * count + 8 * (len(inputs) + count)
        record.update(lanes=lanes, operations=ops, input_bytes=8 * len(inputs), output_bytes=8 * count,
                      estimated_cpu_ns=host_ns, estimated_cuda_ns=device_ns)
        if lanes < 512 or device_ns >= host_ns:
            return "small_workload"
        direct, downstream = self._links(vectors)
        if not direct and not downstream:
            return "no_target_dependency"
        cached = 0
        for _, _, fixed in inputs:
            if not fixed:
                break
            cached += 1
        record.update(device="cuda", kernel=source, inputs=[(name, indices) for name, indices, _ in inputs],
                      cached=cached, direct=direct, downstream=downstream,
                      shared_members=sum(bool(members[key]["shared_origin"]) for v in vectors for key in v.addresses))
        return "parallel_numeric"

    def __call__(self, steps, compilation):
        schedule = compilation["execution_schedule"]
        members = compilation["formula_members"]
        ordered = {edge["family_id"] for edge in schedule["lagged_edges"]}
        ordered.update(f for f, ctx in schedule["family_contexts"].items()
                       if ctx["snapshot"] or ctx["execution"] not in ("vectorized", "scalar"))
        available = {ref for keys in self.reads.values() for ref in keys if ref not in members}
        result = []
        for step_id, step in enumerate(steps):
            nodes = step["nodes"]
            families = [family for node in nodes for family, _ in node["families"]]
            axis = step["loop_axis"]
            reason = "cpu_operation"
            if axis is None:
                reason = "scalar_or_array"
            elif ordered.intersection(families) or any(node["snapshot"] for node in nodes):
                reason = "ordered"
            vectors = []
            for node in nodes:
                vector = None
                for family, calls in node["families"]:
                    if reason == "cpu_operation" and len(node["families"]) == 1:
                        # Only complete 1-D vectors with a proven point-to-coordinate mapping.
                        if (len(calls) == step["loop_stop"] - step["loop_start"] and
                                all(call["indices"] == (i,) and call["schedule_point"] == i + step["loop_start"]
                                    for i, call in enumerate(calls))):
                            vector = self._vector(calls, members, available)
                    available.update(call["address"] for call in calls)
                vectors.append(vector)
            groups = []
            for numeric, part in groupby(range(len(nodes)), key=lambda i: vectors[i] is not None):
                indices = list(part)
                selected = [nodes[i] for i in indices]
                pairs = [pair for node in selected for pair in node["families"]]
                record = dict(step=step_id, pass_id=step["pass_id"], axis=axis, device="cpu",
                              direction="ascending" if axis else None, families=[family for family, _ in pairs],
                              members=sum(len(calls) for _, calls in pairs), reason=reason)
                if numeric:
                    record["reason"] = self._candidate(record, [vectors[i] for i in indices], members)
                    if record["device"] == "cuda":
                        record["outputs"] = [(calls[0]["variable_id"], len(calls)) for _, calls in pairs]
                groups.append((selected, record))
            if not any(row["device"] == "cuda" for _, row in groups):
                result.append(step)
                self.groups.extend(row for _, row in groups)
                continue
            for selected, record in groups:
                segment = {**step, "nodes": selected}
                if record["device"] == "cuda":
                    segment["hybrid_group"] = len(self.groups)
                self.groups.append(record)
                result.append(segment)
        return result

    def write(self, bundle, compiled, binding):
        if not self.groups:
            self.groups.append(dict(device="cpu", reason="cell_order", members=compiled["compiled_member_count"]))
        plan = {"schema_version": "hybrid.plan.v1", "binding": binding, "groups": self.groups}
        (bundle / "hybrid_plan.json").write_text(json.dumps(plan, separators=(",", ":")), encoding="utf-8")
        (bundle / "hybrid.py").write_bytes(Path(__file__).with_name("hybrid_runtime.py").read_bytes())
