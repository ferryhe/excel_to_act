"""Derive executable period bounds only from the verified program and observations."""

from collections import defaultdict
from math import copysign, isfinite

from excel_to_act.references import static_range


_INTEGER_LIMIT = 2**30
_REVERSE = {"<=": ">=", "<": ">", ">=": "<=", ">": "<", "==": "==", "!=": "!="}
_INVERT = {"<=": ">", "<": ">=", ">=": "<", ">": "<=", "==": "!=", "!=": "=="}


def _integer(value):
    return (type(value) in (int, float) and abs(value) <= _INTEGER_LIMIT
            and isfinite(value) and int(value) == value)


def _positive_zero(node):
    return (node[0] == "literal" and type(node[1]) in (int, float) and node[1] == 0
            and copysign(1, node[1]) == 1)


def _selector_endpoint(node):
    op, *args = node
    if op == "literal":
        return _integer(args[0])
    if op in {"slot", "input"}:
        return True
    return op in {"+", "-", "negate"} and all(map(_selector_endpoint, args))


def _selector_guard(node):
    if node[0] != "IF" or node[1][0] != "compare":
        return None
    _, (_, comparison, period, endpoint), yes, no = node
    if not _positive_zero(no):
        if not _positive_zero(yes):
            return None
        comparison = _INVERT[comparison]
    if period[0] != "literal":
        comparison, period, endpoint = _REVERSE[comparison], endpoint, period
    if (comparison not in {"<", "<=", "=="} or period[0] != "literal" or not _integer(period[1])
            or endpoint[0] == "literal" or not _selector_endpoint(endpoint)):
        return None
    return int(period[1]), comparison, endpoint


def _slots(node):
    if node[0] == "slot":
        yield node[1]
    else:
        for child in node[1:]:
            if isinstance(child, tuple):
                yield from _slots(child)


def selector_period_bounds(plan, constraints):
    """Bind each reconstructed zero to an actual guarded cell and its ordered consumers."""
    _, steps, outputs = plan
    reverse_reads = defaultdict(list)
    for consumer, (_, node) in enumerate(steps):
        for precedent in set(_slots(node)):
            reverse_reads[precedent].append(consumer)
    for ordinal, node in enumerate(outputs, len(steps)):
        for precedent in set(_slots(node)):
            reverse_reads[precedent].append(ordinal)

    # An integer changing with the physical row/column establishes the period
    # coordinate. An adjacent row with another bound never inherits its cutoff.
    runs = defaultdict(list)
    for slot, (address, node) in enumerate(steps):
        group = constraints["groups"][address.casefold()]
        if group["members"] != [slot] or (guard := _selector_guard(node)) is None:
            continue
        cell = static_range(address, "")
        if cell is None or not cell.single:
            continue
        period, comparison, endpoint = guard
        for axis, fixed, moving in (("row", cell.min_col, cell.min_row),
                                    ("column", cell.min_row, cell.min_col)):
            runs[(cell.sheet.casefold(), axis, fixed, period - moving, comparison, endpoint)].append((period, slot))

    groups, claimed = [], set()
    for (_, axis, _, _, comparison, endpoint), entries in runs.items():
        sorted_entries = sorted(entries)
        begin = 0
        for end, (period, _) in enumerate(sorted_entries, 1):
            if end < len(sorted_entries) and sorted_entries[end][0] == period + 1:
                continue
            members = sorted_entries[begin:end]
            begin = end
            slots = {slot for _, slot in members}
            if len(members) < 2 or claimed & slots:
                continue
            # Cut only after every guard operand has actually been evaluated in
            # this request. Retain all remaining schedule slots, including errors,
            # reducers, lookbacks and dependencies that can still contribute.
            if any(slot >= min(slots) for slot in _slots(endpoint)):
                continue
            claimed.update(slots)
            observed, pending = set(), list(slots)
            while pending:
                slot = pending.pop()
                if slot not in observed:
                    observed.add(slot)
                    pending.extend(reverse_reads[slot])
            groups.append({"axis": axis, "comparison": comparison, "endpoint": endpoint,
                           "members": sorted((slot, period) for period, slot in members),
                           "start": members[0][0], "end": members[-1][0],
                           "targets": [constraints["targets"][slot - len(steps)]["address"]
                                       for slot in sorted(observed) if slot >= len(steps)],
                           "tail": "numeric_zero"})
    return {"schema_version": "step5.period_bounds.v1", "scope": "groups",
            "binding": constraints["binding"], "groups": groups,
            "retained_formula_slots": len(steps) - len(claimed),
            "path_last_required_upper_bound": None,
            "retention_reasons": (["unproved_whole_path_bound"] if groups else
                                  ["no_bound_monotone_period_group"])}



SEGMENT_SCHEMA = "step5.selector_period_segments.v1"


def _segment_integer_operand(node):
    if _selector_endpoint(node):
        return True
    if node[0] == "*":
        left, right = node[1:]
        return any(
            scale[0] == "literal"
            and _integer(scale[1])
            and scale[1] > 0
            and _selector_endpoint(base)
            for base, scale in ((left, right), (right, left))
        )
    return False


def _segment_guard(node, steps):
    if node[0] != "IF" or node[1][0] != "compare":
        return None
    _, (_, comparison, left, right), yes, no = node
    if not _positive_zero(no):
        if not _positive_zero(yes):
            return None
        comparison = _INVERT[comparison]
    for period, endpoint, op in ((left, right, comparison), (right, left, _REVERSE[comparison])):
        if op not in {"<", "<=", "=="} or not _segment_integer_operand(endpoint):
            continue
        while period[0] == "slot":
            period = steps[period[1]][1]
        if period[0] == "literal" and _integer(period[1]):
            return int(period[1]), op, ("literal", 0.0), endpoint
        if period[0] in {"+", "-"} and period[2][0] == "literal" and _integer(period[2][1]):
            if _selector_endpoint(period[1]):
                return int(period[2][1]) * (1 if period[0] == "+" else -1), op, period[1], endpoint
    return None


def _segment_fill(node, zero_slots, before, finite_slots):
    op, *args = node
    if op == "literal":
        return args[0] == 0
    if op == "slot":
        return args[0] in zero_slots
    if op == "negate":
        return _segment_fill(args[0], zero_slots, before, finite_slots)
    if op in {"+", "-"}:
        return all(_segment_fill(child, zero_slots, before, finite_slots) for child in args)
    if op == "*":
        for zero, factor in (args, args[::-1]):
            if not _segment_fill(zero, zero_slots, before, finite_slots):
                continue
            if factor[0] == "literal" and isfinite(factor[1]):
                return True
            if factor[0] == "slot" and (factor[1] < before or factor[1] in zero_slots):
                if factor[1] < before:
                    finite_slots.add(factor[1])
                return True
    return False


def _segment_domain_operands(*roots):
    """The original comparison and the integer bound agree on this binary64 domain."""
    seen = set()

    def visit(node):
        if node[0] != "literal" and node not in seen:
            seen.add(node)
            yield node
            for child in node[1:]:
                if isinstance(child, tuple):
                    yield from visit(child)

    return tuple(expr for root in roots for expr in visit(root))


def selector_period_segments(plan, constraints, host, device_inputs=None):
    """Prove contiguous ordered writes with neutral values, keeping all other instructions."""
    _, steps, outputs = plan
    proof = {
        "schema_version": SEGMENT_SCHEMA,
        "binding": constraints["binding"] if constraints is not None else None,
        "integer_limit": _INTEGER_LIMIT,
        "cutoff": "inclusive_last_required_period",
        "span": "zero_based_formula_slot_start_inclusive_end_exclusive",
        "position": "original_request_ordinal_including_duplicates",
        "error": "original_order_full_replay_on_failure",
        "work_units": {
            "group_period": "one proved segment opportunity",
            "instruction": "one bound formula slot",
        },
        "groups": [],
        "always_retained_formula_slots": len(steps),
        "target_ordinals": [],
        "retention_reasons": ["no_verified_selector_coordinates"],
    }
    if constraints is None:
        return proof
    if constraints["schedule"]["ordered_members"] != [address.casefold() for address, _ in steps]:
        raise ValueError("selector period segments require the verified schedule")

    reads = defaultdict(list)
    for consumer, node in enumerate([node for _, node in steps] + outputs):
        for slot in set(_slots(node)):
            reads[slot].append(consumer)

    runs = defaultdict(list)
    unavailable = host - set(device_inputs) if device_inputs is not None else set()
    for slot, (address, node) in enumerate(steps):
        if slot in host or constraints["groups"][address.casefold()]["members"] != [slot]:
            continue
        guard = _segment_guard(node, steps)
        if guard is None:
            continue
        period, comparison, origin, endpoint = guard
        precedents = set(_slots(origin)) | set(_slots(endpoint))
        if any(dep >= slot for dep in precedents) or unavailable & precedents:
            continue
        cell = static_range(address, "")
        if cell is None or not cell.single:
            continue

        fills = [("literal", 0.0)]
        zero_slots, finite_slots = {slot}, set()
        for end in range(slot + 1, len(steps)):
            address_next, expr = steps[end]
            if (
                end in host
                or constraints["groups"][address_next.casefold()]["members"] != [end]
                or not _segment_fill(expr, zero_slots, slot, finite_slots)
            ):
                break
            zero_slots.add(end)
            fills.append(expr)
        if len(fills) < 2:
            continue
        end = slot + len(fills)
        run = {
            "period": period,
            "span": [slot, end],
            "fill": fills,
            "finite_slots": sorted(finite_slots),
            "retained_readers": sorted(
                {
                    reader
                    for member in zero_slots
                    for reader in reads[member]
                    if reader not in zero_slots
                }
            ),
        }
        for axis, fixed, moving in (
            ("row", cell.min_col, cell.min_row),
            ("column", cell.min_row, cell.min_col),
        ):
            runs[
                cell.sheet.casefold(), axis, fixed, period - moving, comparison, origin, endpoint
            ].append(run)

    covered = set()
    for (_, axis, _, _, comparison, origin, endpoint), entries in runs.items():
        if len({run["period"] for run in entries}) < 2:
            continue
        slots = {slot for run in entries for slot in range(*run["span"])}
        if slots & covered:
            continue
        covered.update(slots)
        proof["groups"].append(
            {
                "axis": axis,
                "comparison": comparison,
                "origin": origin,
                "endpoint": endpoint,
                "start": min(run["period"] for run in entries),
                "end": max(run["period"] for run in entries),
                "domain_operands": _segment_domain_operands(origin, endpoint),
                "segments": entries,
            }
        )

    observed, pending = set(), list(covered)
    while pending:
        slot = pending.pop()
        if slot not in observed:
            observed.add(slot)
            pending.extend(reads[slot])
    proof["target_ordinals"] = [
        slot - len(steps) for slot in sorted(observed) if slot >= len(steps)
    ]
    proof["always_retained_formula_slots"] -= len(covered)
    proof["retention_reasons"] = (
        ["remaining_schedule_and_outputs"] if covered else ["no_verified_ordered_zero_segment"]
    )
    return proof


def selector_segment_starts(proof):
    return {
        run["span"][0]: (number, group, run, i == 0)
        for number, group in enumerate(proof["groups"])
        for i, run in enumerate(group["segments"])
    }


_FORMAL_COMPARISONS = {"<=", "<", "=", ">=", ">", "<>"}


def _formal_affine(node, references):
    kind, op, *args = node
    if kind == "literal" and _integer(op):
        return 0, int(op), {}, int(op), int(op)
    if kind == "call" and op == "ROW" and not args[0]:
        return 1, 0, {}, 1, 1_048_576
    if kind == "reference" and op in references:
        owner, minimum, maximum = references[op]
        return 0, 0, {owner: 1}, minimum, maximum
    if kind != "binary" or op not in {"+", "-"}:
        return None
    left, right = (_formal_affine(child, references) for child in args)
    if left is None or right is None:
        return None
    rows, constant, operands, minimum, maximum = left
    sign = 1 if op == "+" else -1
    lo, hi = right[3:] if sign == 1 else (-right[4], -right[3])
    if max(abs(minimum + lo), abs(maximum + hi)) > _INTEGER_LIMIT:
        return None
    inputs = dict(operands)
    for owner, coefficient in right[2].items():
        inputs[owner] = inputs.get(owner, 0) + sign * coefficient
    return (rows + sign * right[0], constant + sign * right[1],
            {owner: value for owner, value in inputs.items() if value}, minimum + lo, maximum + hi)


def _formal_guard(member, origin, inputs):
    from excel_to_act.steps.step4.modular_compiler import _RectangleBinding

    program = member["formula"]
    if program[:2] != ("call", "IF") or len(program[2]) != 3:
        return None
    test, yes, no = program[2]
    if test[0] != "binary" or test[1] not in _FORMAL_COMPARISONS:
        return None
    references = {}
    for ref, binding in member["reference_bindings"].items():
        if (ref.single and not isinstance(binding, _RectangleBinding)
                and len(binding) == 1 and len(binding[0]) == 1):
            (point,), = binding
            if (point.role == "raw_input" and not point.indices
                    and (record := inputs.get(point.variable_id))
                    and ref.address.casefold() == record["address"]):
                references[ref] = (point.variable_id, record["minimum"], record["maximum"])
    left, right = (_formal_affine(child, references) for child in test[2:])
    if left is None or right is None:
        return None
    op = {"=": "==", "<>": "!="}.get(test[1], test[1])
    if left[0] == 0 and right[0] == 1:
        left, right, op = right, left, _REVERSE[op]
    if left[0] != 1 or left[2] or right[0] != 0:
        return None

    arm, zero = "false", no
    if not _positive_zero(no):
        arm, zero, op = "true", yes, _INVERT[op]
    if not _positive_zero(zero) or op not in {"<", "<=", "=="}:
        return None

    def guard_inputs(node):
        if node[0] == "reference":
            yield references[node[1]][0]
        elif node[0] == "binary":
            for child in node[2:]:
                yield from guard_inputs(child)

    return ({"active_when": {"<": "lt", "<=": "le", "==": "eq"}[op], "neutral_arm": arm,
             "period": {"constant": right[1] + 1 - origin - left[1], "inputs": right[2]}},
            zero[1], set(guard_inputs(test)))


def _bound_sum(target, owner, extent, groups, members):
    from excel_to_act.steps.step4.modular_compiler import _RectangleBinding

    candidate = [cell for cell in groups[target["variable_id"]]["members"]
                 if cell["indices"] == target["indices"] and cell["role"] == "ordinary_formula"]
    if len(candidate) != 1:
        return False
    member = members[candidate[0]["address"]]
    program = member["formula"]
    if program[:2] != ("call", "SUM") or len(program[2]) != 1:
        return False
    read, = program[2]
    if read[0] != "reference" or read[1].address.casefold() != extent.address.casefold():
        return False
    operand = member["reference_bindings"].get(read[1])
    if isinstance(operand, _RectangleBinding):
        return (operand.first.variable_id == owner and operand.first.indices == (0,)
                and operand.logical_shape == (extent.shape[0],) and operand.dimensions == (0,))
    return (operand is not None and len(operand) == extent.shape[0]
            and all(len(row) == 1 and row[0].variable_id == owner and row[0].indices == (i,)
                    for i, row in enumerate(operand)))


_RUNTIME_TAIL_REASONS = {"no_proven_neutral_suffix", "possible_error"}


def _formal_inputs(scope, contract):
    inputs = {}
    if contract is None or contract["support_domain"]["status"] != "fixed_trace":
        return inputs
    for spec in contract["mutable"].values():
        owner = spec["variable_id"]
        bound = scope["inputs"].get(owner, {})
        sources, bindings = bound.get("sources", ()), spec["bindings"]
        domain = spec["allowed_range"]
        lo, hi = domain.get("minimum"), domain.get("maximum")
        if (bound.get("binding") == "request" and spec["value_type"] == "integer" and not spec["shape"]
                and spec["required"] is True and spec["allow_blank"] is False and "mutable_cells" not in spec
                and domain.get("status") == "declared" and _integer(lo) and _integer(hi) and lo <= hi
                and len(sources) == len(bindings) == 1 and not bindings[0]["indices"]
                and (source := static_range(sources[0], "")) is not None and source.single
                and (address := source.address.casefold()) == bindings[0]["address"].casefold()):
            inputs[owner] = {"address": address, "minimum": int(lo), "maximum": int(hi)}
    return inputs


def _formal_saved_inputs(scope, raw_bindings, scenario_guard):
    inputs = {}
    for binding in raw_bindings:
        owner = binding["variable_id"]
        raw_sources = scope["inputs"].get(owner, {}).get("sources", ())
        address = binding["address"]
        value = scenario_guard.get(address)
        if (not binding["indices"] and _integer(value) and len(raw_sources) == 1
                and (source := static_range(raw_sources[0], "")) is not None and source.single
                and source.address.casefold() == address.casefold()):
            inputs[owner] = {"address": address.casefold(), "minimum": int(value), "maximum": int(value)}
    return inputs


def _formal_reductions(constraints, scope):
    groups = constraints["groups"]
    reductions = defaultdict(list)
    for target in constraints["targets"]:
        owner = target["variable_id"]
        group = groups.get(owner, {})
        evidence = group.get("step4", {})
        if (evidence.get("reuse", {}).get("status") != "candidate"
                or len(group["dependencies"]) != 1 or group["dependencies"] != evidence["dependencies"]["direct"]):
            continue
        [series] = group["dependencies"]
        address = next((cell["address"] for cell in group["members"]
                        if cell["indices"] == target["indices"] and cell["role"] == "ordinary_formula"), None)
        for output in scope["outputs"].values():
            if (output["refs"] != [owner] or output["period_reads"] != [series]
                    or not any((ref := static_range(start, "")) is not None
                               and ref.address.casefold() == address.casefold()
                               for start in output["start_cells"] if address is not None)):
                continue
            static = output["target_only"]
            if static["status"] == "candidate" or set(static["reasons"]) <= _RUNTIME_TAIL_REASONS:
                reductions[series].append((target, static["conditions"].get(series)))
                break
    return reductions


def formal_period_bounds(constraints, compilation, calculation, contract, branch_catalog, *,
                         raw_bindings, scenario_guard):
    """Recheck Step 4 scope against the emitted schedule and current typed operands."""
    scope = calculation.get("scope_evidence") or {}
    base = {"schema_version": "step5.period_bounds.v1", "scope": "groups",
            "binding": constraints["binding"], "groups": {}, "retention_reasons": []}
    if scope.get("basis") != "approved_static_programs":
        base["retention_reasons"] = ["no_approved_period_evidence"]
        return base
    if "rendered_hybrid_steps" in compilation:
        base["retention_reasons"] = ["hybrid_schedule_retained"]
        return base

    inputs = (_formal_inputs(scope, contract) if contract is not None else
              _formal_saved_inputs(scope, raw_bindings, scenario_guard))
    base["request_scope"] = "saved_scenario" if contract is None else "fixed_trace"
    eligible = _formal_reductions(constraints, scope)
    reductions = set()
    # shortcut: one contiguous one-axis non-snapshot group, extend when period
    # commits and retained observations in a mixed cluster can be proven together.
    for step in compilation["calculation_steps"]:
        if step["loop_axis"] is None or len(step["nodes"]) != 1 or step["nodes"][0]["snapshot"]:
            continue
        families = step["nodes"][0]["families"]
        if len(families) != 1 or step["loop_dimension"] != 0:
            continue
        _, calls = families[0]
        if not calls:
            continue
        owner = calls[0]["variable_id"]
        if owner not in eligible:
            continue
        first, stop = step["loop_start"], step["loop_stop"]
        group = constraints["groups"][owner]
        evidence = group.get("step4", {})
        if (evidence.get("reuse", {}).get("status") != "candidate"
                or evidence["schedule"]["status"] != "dependency_order"
                or group["dependencies"] != evidence["dependencies"]["direct"]
                or evidence["dependencies"]["transitive"] != group["dependencies"]
                or "array_binding" in group["ordered_barriers"]):
            continue
        source_evidence = calculation["objects"][owner]["scope_evidence"]
        fills = source_evidence["programs"]
        if len(fills) != 1:
            continue
        extent = static_range(fills[0]["fill"], "")
        sources = [static_range(source, "") for source in source_evidence["sources"]]
        geometry = evidence["geometry"]
        period, origin = geometry["periods"], geometry["time_origin_row"]
        if (geometry["shape"] != [stop - first]
                or extent is None or len(sources) != 1 or sources[0] is None
                or sources[0].address.casefold() != extent.address.casefold()
                or origin is None or period is None or period["start"] != extent.min_row - origin + 1
                or period["end"] != extent.max_row - origin + 1
                or extent.min_col != extent.max_col or extent.max_row - extent.min_row + 1 != stop - first
                or len(group["members"]) != len(calls) or first != 0):
            continue
        expected = {first + offset: extent.min_row + offset for offset in range(stop - first)}
        zeros, guard_operands, sites = [], set(), set()
        condition = None
        for call in calls:
            ref = static_range(call["address"], "")
            point = call["schedule_point"]
            member = compilation["formula_members"][call["address"]]
            if (ref is None or ref.sheet.casefold() != extent.sheet.casefold() or ref.min_col != extent.min_col
                    or expected.get(point) != ref.min_row or list(call["indices"]) != [point]
                    or call["logical_offset"] != 0 or member["shape"] or member["single_cell_array"]
                    or member["equation_family_id"] != fills[0]["family_id"]):
                break
            checked = _formal_guard(member, origin, inputs)
            if checked is None or condition is not None and checked[0] != condition:
                break
            condition, zero, operands = checked
            zeros.append(zero)
            guard_operands.update(operands)
            program = member["formula"]
            sites.add(program[3] if len(program) == 4 else None)
            del expected[point]
        if expected or len({type(zero) for zero in zeros}) != 1:
            continue

        targets = []
        for target, previous in eligible[owner]:
            same_condition = not previous or (len(previous) == 1
                                              and previous[0] == {"fill": fills[0]["fill"], **condition})
            if same_condition and _bound_sum(target, owner, extent, constraints["groups"], compilation["formula_members"]):
                targets.append(target["name"])
                reductions.add(target["variable_id"])
        if not targets:
            continue

        branch_hit = None
        if branch_catalog is not None and len(sites) == 1:
            [site] = sites
            slot = branch_catalog["sites"].get(site, {})
            start = static_range(slot["origin"], "") if slot.get("origin") else None
            expected_origin = static_range(fills[0]["origin"], "")
            if (slot.get("object") == owner and slot.get("arms") == ["true", "false"] and start is not None
                    and expected_origin is not None and start.address.casefold() == expected_origin.address.casefold()):
                branch_hit = (site, 2 if condition["neutral_arm"] == "false" else 1)
        base["groups"][owner] = {
            "targets": targets, "members": [call["address"] for call in calls],
            "start": first, "stop": stop, "period_start": period["start"], "period_end": period["end"],
            "constant": condition["period"]["constant"],
            "inputs": {key: [condition["period"]["inputs"].get(key, 0), inputs[key]["minimum"], inputs[key]["maximum"]]
                       for key in sorted(guard_operands)},
            "strict": condition["active_when"] == "lt", "zero": zeros[0], "branch_hit": branch_hit,
        }
    if not base["groups"]:
        base["retention_reasons"] = ["no_bound_formal_period_group"]
    else:
        path = scope.get("path", {}).get("target_only", {})
        if (set(path.get("reasons", ())) <= _RUNTIME_TAIL_REASONS and eligible.keys() == base["groups"].keys()
                and constraints["groups"].keys() == base["groups"].keys() | reductions
                and len({target for group in base["groups"].values() for target in group["targets"]})
                == len(constraints["targets"])):
            base["scope"] = "path"
        else:
            base["retention_reasons"] = path.get("reasons") or ["unproved_whole_path_bound"]
    return base
