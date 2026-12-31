"""Optional Step 4 scope evidence for reuse and period bounds."""

from math import isfinite

from openpyxl.utils.cell import column_index_from_string, get_column_letter

from .calculation import _area_at, _bounds, _program_nodes
from .scalar_arithmetic import NUMERIC_BINARY, _criterion_number
from .step3.calculation import OPERATOR_SEMANTICS_VERSION
from .step3.objects import _axes
from .step3.workflow import _scc


VERSION = "calculation.scope_evidence.v1"
CHECKS = {
    "match_binding_and_layout": "Match the approved source, design, programs, support domain and operand bindings.",
    "match_effective_values": "Compare typed effective inputs, defaults, external values and versions before reuse.",
    "match_period_and_index": "Match period, shape and lookup coordinates. Invalidate at the first changed key.",
    "preserve_branch_and_error_evidence": "Preserve branch and error observations, first-error order and coverage.",
    "preserve_observation_contract": "Preserve all required cells, values, result order, counts and other evidence.",
    "preserve_reduction_order": "Supply the proven numeric zero for each skipped cell and preserve the original ordered reduction.",
    "validate_boundary_inputs": "Recheck approved scalar types, bounds and the effective period expressions.",
}
_REDUCTIONS = {"sum", "sumproduct", "min", "max", "average", "count", "countif", "countifs",
               "sumif", "sumifs", "averageifs", "small", "large", "irr", "xirr"}
_ERROR_OPS = {"error", "divide", "discount", "power", "power_chain", "mod", "iferror", "ifna",
              "index", "match", "lookup", "irr", "xirr", "average", "averageifs"}
_NUMERIC_RESULTS = {*NUMERIC_BINARY.values(), "negative", "percent", "row"}
_COERCION_OPS = _NUMERIC_RESULTS - _ERROR_OPS - {"row"}
_NUMERIC_TYPES = {"number", "integer", "boolean"}
_NEGATE = {"eq": "ne", "ne": "eq", "lt": "ge", "le": "gt", "gt": "le", "ge": "lt"}
_REVERSE = {"eq": "eq", "ne": "ne", "lt": "gt", "le": "ge", "gt": "lt", "ge": "le"}


def _interval(start, end):
    return {"start": start, "end": end, "start_inclusive": True, "end_inclusive": True}


def _address(area):
    a, b, c, d, sheet = area
    first = f"{get_column_letter(a)}{b}"
    last = f"{get_column_letter(c)}{d}"
    sheet = "'" + sheet.replace("'", "''") + "'"
    return f"{sheet}!{first}" if first == last else f"{sheet}!{first}:{last}"


def _read_ranges(templates):
    return {_address(fill): [(_address(area), list(owners), offsets) for area, owners, offsets in dict.fromkeys(
                (area, tuple(sorted(owners)), offsets) for area, offsets, owners, _, _ in reads)]
            for _, fill, reads in templates if reads}


def _geometry(value, regions, origin=None, index=None, aligned=False, period_axis=False):
    result = {"shape": value.get("shape"), "axes": value.get("axes", []),
              "time_origin_row": origin, "index_axis": index, "periods": None}
    if (type(origin) is int and len(regions) == 1 and regions[0][0] == regions[0][2]
            and value.get("shape") == [regions[0][3] - regions[0][1] + 1]):
        result["periods"] = _interval(regions[0][1] - origin + 1, regions[0][3] - origin + 1)
    else:
        if aligned:
            result["row_alignment"] = "inferred"
        if period_axis:
            result["retained_source_ranges"] = value.get("sources", [])
    return result


def _coercible_literal(node):
    if node["op"] != "literal":
        return False
    value = node.get("value")
    if isinstance(value, str):
        return _criterion_number(value) is not None
    return value is None or type(value) in {bool, int, float}


def _numeric_coercion_may_fail(nodes, reads, numeric_objects):
    coercions = [node for node in nodes if node["op"] in _COERCION_OPS]
    if not coercions:
        return False
    numeric, unknown = set(), set()
    for _, _, owners, _, node in reads:
        if node["op"] in {"cell", "previous"}:
            (numeric if owners and owners <= numeric_objects else unknown).add(id(node))
    numeric -= unknown

    def coercible(node):
        op = node["op"]
        if op == "array":
            return all(_coercible_literal(item) for row in node["rows"] for item in row)
        return op in _NUMERIC_RESULTS or op in _REDUCTIONS or id(node) in numeric or _coercible_literal(node)

    return any(not coercible(arg) for node in coercions for arg in node["args"])


def _closure(start, graph):
    seen = set()
    pending = list(start)
    while pending:
        key = pending.pop()
        if key not in seen:
            seen.add(key)
            pending.extend(graph.get(key, ()))
    return seen


def _integer(value):
    return type(value) in (int, float) and abs(value) <= 1_048_576 and isfinite(value) and value == int(value)


def _literal(node):
    value = node.get("value")
    return int(value) if node["op"] == "literal" and _integer(value) else None


def _bounds_for_inputs(inputs, extents, declarations):
    cell_bounds = {}
    for key, item in inputs.items():
        value = item["value"]
        domain = item.get("allowed_range") or {}
        declaration = declarations.get(item["boundary_id"], {})
        if (item["binding"] != "request" or value["value_type"] != "integer" or value["shape"]
                or item.get("required") is not True or item.get("allow_blank") is not False
                or declaration.get("value_type") != "integer" or declaration.get("required") is not True
                or declaration.get("allow_blank") is not False or declaration.get("allowed_range") != domain
                or len(extents[key]) != 1 or domain.get("status") != "declared"):
            continue
        low, high = domain.get("minimum"), domain.get("maximum")
        if _integer(low) and _integer(high) and low <= high:
            col, row, end_col, end_row, sheet = extents[key][0]
            if (col, row) == (end_col, end_row):
                cell_bounds[sheet, col, row] = (key, int(low), int(high))
    return cell_bounds


def _affine(node, cell_bounds):
    """Recognize integer row, scalar inputs, constants, and addition/subtraction."""
    op = node["op"]
    if (value := _literal(node)) is not None:
        return 0, value, {}, value, value
    if op == "row" and not node["args"]:
        return 1, 0, {}, 1, 1_048_576
    if op == "cell" and not node["relative"]:
        address = node["sheet"].casefold(), column_index_from_string(node["column"]), node["row"]
        if address in cell_bounds:
            key, low, high = cell_bounds[address]
            return 0, 0, {key: 1}, low, high
    if op not in {"add", "subtract"}:
        return None
    left, right = (_affine(arg, cell_bounds) for arg in node["args"])
    if left is None or right is None:
        return None
    a, const, coefficients, low, high = left
    b, other, terms, lo, hi = right
    sign = 1 if op == "add" else -1
    low, high = (low + lo, high + hi) if sign > 0 else (low - hi, high - lo)
    if max(abs(low), abs(high)) > 2**30:
        return None
    inputs = {key: coefficients.get(key, 0) + sign * terms.get(key, 0) for key in coefficients.keys() | terms.keys()}
    return a + sign * b, const + sign * other, {key: n for key, n in inputs.items() if n}, low, high


def _comparison(node, origin, cell_bounds):
    op = node["op"]
    if op not in _REVERSE:
        return None
    left, right = (_affine(arg, cell_bounds) for arg in node["args"])
    if left is None or right is None:
        return None
    if left[0] == 0 and right[0] == 1:
        left, right, op = right, left, _REVERSE[op]
    if left[0] != 1 or left[2] or right[0] != 0:
        return None
    adjustment = 1 - origin - left[1]
    period = {"constant": right[1] + adjustment, "inputs": dict(sorted(right[2].items()))}
    return op, period, right[3] + adjustment, right[4] + adjustment


def _neutral_tail(program, origin, cell_bounds):
    # shortcut: one integer row guard per fill, extend when nested interval conditions can be proved.
    if program["op"] != "if" or len(program["args"]) != 3:
        return None
    guard, yes, no = program["args"]
    if _literal(no) != 0 and _literal(yes) != 0:
        return None
    condition = _comparison(guard, origin, cell_bounds)
    if condition is None:
        return None
    op, boundary, _, latest = condition
    neutral_arm = "false"
    if _literal(no) != 0:
        op, neutral_arm = _NEGATE[op], "true"
    if op not in {"eq", "lt", "le"}:
        return None
    return op, boundary, latest - (op == "lt"), neutral_arm


def _lookup_segments(program, fill, resolved, inputs, origin, cell_bounds):
    # shortcut: one exact fixed-table lookup per fill, extend when nested keys can be bound independently.
    op = program["op"]
    args = program.get("args", ())
    if (op not in {"index", "lookup", "match"} or
            (op == "lookup" and (len(args) != 4 or args[3].get("value") not in (False, 0))) or
            (op == "match" and (len(args) != 3 or _literal(args[2]) != 0))):
        return []
    table, key = (args[0], args[1]) if op == "index" else (args[1], args[0])
    if table["op"] != "area" or any(cell["relative"] for cell in table["args"]):
        return []
    area = _area_at(table, fill[1])
    owners = next((owners for region, _, owners, _, _ in resolved if region == area), ())
    if not owners or not all(k in inputs and inputs[k]["binding"] == "fixed_source" for k in owners):
        return []
    column = _literal(args[2]) if len(args) > 2 and op != "match" else 1
    if (column is None or not 1 <= column <= area[2] - area[0] + 1
            or op == "index" and len(args) == 2 and area[0] != area[2]):
        return []
    first, last = fill[1] - origin + 1, fill[3] - origin + 1
    if (constant := _literal(key)) is not None:
        runs = [(constant, first, last)]
    elif key["op"] == "if" and len(key["args"]) == 3:
        guard, yes, no = key["args"]
        condition = _comparison(guard, origin, cell_bounds)
        yes_key, no_key = _literal(yes), _literal(no)
        if (condition is None or condition[0] not in {"lt", "le", "gt", "ge"}
                or condition[2] != condition[3] or yes_key is None or no_key is None):
            return []
        comparison = condition[0]
        if comparison in {"gt", "ge"}:
            comparison, yes_key, no_key = _NEGATE[comparison], no_key, yes_key
        edge = condition[3] - (comparison == "lt")
        runs = ([(yes_key, first, last)] if yes_key == no_key else
                [(yes_key, first, min(last, edge)), (no_key, max(first, edge + 1), last)])
    else:
        return []
    if op == "index" and any(not 1 <= key <= area[3] - area[1] + 1 for key, _, _ in runs):
        return []
    lookup = {"operator": op, "column": column, "table_objects": sorted(owners), "table_range": _address(area)}
    return [(lo, hi, {**lookup, "key": val}) for val, lo, hi in runs if lo <= hi]


def _join_lookup_segments(segments, last):
    joined = []
    for start, end, lookup in sorted(segments, key=lambda item: item[0]):
        if joined and joined[-1][1] + 1 == start and joined[-1][2] == lookup:
            start = joined.pop()[0]
        joined.append((start, end, lookup))
    return [{**lookup, "periods": _interval(start, end), "recheck_at_period": end + 1 if end < last else None}
            for start, end, lookup in joined]


def _aggregation_waits(templates, period_objects, geometry):
    wait_for = set()
    for _, _, reads in templates:
        positions = {}
        for area, _, deps, reductions, node in reads:
            if not reductions:
                continue
            if node["op"] not in {"cell", "previous"} and (area[1] != area[3] or area[0] != area[2]):
                wait_for.update(deps)
            for dep in deps & period_objects:
                origin = geometry[dep]["time_origin_row"]
                rows = ((area[4], area[1], area[3]) if origin is None
                        else (None, area[1] - origin, area[3] - origin))
                for reduction in reductions:
                    positions.setdefault(reduction, {}).setdefault(rows, set()).add(dep)
        wait_for.update(dep for rows in positions.values() if len(rows) > 1
                        for deps in rows.values() for dep in deps)
    return wait_for


def _period_bound(period_objects, geometry, has_open_reads):
    if has_open_reads:
        return None, "unproved_period_read_bound"
    grids = [geometry[key] for key in period_objects]
    if any(grid["periods"] is None for grid in grids):
        return None, "unconfirmed_time_grid"
    if len({grid["time_origin_row"] for grid in grids}) > 1:
        return None, "unproved_common_period_grid"
    return max((grid["periods"]["end"] for grid in grids), default=None), None


def _recurrence(graph, static, evidence):
    for group in _scc(sorted(graph), graph):
        members = set(group)
        if len(group) == 1 and group[0] not in graph[group[0]]:
            continue
        internal = {key: graph[key] & members for key in group}
        ranges = {}
        for key, deps in internal.items():
            origin = evidence[key]["geometry"]["time_origin_row"]
            for dep in deps:
                other = evidence[dep]["geometry"]["time_origin_row"]
                offsets = [timing for _, timing, owners, _, _ in static[key] if dep in owners]
                if any(x is None for x in offsets) or not offsets or origin is None or other is None:
                    ranges[key, dep] = None
                else:
                    offsets = [(begin + origin - other, end + origin - other) for begin, end in offsets]
                    ranges[key, dep] = [min(x[0] for x in offsets), max(x[1] for x in offsets)]
        same = {key: {dep for dep in deps if ranges[key, dep] is not None and ranges[key, dep][1] == 0}
                for key, deps in internal.items()}
        ordered = (all(r is not None and r[1] <= 0 for r in ranges.values())
                   and all(len(part) == 1 and part[0] not in same[part[0]] for part in _scc(sorted(group), same)))
        for key in group:
            evidence[key]["schedule"].update(
                status="ordered_recurrence" if ordered else "unresolved_feedback",
                recurrence_group=sorted(group),
                period_offsets={dep: ranges[key, dep] for dep in sorted(internal[key])},
                same_period_wait_for=sorted(same[key]) if ordered else [])


def _covers_source(regions, extent):
    left, top, right, bottom, sheet = extent
    return any(s == sheet and a <= left <= right <= c and b <= top <= bottom <= d
               for a, b, c, d, s in regions)


def _root_bindings(design, outputs, values, extents):
    targets = {item["target_id"]: item for item in (design.get("design") or {}).get("targets", ())}
    valid = targets.keys() == outputs.keys() and bool(outputs)
    for name, item in outputs.items():
        target = targets.get(name, {})
        starts = [_bounds(ref) for ref in item.get("start_cells", ())]
        valid &= bool(starts and all(starts) and item.get("refs")
                      and item["selector"] == target.get("selector") and item["shape"] == target.get("shape")
                      and item["start_cells"] == target.get("start_cells")
                      and all(ref in values and extents.get(ref) for ref in item["refs"])
                      and all(_covers_source([area for ref in item["refs"] for area in extents.get(ref, ())],
                                             start) for start in starts))
    return valid


def _tail_for_output(output, evidence, templates, extents, reasons, tails):
    refs = output["refs"]
    if output["shape"]:
        return {}, ["observable_detail"]
    if len(refs) != 1 or refs[0] not in templates:
        return {}, ["unproved_output_binding"]
    key = refs[0]
    if [_bounds(ref) for ref in evidence[key]["sources"]] != [_bounds(ref) for ref in output["start_cells"]]:
        return {}, ["unproved_output_binding"]
    runs = templates[key]
    if len(runs) != 1:
        return {}, ["unproved_reduction"]
    program, fill, reads = runs[0]
    if (fill[0] != fill[2] or fill[1] != fill[3] or program["op"] != "sum"
            or len(program["args"]) != 1 or program["args"][0]["op"] != "area" or len(reads) != 1):
        return {}, ["unproved_reduction"]
    area, _, owners, _, _ = reads[0]
    if len(owners) != 1:
        return {}, ["unproved_reduction"]
    series, = owners
    if series not in evidence or extents[series] != [area]:
        return {}, ["unproved_reduction"]
    if reasons[key] or reasons[series] or series not in tails:
        return {}, sorted(set(reasons[key] + reasons[series] + ["no_proven_neutral_suffix"]))
    return {series: tails[series]}, []


def build_scope_evidence(design, binding, objects, extents, graph, templates, risks, open_reads,
                         time, indexed, confirmed_inputs, verified_source, closed_inputs):
    ontology = design["ontology"]
    inputs, calculations, outputs = (ontology[section] for section in ("inputs", "calculations", "outputs"))
    business = design.get("design") or {}
    interface = business.get("tool_interface") or {}
    declarations = {item["variable_id"]: item for item in interface.get("objects", ())}
    values = {**{k: row["value"] for k, row in inputs.items()},
              **{k: row["output"] for k, row in calculations.items()}}
    common_reasons = []
    if not verified_source or not binding.get("design_sha256"):
        common_reasons.append("unverified_source")
    if not closed_inputs:
        common_reasons.append("unclosed_input_bindings")
    if ontology.get("operator_semantics_version") != OPERATOR_SEMANTICS_VERSION:
        common_reasons.append("unverified_operator_semantics")
    if ontology.get("scope") != "fixed_trace":
        common_reasons.append("unproved_layout_across_cases")
    if not _root_bindings(design, outputs, values, extents):
        common_reasons.append("unproved_output_binding")
    if common_reasons:
        open_reads.update(graph)

    input_axes, input_evidence, unknown_axes = {}, {}, set()
    source_analysis = (design.get("object_analysis") or {}).get("objects", {})
    for key, item in inputs.items():
        value = item["value"]
        source = source_analysis.get(key, {})
        known = confirmed_inputs[key]
        if item["binding"] == "fixed_source":
            known = known & {"T"}
        if item["binding"] in {"request", "direct_external"} and not known & {"P", "S"}:
            unknown_axes.add(key)
        if item["binding"] == "unclassified":
            unknown_axes.add(key)
        input_axes[key] = known
        input_evidence[key] = {"sources": value["sources"], "binding": item["binding"],
                               "boundary_id": item["boundary_id"],
                               "geometry": _geometry(value, extents[key], source.get("time_origin"),
                                                      source.get("index_axis"),
                                                      period_axis="T" in known or (
                                                          value.get("kind") == "projection_series"
                                                          and not source.get("index_axis"))),
                               "variation_axes": "unknown" if key in unknown_axes else _axes(known)}

    static = {key: [read for _, _, reads in templates.get(key, ()) for read in reads] for key in graph}
    nodes = {key: [node for program, _, _ in templates.get(key, ()) for node in _program_nodes(program)]
             for key in graph}
    operators = {key: {node["op"] for node in ops} for key, ops in nodes.items()}
    numeric_objects = {key for key, value in values.items() if value.get("value_type") in _NUMERIC_TYPES}
    for key in numeric_objects & inputs.keys():
        declaration = declarations.get(inputs[key]["boundary_id"], {})
        if (declaration.get("value_type") != values[key]["value_type"]
                or any(cell.get("value_type") not in _NUMERIC_TYPES for cell in declaration.get("mutable_cells", ()))):
            numeric_objects.remove(key)
    error_sources = {key for key, ops in operators.items() if ops & _ERROR_OPS
                     or _numeric_coercion_may_fail(nodes[key], static[key], numeric_objects)}
    temporal_variation = {key for key in time if "row" in operators[key]
                          or any(n.get("relative") or n["op"] == "previous" for n in nodes[key])
                          or len({repr(program) for program, _, _ in templates.get(key, ())}) > 1}
    evidence, local, closures = {}, {}, {}
    for key, obj in objects.items():
        calc = calculations.get(key, {})
        val = values.get(key, {})
        grid = _geometry(val, extents.get(key, ()), calc.get("time_origin"),
                         calc.get("index_axis") or ("inferred" if key in indexed else None),
                         aligned=key in time, period_axis=key in time or (
                             val.get("kind") == "projection_series" and key not in indexed))
        problems = list(common_reasons)
        ops = operators[key]
        if ops & {"offset", "range", "columns", "unsupported", "name", "indirect"} or any(
                "computed reference" in note or "unmapped" in note or "unverified binding" in note
                or "SUMIF amount range" in note
                for note in risks.get(key, ())):
            problems.append("unresolved_reference")
        if not calc or not templates.get(key) or risks.get(key) or calc.get("review"):
            problems.append("unresolved_step3_evidence")
        if val.get("kind") == "projection_series" and key not in time | indexed:
            problems.append("unconfirmed_time_grid")
        direct = graph[key]
        closure = closures[key] = _closure(direct, graph)
        if closure & unknown_axes:
            problems.append("unconfirmed_input_axis")
        if (closure - values.keys() or direct - set().union(*(x[2] for x in static[key]))
                or any(fill[0] != fill[2] for _, fill, _ in templates.get(key, ()))):
            problems.append("unverified_read_binding")
        if {"unresolved_reference", "unverified_read_binding"}.intersection(problems):
            open_reads.add(key)
        if "retained_source_ranges" in grid:
            problems.append("unconfirmed_time_grid")
        local[key] = sorted(set(problems))
        all_sources = val.get("sources", obj["sources"])
        evidence[key] = {"schema_version": VERSION, "sources": all_sources,
                         "programs": [{k: f[k] for k in ("family_id", "origin", "fill")}
                                      for f in calc.get("formulas", ())],
                         "dependencies": {"direct": sorted(direct), "transitive": sorted(closure - {key}),
                                          "declared_offsets": {arg["ref"]: arg["offsets"]
                                                               for arg in calc.get("inputs", ()) if arg["offsets"]},
                                          "reads": _read_ranges(templates.get(key, ()))},
                         "geometry": grid, "schedule": {"status": "dependency_order",
                                                        "initial_condition": calc.get("initial_condition")},
                         "step3_review": sorted(set([*risks.get(key, ()), *calc.get("review", ())]))}
        obj["scope_evidence"] = evidence[key]

    _recurrence({key: deps & graph.keys() for key, deps in graph.items()}, static, evidence)
    for key, rec in evidence.items():
        schedule = rec["schedule"]
        if schedule["status"] == "unresolved_feedback":
            local[key].append("unresolved_feedback")
        if schedule["status"] == "ordered_recurrence":
            group = set(schedule["recurrence_group"])
            schedule["seed_fills"] = [f["fill"] for f, (_, _, reads) in
                                      zip(rec["programs"], templates.get(key, ()))
                                      if not any(deps & group for _, _, deps, _, _ in reads)]

    readers = {name: _closure(item.get("refs", ()), graph) for name, item in outputs.items()}
    geometry = {key: rec["geometry"] for key, rec in {**evidence, **input_evidence}.items()}
    period_objects = {key for key, grid in geometry.items()
                      if grid["periods"] is not None or "retained_source_ranges" in grid}
    aggregations = {key: _aggregation_waits(templates.get(key, ()), period_objects, geometry)
                    for key in graph if operators[key] & _REDUCTIONS}
    reasons, tails = {}, {}
    cell_bounds = _bounds_for_inputs(inputs, extents, declarations)
    for key, rec in evidence.items():
        closure = closures[key]
        raw = closure & inputs.keys()
        varying = set().union(*(input_axes[dep] for dep in raw))
        if (closure | {key}) & temporal_variation:
            # A reduction can consume every upstream period even when the output is scalar.
            varying.add("T")
        scope_reasons = reasons[key] = sorted({reason for dep in closure | {key} for reason in local.get(dep, ())})
        rec["variation"] = ({"axes": "unknown", "known_axes": _axes(varying)} if scope_reasons
                            else {"axes": _axes(varying)})
        wait_for = aggregations.get(key, ())
        schedule = rec["schedule"]
        schedule.update(wait_for=sorted(wait_for), independent_path_axes=[])
        if upstream_aggregations := closure & aggregations.keys():
            schedule["wait_for_aggregations"] = sorted(upstream_aggregations)
        if schedule["status"] == "unresolved_feedback":
            schedule["proven_independence"] = False
        if not scope_reasons and not any(
                inputs[dep]["value"].get("shape") and input_axes[dep] & {"P", "S"} for dep in raw):
            rec["schedule"]["independent_path_axes"] = sorted(set().union(*(input_axes[dep] for dep in raw)) & {"P", "S"})
        fixed = sorted(dep for dep in raw if inputs[dep]["binding"] == "fixed_source")
        equal = sorted(raw - set(fixed))
        rec["reuse"] = {"status": "retain" if scope_reasons else "candidate",
                        "requires_equal": equal, "fixed_sources": fixed,
                        "affected_outputs": sorted(name for name, deps in readers.items() if key in deps),
                        "reasons": scope_reasons, "lookup_segments": []}
        periods = rec["geometry"]["periods"]
        possible_error = bool((closure | {key}) & error_sources)
        if key not in period_objects:
            if possible_error:
                rec["retention"] = {"work_items": "retain", "neutral_suffix": None,
                                    "reasons": sorted({*scope_reasons, "possible_error"})}
            continue
        limits, segments = [], []
        origin = rec["geometry"]["time_origin_row"]
        can_prove_tail = periods is not None and not scope_reasons and not (closure & calculations.keys())
        for f, (program, fill, reads) in zip(rec["programs"], templates.get(key, ()) if periods else ()):
            if not scope_reasons:
                segments.extend(_lookup_segments(program, fill, reads, inputs, origin, cell_bounds))
            if can_prove_tail and (proof := _neutral_tail(program, origin, cell_bounds)):
                op, period, latest, neutral_arm = proof
                limits.append(({"fill": f["fill"], "active_when": op, "period": period, "neutral_arm": neutral_arm},
                               min(latest, fill[3] - origin + 1)))
            else:
                can_prove_tail = False
        upper = None
        if periods is not None:
            rec["reuse"]["lookup_segments"] = _join_lookup_segments(segments, periods["end"])
            upper = max([periods["start"] - 1, *(end for _, end in limits)])
            if can_prove_tail and limits and upper < periods["end"]:
                tails[key] = (upper, [item for item, _ in limits])
        rec["retention"] = {
            "work_items": "prove_neutral_arm" if key in tails else "retain",
            "neutral_suffix": _interval(upper + 1, periods["end"]) if key in tails else None,
            "reasons": sorted({*scope_reasons,
                               *({"possible_error"} if possible_error else ()),
                               *({"cross_period_dependency"} if wait_for or closure & time else ()),
                               *({"no_proven_neutral_suffix"} if key not in tails else ())}),
        }

    per_output = {}
    for name, output in outputs.items():
        deps = readers[name]
        reads = sorted(deps & period_objects)
        bound, missing_bound = _period_bound(reads, geometry, bool(deps & open_reads))
        candidate, rejected = _tail_for_output(output, evidence, templates, extents, reasons, tails)
        rejected = {*rejected, *(r for key in deps & evidence.keys() for r in reasons[key])}
        if missing_bound:
            rejected.add(missing_bound)
        if candidate and not rejected:
            # A local neutral suffix does not shorten the original range of any other dependency.
            needed = [geometry[key]["periods"]["end"] for key in reads if key not in candidate]
            cutoff = max([*needed, *(value[0] for value in candidate.values())])
            if cutoff >= bound:
                rejected.add("upstream_period_reads_require_original_range")
            else:
                bound = cutoff
        if (not candidate or rejected) and deps & error_sources:
            rejected.add("possible_error")
        per_output[name] = {"refs": output["refs"], "start_cells": output["start_cells"], "period_reads": reads,
                            "upstream_objects": sorted(deps - set(output["refs"])), "target_only": {
            "status": "candidate" if candidate and not rejected else "retain",
            "last_required_upper_bound": bound,
            "conditions": {key: value[1] for key, value in candidate.items()} if not rejected else {},
            "reasons": sorted(rejected),
        }}

    path_reasons = {r for item in per_output.values() for r in item["target_only"]["reasons"]}
    if calculations.keys() - set().union(*readers.values()):
        path_reasons.add("additional_calculation")
    full_dependencies = calculations.keys() | set().union(*readers.values(), *closures.values())
    end, missing_bound = _period_bound(period_objects & full_dependencies, geometry,
                                      bool(full_dependencies & open_reads))
    full_detail_reasons = {"observable_detail"}
    if missing_bound:
        path_reasons.add(missing_bound)
        full_detail_reasons.add(missing_bound)
    if not outputs:
        path_reasons.add("unproved_output_binding")
    path_candidate = bool(per_output and not path_reasons and all(
        item["target_only"]["status"] == "candidate" for item in per_output.values()))
    if full_dependencies & error_sources:
        full_detail_reasons.add("possible_error")
        if not path_candidate:
            path_reasons.add("possible_error")
    return {"schema_version": VERSION, "basis": "approved_static_programs" if not common_reasons else "unresolved",
            "unresolved": common_reasons,
            "reuse_contract": {"eligible_periods": "object.geometry.periods",
                               "match_across_periods": "lookup_segments_only",
                               "affects_evidence": ["cells", "branches", "errors"],
                               "invalidated_by": ["binding", "effective_inputs", "period_or_index",
                                                  "observation_contract"]},
            "read_fields": ["source_range", "object_ids", "source_row_offsets"],
            "runtime_checks": CHECKS.copy(), "inputs": input_evidence, "outputs": per_output,
            "path": {"full_detail": {"status": "retain", "last_required_upper_bound": end,
                                     "reasons": sorted(full_detail_reasons)},
                     "target_only": {"status": "candidate" if path_candidate else "retain",
                                     "last_required_upper_bound": (
                                         max(item["target_only"]["last_required_upper_bound"] for item in per_output.values())
                                         if path_candidate else end),
                                     "reasons": sorted(path_reasons)}}}
