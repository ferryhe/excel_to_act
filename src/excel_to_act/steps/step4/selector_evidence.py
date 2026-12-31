"""Check research selector claims against the current workbook's bound operations."""

from collections import defaultdict
from hashlib import file_digest
from pathlib import Path

from openpyxl.utils.cell import get_column_letter

from excel_to_act.steps.calculation_axes import propagate_variation, reuse_candidate
from excel_to_act.steps.step3.objects import _axes
from excel_to_act.steps.step4.execution_plan import (
    OPERATOR_SEMANTICS_VERSION, constraint_digest, execution_constraints, operation_facts,
)
from excel_to_act.steps.step4.selector_model import (
    _NUMERIC_ARITHMETIC, _NUMERIC_COMPARISONS, _bind, _parse_reference, _walk,
)

_SCHEMA = "step5.selector_evidence.v1"
_AXES = ("P", "S")
# shortcut: enumerate a bounded domain for exact coordinate proofs, use a symbolic proof for larger domains.
_MAX_REQUESTS = 100_000


def _source_sha(source):
    with Path(source).open("rb") as stream:
        return file_digest(stream, "sha256").hexdigest()


def _address(text, *, single=True):
    ref = _parse_reference(text, "") if isinstance(text, str) else None
    if not ref or not ref.sheet or single and not ref.single:
        raise ValueError(f"invalid selector evidence coordinate: {text}")
    return ref.address.casefold()


def _coordinate_rows(mapping, lower, upper, sizes):
    if not isinstance(mapping, dict):
        raise ValueError("invalid selector coordinate mapping")
    if mapping.keys() == {"explicit"}:
        rows = mapping["explicit"]
        if not isinstance(rows, list) or any(
                not isinstance(row, list) or len(row) != 3 or any(type(x) is not int for x in row)
                for row in rows):
            raise ValueError("invalid explicit selector coordinate row")
        rows = sorted(rows, key=lambda row: row[0])
        if [row[0] for row in rows] != list(range(lower, upper + 1)):
            raise ValueError("selector coordinate coverage must include every legal ordinal exactly once")
    elif mapping.keys() == {"quotient_remainder"} and mapping["quotient_remainder"] in _AXES:
        minor = mapping["quotient_remainder"]
        major = "P" if minor == "S" else "S"
        rows = []
        for n in range(lower, upper + 1):
            quotient, remainder = divmod(n - lower, sizes[minor])
            point = {minor: remainder + 1, major: quotient + 1}
            rows.append([n, point["P"], point["S"]])
    else:
        raise ValueError("expected explicit or quotient/remainder selector coordinates")
    if any(not (1 <= p <= sizes["P"] and 1 <= s <= sizes["S"]) for _, p, s in rows):
        raise ValueError("selector coordinate is outside its axis size")
    return rows


def _resolve_slot(node, steps):
    while node[0] == "slot":
        node = steps[node[1]][1]
    return node


def _index_position(value, size):
    # The numeric selector backends accept this interval and truncate toward zero.
    if not 1 <= value < size + 1:
        raise ValueError("INDEX outside source table")
    return int(value)


def _coordinate_value(node, n, steps, tables, cached):
    """Evaluate only the bound arithmetic and static lookups used as position evidence."""
    op, *args = node
    if op == "input":
        return float(n)
    if op == "literal":
        return args[0]
    if op == "slot":
        slot = args[0]
        if slot not in cached:
            cached[slot] = _coordinate_value(steps[slot][1], n, steps, tables, cached)
        return cached[slot]

    def value(child):
        return _coordinate_value(child, n, steps, tables, cached)

    if op == "INDEX":
        table = tables[args[0]]
        row = _index_position(value(args[1]), len(table))
        col = _index_position(value(args[2]), len(table[0])) if len(args) == 3 else 1
        return table[row - 1][col - 1]
    if op == "compare":
        sign = {"==": "=", "!=": "<>"}.get(args[0], args[0])
        return _NUMERIC_COMPARISONS[sign](value(args[1]), value(args[2]))
    if op == "IF":
        return value(args[1] if value(args[0]) else args[2])
    if op == "negate":
        return -value(args[0])
    if op in {"MOD", "checked_mod"}:
        return value(args[0]) % value(args[1])
    if op == "checked_div":
        op = "/"
    if op in _NUMERIC_ARITHMETIC:
        return _NUMERIC_ARITHMETIC[op](value(args[0]), value(args[1]))
    raise NotImplementedError(f"unsupported operation in selector coordinate proof: {op}")


def _index_sites(node, guards=()):
    op, *args = node
    if op == "IF":
        test, yes, no = args
        yield from _index_sites(test, guards)
        yield from _index_sites(yes, (*guards, (test, True)))
        yield from _index_sites(no, (*guards, (test, False)))
        return
    if op == "INDEX":
        yield node, guards
    for child in args:
        if isinstance(child, tuple):
            yield from _index_sites(child, guards)


def _verify_coordinates(plan, facts, targets, lower, upper, declaration):
    tables, steps, outputs = plan
    targets = dict(zip(targets, outputs, strict=True))
    axes = declaration.get("axes")
    if not isinstance(axes, dict) or axes.keys() != set(_AXES):
        raise ValueError("selector coordinate evidence requires P and S axes")
    sizes, positions, identities, roles = {}, {}, {}, {}
    for axis, spec in axes.items():
        if (not isinstance(spec, dict) or type(spec.get("size")) is not int or spec["size"] < 1
                or spec.keys() not in ({"position", "size"}, {"position", "size", "keys", "identity"})):
            raise ValueError(f"invalid selector coordinate axis: {axis}")
        position = _address(spec.get("position"))
        if position not in targets:
            raise ValueError(f"{axis} coordinate is not bound to an ordered output")
        sizes[axis] = spec["size"]
        positions[axis] = targets[position]
        if "keys" in spec:
            key_source = _address(spec["keys"], single=False)
            identity = _address(spec["identity"])
            if identity not in targets:
                raise ValueError(f"{axis} identity is not bound to an ordered output")
            node = _resolve_slot(targets[identity], steps)
            if node[0] != "INDEX" or facts["tables"][node[1]] != key_source:
                raise ValueError(f"{axis} identity output does not read its declared INDEX source")
            height, width = len(tables[node[1]]), len(tables[node[1]][0])
            if height > 1 and width > 1 or max(height, width) != sizes[axis]:
                raise ValueError(f"{axis} identity table does not match its axis")
            use = [None, axis] if width > 1 else [axis, None]
            if key_source in roles and roles[key_source] != use:
                raise ValueError(f"conflicting INDEX identity bindings at {key_source}")
            roles[key_source] = use
            identities[axis] = {"position_output": position, "identity_output": identity, "key_source": key_source}
        else:
            identities[axis] = {"position_output": position}
    if len({_address(spec["position"]) for spec in axes.values()}) != len(_AXES):
        raise ValueError("P and S coordinate outputs must be distinct")

    lookups = declaration.get("lookups")
    if not isinstance(lookups, dict):
        raise ValueError("selector evidence requires INDEX range roles")
    for name, use in lookups.items():
        address = _address(name, single=False)
        if (not isinstance(use, list) or len(use) != 2 or any(axis not in (*_AXES, None) for axis in use)
                or use == [None, None] or address in roles and roles[address] != use):
            raise ValueError(f"contradictory INDEX coordinate roles at {address}")
        roles[address] = use

    rows = _coordinate_rows(declaration.get("mapping"), lower, upper, sizes)
    by_table = defaultdict(set)
    for expr in [*(expr for _, expr in steps), *outputs]:
        for node, guards in _index_sites(expr):
            by_table[facts["tables"][node[1]]].add((node, guards))
    for address, roles_by_dimension in roles.items():
        occurrences = by_table.get(address)
        if not occurrences:
            raise ValueError(f"declared INDEX source has no bound read: {address}")
        for (_, name, *_), _ in occurrences:
            table = tables[name]
            expected = tuple(sizes[axis] if axis is not None else 1 for axis in roles_by_dimension)
            if (len(table), len(table[0])) != expected:
                raise ValueError(f"INDEX coordinate dimensions differ from their roles at {address}")

    digits = tuple((axis, positions[axis]) for axis in _AXES)
    lookups = [(address, roles[address], op) for address in sorted(roles)
               for op in sorted(by_table[address], key=repr)]
    checked_ranges, unresolved = set(), {}
    for n, p, s in rows:
        point, cache = {"P": p, "S": s, None: 1}, {}

        def checked(node, expected, *, table_size=None):
            try:
                actual = _coordinate_value(node, n, steps, tables, cache)
                if table_size is not None:
                    actual = _index_position(actual, table_size)
            except (ArithmeticError, ValueError) as exc:
                raise ValueError(f"cannot verify selector {n} coordinate: {exc}") from exc
            return actual == expected

        for axis, node in digits:
            try:
                matches = checked(node, point[axis])
            except NotImplementedError as exc:
                raise ValueError(f"cannot verify the bound {axis} selector coordinate: {exc}") from exc
            if not matches:
                raise ValueError(f"selector {n} coordinate differs from the bound {axis} output")
        for address, (row_axis, col_axis), ((_, name, row, *col), guards) in lookups:
            try:
                active = all(bool(_coordinate_value(test, n, steps, tables, cache)) is expected
                             for test, expected in guards)
            except (ArithmeticError, NotImplementedError, ValueError):
                unresolved[address] = "INDEX guard could not be verified"
                continue
            if not active:
                continue
            table = tables[name]
            coordinates = ((row, row_axis, len(table)),
                           (col[0] if col else ("literal", 1), col_axis, len(table[0])))
            for node, axis, size in coordinates:
                try:
                    matches = checked(node, point[axis], table_size=size)
                except NotImplementedError:
                    unresolved[address] = "INDEX coordinate could not be verified"
                    continue
                if not matches:
                    raise ValueError(f"selector {n} INDEX row or column differs from its bound coordinate at {address}")
            if address not in unresolved:
                checked_ranges.add(address)
    for address in roles.keys() - checked_ranges:
        unresolved.setdefault(address, "no active INDEX read in the verified range")
    return rows, positions, identities, {key: val for key, val in roles.items() if key not in unresolved}, unresolved


def _derive(source, selector, targets, lower, upper, declaration):
    if (not isinstance(declaration, dict) or declaration.keys() != {"source", "axes", "mapping", "lookups"}
            or not isinstance(declaration["source"], str) or not declaration["source"].strip()):
        raise ValueError("selector evidence requires the coordinate declaration and its source")
    if (type(lower) is not int or type(upper) is not int
            or not 1 <= lower <= upper < 2**53 or upper - lower + 1 > _MAX_REQUESTS):
        raise ValueError("invalid or unverified selector evidence range")
    addresses = [_address(target) for target in targets]
    if not addresses or len(set(addresses)) != len(addresses):
        raise ValueError("selector evidence requires distinct bound output coordinates")
    facts = {}
    source_sha = _source_sha(source)
    plan = _bind(source, selector, targets, lower, upper, evidence_facts=facts)
    if _source_sha(source) != source_sha:
        raise ValueError("selector source changed during preflight")
    rows, positions, identities, index_roles, unresolved = _verify_coordinates(
        plan, facts, addresses, lower, upper, declaration)
    tables, steps, outputs = plan

    by_address = {f"{sheet}!{get_column_letter(col)}{row}".casefold(): operation_facts(tree)
                  for (sheet, row, col), tree in facts["programs"].items()}
    executed_inline = {}
    for owner, occurrences in facts["inline_formulas"].items():
        statements = []
        for address, guards in occurrences:
            conditions = [{"address": site, "arm": arm, "operation_sha256": operation_facts(test)["operation_sha256"]}
                          for site, arm, test in guards]
            statements.append({"address": address, "conditions": conditions, **by_address[address]})
        executed_inline[owner] = list({constraint_digest(statement): statement for statement in statements}.values())

    groups, graph, varying, risks = {}, {}, {"selector": set(_AXES)}, {}
    axis_slots = {node[1]: axis for axis, node in positions.items() if node[0] == "slot"}
    for slot, (address, expression) in enumerate(steps):
        address = address.casefold()
        nodes = list(_walk(expression))
        dependencies = {node[1] for node in nodes if node[0] == "slot"}
        if ("input",) in nodes:
            dependencies.add("selector")
        graph[slot] = dependencies
        if slot in axis_slots:
            # The verified projection of the selector can vary on just its one axis.
            varying[slot], graph[slot] = {axis_slots[slot]}, set()
        elif any(node[0] == "INDEX" and facts["tables"][node[1]] not in index_roles for node in nodes):
            risks[slot] = {"Unverified INDEX coordinate read."}
        if any("possible_error" in statement["ordered_barriers"] for statement in executed_inline.get(address, ())):
            risks.setdefault(slot, set()).add("An inlined branch can raise an observable error.")
        group = groups.setdefault(address, {"members": [], "dependencies": set()})
        group["members"].append(slot)
        group["dependencies"].update(steps[dep][0].casefold() if dep != "selector" else facts["selector"]
                                     for dep in dependencies)
    blocked = propagate_variation(graph, varying, risks)
    for address, group in groups.items():
        slots = group["members"]
        group.update(by_address[address],
                     dependencies=sorted(group["dependencies"] - {address}),
                     axes="review" if blocked.intersection(slots) else _axes(set().union(*(varying[x] for x in slots))),
                     reuse_rejections=sorted({reason for slot in slots for reason in risks.get(slot, ())}))
        if inlined := executed_inline.get(address):
            barriers = set(group["ordered_barriers"])
            reads = list(group["reads"])
            for statement in inlined:
                prefix = [condition["arm"] for condition in statement["conditions"]]
                reads.extend({**read, "origin": statement["address"], "guard": prefix + read["guard"]}
                             for read in statement["reads"])
                barriers.update(statement["ordered_barriers"])
            group.update(reads=reads, ordered_barriers=sorted(barriers), inline_formulas=inlined)

    binding = {"source_sha256": source_sha, "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
               "selector": facts["selector"], "bounds": [lower, upper], "targets": addresses,
               "ordered_sha256": constraint_digest(plan), "tables_sha256": constraint_digest(tables),
               "sources_sha256": constraint_digest(facts["tables"]),
               "mapping_sha256": constraint_digest(rows), "operations_sha256": constraint_digest(by_address)}
    target_rows = [{"address": address, "ordinal": ordinal, "operand": list(operand)}
                   for ordinal, (address, operand) in enumerate(zip(addresses, outputs, strict=True))]
    schedule = {"ordered_members": [address.casefold() for address, _ in steps],
                "any_reordering": "retain_original_order",
                "request_position": "ordinal in the caller's original batch, including duplicates",
                "shard_boundaries": "consecutive slices of the original request sequence",
                "buffers": "values are local to each request; write every output in its original ordinal"}
    candidates = {
        "reuse": {"eligible": sorted(key for key, group in groups.items() if reuse_candidate(group["axes"])),
                  "requires": ["same bound sources and values", "same verified axis coordinates",
                               "same guards and observations"],
                  "rejections": {key: group["reuse_rejections"] or ["varies on both axes"]
                                 for key, group in groups.items() if not reuse_candidate(group["axes"])}},
        "terminate": {"eligible": [], "requires": ["verified period and neutral suffix"],
                      "rejections": ["no verified period or termination proof"]},
        "reorder": {"eligible": [], "requires": ["independent paths and observation order"],
                    "rejections": ["original request and fault order retained"]},
    }
    mapping = declaration["mapping"]
    coordinates = {"explicit": rows} if "explicit" in mapping else dict(mapping)
    coordinates["sizes"] = {axis: declaration["axes"][axis]["size"] for axis in _AXES}
    scope = {"kind": "research_selector", "source": declaration["source"],
             "bounds": [lower, upper], "coordinate_map": coordinates,
             "identities": identities, "lookup_roles": index_roles, "unproved_lookup_roles": unresolved,
             "strategy": "ordered"}
    constraints = execution_constraints(scope, binding, groups, target_rows, schedule, candidates)
    record = {"schema_version": _SCHEMA, "declaration": declaration, "binding": binding,
              "constraints_sha256": constraint_digest(constraints)}
    return plan, {**record, "sha256": constraint_digest(record)}, constraints, facts["tables"]


def prepare_selector_evidence(source, selector, targets, lower, upper, declaration):
    """Bind and verify a caller's coordinate and source declaration for research generation."""
    return _derive(source, selector, targets, lower, upper, declaration)[1]


def selector_preflight(source, selector, targets, lower, upper, evidence, *, include_table_sources=False):
    if (not isinstance(evidence, dict) or evidence.get("schema_version") != _SCHEMA
            or evidence.get("sha256") != constraint_digest({k: v for k, v in evidence.items() if k != "sha256"})):
        raise ValueError("invalid selector evidence digest or version")
    plan, current, constraints, table_sources = _derive(
        source, selector, targets, lower, upper, evidence.get("declaration"))
    if evidence != current:
        raise ValueError("stale selector evidence for the current source, binding, operators or range")
    return (plan, constraints, table_sources) if include_table_sources else (plan, constraints)
