"""Check research selector claims against the current workbook's bound operations."""

from collections import defaultdict
from contextlib import contextmanager
import os
import struct
import sys
from hashlib import file_digest, sha256
from zipfile import ZipFile
from pathlib import Path

from openpyxl.utils.cell import get_column_letter

from excel_to_act.steps.calculation_axes import propagate_variation, reuse_candidate
from excel_to_act.steps.step3.objects import _axes
from excel_to_act.steps.step4.execution_plan import (
    OPERATOR_SEMANTICS_VERSION, constraint_digest, constraint_digest_buffer_bytes, execution_constraints,
    operation_facts, streaming_constraint_digest,
)
from excel_to_act.steps.step4.resource_budget import memory_budget, memory_snapshot, require_memory
from excel_to_act.steps.step4.selector_coordinate_proof import quotient_proof
from excel_to_act.steps.step4.selector_model import (
    _NUMERIC_ARITHMETIC, _NUMERIC_COMPARISONS, _bind, _parse_reference, _walk,
)

_LEGACY_SCHEMA = "step5.selector_evidence.v1"
_SCHEMA = "step5.selector_evidence.v2"
_AXES = ("P", "S")



def _legacy_grid_digest(rows):
    digest = sha256(b"[")
    for i, row in enumerate(rows):
        if i:
            digest.update(b",")
        digest.update(f"[{row[0]},{row[1]},{row[2]}]".encode())
    digest.update(b"]")
    return digest.hexdigest()


def _admit_proof(source, mapping, memory_bytes, budget_trace):
    # XLSX XML, parsed cells and formula strings coexist in the existing binder.
    # This platform-independent loader prediction is reported apart from owned buffer bounds.
    with ZipFile(source) as workbook:
        expanded = sum(member.file_size for member in workbook.infolist())
    rows = mapping.get("explicit") if isinstance(mapping, dict) else None
    row_count = len(rows) if isinstance(rows, list) else 0
    # Lexicographic sorting of validated integer rows needs a list copy and Timsort scratch.
    buffer_bound = 2 * struct.calcsize("P") * row_count + sys.getsizeof([])
    _proof_phase("bind", memory_bytes, budget_trace, prediction=20 * expanded, buffers=buffer_bound)


def _proof_phase(phase, memory_bytes, trace, *, prediction=0, buffers=0):
    snapshot = memory_snapshot()
    decision = memory_budget(snapshot, memory_bytes=memory_bytes, minimum_bytes=prediction + buffers)
    if trace is not None:
        peaks = {}
        if sys.platform == "linux":
            for line in Path("/proc/self/status").read_text(encoding="ascii").splitlines():
                if line.startswith(("VmPeak:", "VmHWM:")):
                    name, value, _ = line.split()
                    scope = "process_address_space" if name == "VmPeak:" else "process_resident"
                    peaks[scope] = int(value) * 1024
        trace({"phase": phase, "snapshot": snapshot, "decision": decision, "peak_by_scope_bytes": peaks,
               "additional_prediction_bytes": prediction, "owned_buffer_upper_bytes": buffers})
    require_memory(decision, f"selector evidence {phase}")


@contextmanager
def _proof_limit(memory_bytes):
    if memory_bytes is None or sys.platform != "linux":
        yield
        return
    import resource

    soft, hard = resource.getrlimit(resource.RLIMIT_AS)
    if soft != resource.RLIM_INFINITY and soft <= memory_bytes:
        yield
        return
    if len(os.listdir("/proc/self/task")) != 1:
        raise ValueError("a hard selector evidence memory budget needs an isolated Linux process")
    resource.setrlimit(resource.RLIMIT_AS, (memory_bytes, hard))
    try:
        yield
    except MemoryError as exc:
        raise ValueError("selector evidence allocation exceeded the process address-space ceiling") from exc
    finally:
        resource.setrlimit(resource.RLIMIT_AS, (soft, hard))


def _admit_serialization(plan, constraints, reuse, memory_bytes, budget_trace):
    tables, steps, outputs = plan
    cells = sum(len(table) * len(table[0]) for table in tables.values())
    sites = sum(1 for _, expr in steps for _ in _walk(expr))
    sites += sum(1 for expr in outputs for _ in _walk(expr))
    explicit = len(constraints["scope"]["coordinate_map"].get("explicit", ())) if constraints else 0
    # Renderers may retain text for two targets, its encoded copy, and the canonical binding.
    # The envelope is a prediction for interpreter/formatter work, with a separate streaming digest buffer.
    prediction = 160 * cells + 1024 * sites + 1024 * explicit
    _proof_phase("generation serialization", memory_bytes, budget_trace,
                 prediction=prediction, buffers=constraint_digest_buffer_bytes(constraints, reuse))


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
        rows = sorted(rows)
        if len(rows) != upper - lower + 1 or any(row[0] != n for n, row in enumerate(rows, lower)):
            raise ValueError("selector coordinate coverage must include every legal ordinal exactly once")
        if any(not (1 <= p <= sizes["P"] and 1 <= s <= sizes["S"]) for _, p, s in rows):
            raise ValueError("selector coordinate is outside its axis size")
        return rows
    if mapping.keys() != {"quotient_remainder"} or mapping["quotient_remainder"] not in _AXES:
        raise ValueError("expected explicit or quotient/remainder selector coordinates")
    minor = mapping["quotient_remainder"]
    major = "P" if minor == "S" else "S"
    if upper - lower >= sizes[minor] * sizes[major]:
        raise ValueError("selector coordinate is outside its axis size")
    return None


def _grid_rows(lower, upper, sizes, minor):
    for n in range(lower, upper + 1):
        quotient, remainder = divmod(n - lower, sizes[minor])
        yield (n, remainder + 1, quotient + 1) if minor == "P" else (n, quotient + 1, remainder + 1)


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


def _verify_coordinates(plan, facts, targets, lower, upper, declaration, *, legacy):
    tables, steps, outputs = plan
    targets = dict(zip(targets, outputs, strict=True))
    bound_positions = dict(targets)
    if not legacy:
        bound_positions.update((address.casefold(), ("slot", i)) for i, (address, _) in enumerate(steps))
    axes = declaration.get("axes")
    if not isinstance(axes, dict) or axes.keys() != set(_AXES):
        raise ValueError("selector coordinate evidence requires P and S axes")
    sizes, positions, identities, roles = {}, {}, {}, {}
    for axis, spec in axes.items():
        if (not isinstance(spec, dict) or type(spec.get("size")) is not int or spec["size"] < 1
                or not legacy and spec["size"] > 2**53 or spec.keys() not in ({"position", "size"}, {"position", "size", "keys", "identity"})):
            raise ValueError(f"invalid selector coordinate axis: {axis}")
        position = _address(spec.get("position"))
        if position not in bound_positions:
            raise ValueError(f"{axis} coordinate is not bound to an ordered calculation")
        sizes[axis] = spec["size"]
        positions[axis] = bound_positions[position]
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
    compact = declaration["mapping"].get("quotient_remainder")
    checked_ranges, unresolved = set(), {}
    non_axis, unknown_indexes = set(), set()
    verify_digits = digits
    scanned = 0
    if compact is not None and not legacy:
        matches, condition, bounded_index, operands = quotient_proof(lower, upper, sizes, compact, tables, steps)
        for axis, node in digits:
            matched = matches(node, axis)
            if matched is False:
                raise ValueError(f"declared selector coordinate differs from the bound {axis} output")
            if matched is None:
                raise ValueError(f"cannot verify the bound {axis} selector coordinate using exact arithmetic; "
                                 "supply verified explicit coordinates for this mapping")
        for address, role, (node, guards) in lookups:
            if any(condition(test) is not None and condition(test) is not expected
                   for test, expected in guards):
                continue
            checks = tuple(matches(value, axis, index=True)
                           for (value, _), axis in zip(operands(node), role, strict=True))
            if all(check is True for check in checks):
                checked_ranges.add(address)
            elif False in checks and all(condition(test) is expected for test, expected in guards):
                raise ValueError(f"INDEX row or column differs from its bound coordinate at {address}")
            else:
                unresolved[address] = ("INDEX guard could not be verified" if any(
                    condition(test) is None for test, _ in guards) else "INDEX coordinate could not be verified")
        verify_digits, lookups = (), ()
        for address, occurrences in by_table.items():
            if address in roles:
                continue
            active = (node for node, guards in occurrences if not any(
                condition(test) is not None and condition(test) is not expected for test, expected in guards))
            (non_axis if all(bounded_index(node) for node in active) else unknown_indexes).add(address)
    elif not legacy:
        # Explicit rows verify the declared roles. Other reads still need a bounds proof.
        unknown_indexes.update(by_table.keys() - roles.keys())
    if rows is not None:
        verify_rows = rows
    elif legacy:
        verify_rows = _grid_rows(lower, upper, sizes, compact)
    else:
        verify_rows = ()
    for n, p, s in verify_rows:
        scanned += 1
        point, cache = {"P": p, "S": s, None: 1}, {}

        def checked(node, expected, *, table_size=None):
            try:
                actual = _coordinate_value(node, n, steps, tables, cache)
                if table_size is not None:
                    actual = _index_position(actual, table_size)
            except (ArithmeticError, ValueError) as exc:
                raise ValueError(f"cannot verify selector {n} coordinate: {exc}") from exc
            return actual == expected

        for axis, node in verify_digits:
            try:
                matches = checked(node, point[axis])
            except NotImplementedError as exc:
                raise ValueError(f"cannot verify the bound {axis} selector coordinate: {exc}") from exc
            if not matches:
                raise ValueError(f"selector {n} coordinate differs from the bound {axis} output")
        for address, (row_axis, col_axis), ((_, name, row, *col), guards) in lookups:
            if not legacy and address in unresolved:
                continue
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
    proof = {"method": "exact_binary64_quotient_remainder" if compact and not scanned else "streamed_coordinates",
             "evaluated_ordinals": scanned, "materialized_coordinates": len(rows) if rows is not None else 0,
             "bounded_non_axis_reads": sorted(non_axis), "unproved_reads": sorted(unknown_indexes)}
    return rows, positions, identities, {key: val for key, val in roles.items() if key not in unresolved}, unresolved, proof


def _derive(source, selector, targets, lower, upper, declaration, *, schema=_SCHEMA,
            memory_bytes=None, budget_trace=None):
    if (not isinstance(declaration, dict) or declaration.keys() != {"source", "axes", "mapping", "lookups"}
            or not isinstance(declaration["source"], str) or not declaration["source"].strip()):
        raise ValueError("selector evidence requires the coordinate declaration and its source")
    if (type(lower) is not int or type(upper) is not int
            or not 1 <= lower <= upper < 2**53):
        raise ValueError("invalid selector evidence range: exact binary64 integers required")
    addresses = [_address(target) for target in targets]
    if not addresses or len(set(addresses)) != len(addresses):
        raise ValueError("selector evidence requires distinct bound output coordinates")
    _admit_proof(source, declaration["mapping"], memory_bytes, budget_trace)
    with _proof_limit(memory_bytes):
        return _derive_admitted(source, selector, targets, lower, upper, declaration, addresses, schema,
                                memory_bytes, budget_trace)


def _derive_admitted(source, selector, targets, lower, upper, declaration, addresses, schema,
                     memory_bytes, budget_trace):
    legacy = schema == _LEGACY_SCHEMA
    facts = {}
    source_sha = _source_sha(source)
    plan = _bind(source, selector, targets, lower, upper, evidence_facts=facts)
    if _source_sha(source) != source_sha:
        raise ValueError("selector source changed during preflight")
    tables, steps, outputs = plan
    nodes = sum(1 for _, expr in steps for _ in _walk(expr)) + sum(1 for expr in outputs for _ in _walk(expr))
    mapping = declaration["mapping"]
    explicit = len(mapping["explicit"]) if isinstance(mapping, dict) and isinstance(mapping.get("explicit"), list) else 0
    pointer = struct.calcsize("P")
    _proof_phase("coordinates and dependencies", memory_bytes, budget_trace,
                 prediction=1024 * nodes, buffers=2 * pointer * explicit + sys.getsizeof([]))
    rows, positions, identities, index_roles, unresolved, proof = _verify_coordinates(
        plan, facts, addresses, lower, upper, declaration, legacy=legacy)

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
    axis_slots = {}
    for axis, node in positions.items():
        while node[0] == "slot":
            axis_slots[node[1]] = axis
            if legacy:
                break
            node = steps[node[1]][1]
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

    mapping = declaration["mapping"]
    coordinates = {"explicit": rows} if rows is not None else dict(mapping)
    coordinates["sizes"] = {axis: declaration["axes"][axis]["size"] for axis in _AXES}
    mapping_payload = {"bounds": [lower, upper], **coordinates}
    digest_placeholder = "0" * 64
    binding = {"source_sha256": source_sha, "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
               "selector": facts["selector"], "bounds": [lower, upper], "targets": addresses,
               "ordered_sha256": digest_placeholder, "tables_sha256": digest_placeholder,
               "sources_sha256": digest_placeholder, "mapping_sha256": digest_placeholder,
               "operations_sha256": digest_placeholder}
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
    scope = {"kind": "research_selector", "source": declaration["source"],
             "bounds": [lower, upper], "coordinate_map": coordinates,
             "identities": identities, "lookup_roles": index_roles, "unproved_lookup_roles": unresolved,
             "strategy": "ordered"}
    if not legacy:
        scope["coordinate_proof"] = {**proof, "position_slots": {str(i): axis for i, axis in axis_slots.items()}}
    constraints = execution_constraints(scope, binding, groups, target_rows, schedule, candidates)
    record = {"schema_version": schema, "declaration": declaration, "binding": binding,
              "constraints_sha256": digest_placeholder}
    sources = facts["tables"]
    _proof_phase("evidence serialization", memory_bytes, budget_trace, buffers=constraint_digest_buffer_bytes(
        plan, sources, by_address, mapping_payload, constraints, record))
    if legacy:
        mapping_rows = rows if rows is not None else _grid_rows(lower, upper, coordinates["sizes"],
                                                               coordinates["quotient_remainder"])
        mapping_sha = _legacy_grid_digest(mapping_rows)
    else:
        mapping_sha = streaming_constraint_digest(mapping_payload)
    binding.update(ordered_sha256=streaming_constraint_digest(plan), tables_sha256=streaming_constraint_digest(tables),
                   sources_sha256=streaming_constraint_digest(sources), mapping_sha256=mapping_sha,
                   operations_sha256=streaming_constraint_digest(by_address))
    record["constraints_sha256"] = streaming_constraint_digest(constraints)
    return plan, {**record, "sha256": streaming_constraint_digest(record)}, constraints, sources


def prepare_selector_evidence(source, selector, targets, lower, upper, declaration, *,
                              memory_bytes=None, budget_trace=None):
    """Bind and verify a caller's coordinate and source declaration for research generation."""
    return _derive(source, selector, targets, lower, upper, declaration,
                   memory_bytes=memory_bytes, budget_trace=budget_trace)[1]


def selector_preflight(source, selector, targets, lower, upper, evidence, *, include_table_sources=False,
                       memory_bytes=None, budget_trace=None):
    if not isinstance(evidence, dict) or evidence.get("schema_version") not in {_SCHEMA, _LEGACY_SCHEMA}:
        raise ValueError("invalid selector evidence digest or version")
    _proof_phase("evidence receipt verification", memory_bytes, budget_trace,
                 buffers=constraint_digest_buffer_bytes(evidence))
    with _proof_limit(memory_bytes):
        signed = {key: value for key, value in evidence.items() if key != "sha256"}
        if evidence.get("sha256") != streaming_constraint_digest(signed):
            raise ValueError("invalid selector evidence digest or version")
    plan, current, constraints, table_sources = _derive(
        source, selector, targets, lower, upper, evidence.get("declaration"), schema=evidence["schema_version"],
        memory_bytes=memory_bytes, budget_trace=budget_trace)
    if evidence != current:
        raise ValueError("stale selector evidence for the current source, binding, operators or range")
    return (plan, constraints, table_sources) if include_table_sources else (plan, constraints)
