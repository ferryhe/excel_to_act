"""Plan unconditional precedents and prove conflicting IF guards from bound operators."""

import ast
from collections import defaultdict

from openpyxl.utils.cell import get_column_letter

from excel_to_act.steps.step3.operators import ARRAY_AGGREGATES
from excel_to_act.steps.step4.modular_runtime import CONDITIONAL_AGGREGATES, criteria_range_operand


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
