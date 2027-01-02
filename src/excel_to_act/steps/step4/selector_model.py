"""Standalone numeric models with one bounded integer input and static lookup tables."""

import hashlib
import json
import math
from operator import add, mul, sub, truediv
from pathlib import Path
import re

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps.scalar_arithmetic import POWER_ZERO_ERROR, ZERO_DIVISOR_ERROR, numeric_binary
from excel_to_act.steps.step3.calculation import (
    OPERATOR_SEMANTICS_VERSION, ExcelError, _parse_formula, _parse_reference,
)
from excel_to_act.steps.step3.operators import (
    ARITHMETIC_BINARY, COMPARISONS, SIGNED_UNARY, reference_sum, sumproduct_rectangles,
)
from excel_to_act.steps.step3.power_consumers import POWER_CONSUMER_ERROR, cell_address, power_consumer_cells
from excel_to_act.steps.step4.modular_runtime import _COMPARISONS as _NUMERIC_COMPARISONS
from excel_to_act.steps.step4.period_bounds import selector_period_bounds
from excel_to_act.steps.step4.rust_project import _string, mod_source
from excel_to_act.steps.step4.selector_batch_source import RUST_PERIOD_TRACE, selector_batch_source, selector_reuse


_NUMERIC_ARITHMETIC = {"+": add, "-": sub, "*": mul, "/": truediv}
ROUND_PLACES_ERROR = "ROUND requires an integer literal for places"
_NUMBER_FORMULA = re.compile(r"=\s*([+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)\s*")


def selector_if(name, args):
    # The numeric subset needs both result arms.
    return name == "IF" and len(args) == 3


def selector_formula_number(formula):
    """Read a numeric literal formula without following any references."""
    if isinstance(formula, str) and (match := _NUMBER_FORMULA.fullmatch(formula)):
        value = float(match[1])
        if math.isfinite(value):
            return value
    return None


def _fixed_leaf(node, fixed_cell_value):
    sign = 1
    while node[0] == "unary" and node[1] in SIGNED_UNARY:
        if node[1] == "-":
            sign = -sign
        node = node[2]
    kind, value = node[:2]
    if kind == "reference" and value.single:
        value = fixed_cell_value(value)
    elif kind != "literal":
        return None
    return sign * float(value) if type(value) in (int, float) and math.isfinite(value) else None


def selector_round_places(name, args):
    if name == "ROUND" and len(args) == 2 and args[1][0] == "literal":
        places = args[1][1]
        if type(places) in (int, float) and math.isfinite(places) and float(places).is_integer():
            return int(places)
    return None


def _fixed_operand(node, fixed_cell_value):
    if node[0] == "binary" and node[1] in _NUMERIC_ARITHMETIC:
        left, right = (_fixed_leaf(child, fixed_cell_value) for child in node[2:])
        if left is None or right is None or (node[1] == "/" and right == 0):
            return None
        value = _NUMERIC_ARITHMETIC[node[1]](left, right)
        return value if math.isfinite(value) else None
    return _fixed_leaf(node, fixed_cell_value)


def selector_fixed_condition(node, fixed_cell_value):
    """Recognize known numeric IF tests without evaluating worksheet formulas."""
    if node[0] == "binary" and node[1] in COMPARISONS:
        left, right = (_fixed_operand(child, fixed_cell_value) for child in node[2:])
        return _NUMERIC_COMPARISONS[node[1]](left, right) if left is not None and right is not None else None
    value = _fixed_operand(node, fixed_cell_value)
    return bool(value) if value is not None else None


def write_selector_model(
    source,
    output,
    selector,
    targets,
    lower,
    upper,
    *,
    evidence=None,
    bounded=False,
    memory_bytes=None,
    budget_trace=None,
    research_variant=None,
):
    """Generate a .py or .rs model. The CLI reads one selector per line and writes ordered JSON arrays."""
    output = Path(output)
    if output.suffix not in (".py", ".rs") or not targets or len(set(targets)) != len(targets):
        raise ValueError("expected .py or .rs and distinct outputs")
    if type(bounded) is not bool:
        raise ValueError("bounded must be a boolean")
    if research_variant is not None and (
        research_variant != "numpy" or output.suffix != ".py" or bounded
    ):
        raise ValueError("NumPy research generation requires an untruncated Python selector")
    source_sha256 = _selector_source_hash(source) if research_variant is not None else None
    plan, constraints, reuse = _selector_binding(source, selector, targets, lower, upper, evidence,
                                                  memory_bytes=memory_bytes, budget_trace=budget_trace)
    from excel_to_act.steps.step4.selector_evidence import _admit_serialization, _proof_limit

    _admit_serialization(plan, constraints, reuse, memory_bytes, budget_trace)
    periods = None
    if bounded:
        periods = (selector_period_bounds(plan, constraints) if constraints is not None else
                   {"schema_version": "step5.period_bounds.v1", "scope": "unproved", "groups": [],
                    "binding": None, "retained_formula_slots": len(plan[1]), "path_last_required_upper_bound": None,
                    "retention_reasons": ["no_verified_selector_coordinates"]})
    with _proof_limit(memory_bytes):
        generated = _source(
            plan,
            selector,
            targets,
            lower,
            upper,
            output.suffix == ".rs",
            constraints,
            reuse=reuse,
            periods=periods,
        )
        if research_variant is not None:
            if _selector_source_hash(source) != source_sha256:
                raise ValueError("selector source changed during NumPy research generation")
            generated += _numpy_selector_source(
                plan, lower, upper, source_sha256, constraints, reuse
            )
        output.write_text(generated, encoding="utf-8")


def _selector_source_hash(path):
    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _numpy_selector_source(plan, lower, upper, source_sha256, constraints, reuse):
    from excel_to_act.steps.step4.execution_plan import streaming_constraint_digest
    from excel_to_act.steps.step4.numpy_research import NUMPY_REQUIREMENT, NUMPY_VARIANT_VERSION

    tables, steps, outputs = plan
    base = Path(__file__).parent
    budget = "" if reuse is not None else (base / "resource_budget.py").read_text(encoding="utf-8")
    record = {
        "version": NUMPY_VARIANT_VERSION,
        "status": "research",
        "dependency": NUMPY_REQUIREMENT,
        "source_sha256": source_sha256,
        "bounds": (lower, upper),
        "bound_slots_sha256": streaming_constraint_digest(plan),
        "constraints_sha256": reuse["coordinate_constraints_sha256"]
        if constraints is not None
        else None,
    }
    table_refs = "{" + ", ".join(f"{name!r}: {name}" for name in tables) + "}"
    nodes = sum(1 for _, expr in steps for _ in _walk(expr)) + sum(
        1 for expr in outputs for _ in _walk(expr)
    )
    constants = [
        f"NUMPY_RESEARCH = {record!r}",
        f"_NUMPY_SELECTOR_BOUNDS = {(lower, upper)!r}",
        f"_NUMPY_STEPS = {[expr for _, expr in steps]!r}",
        f"_NUMPY_OUTPUTS = {outputs!r}",
        f"_NUMPY_TABLES = {table_refs}",
        f"_NUMPY_VERIFIED = {reuse is not None!r}",
        f"_NUMPY_LANE_BYTES = {64 * (nodes + 1)}",
        f"_NUMPY_TABLE_BYTES = {64 * sum(len(rows) * len(rows[0]) for rows in tables.values())}",
    ]
    return "\n".join(
        (
            budget,
            (base / "numpy_research.py").read_text(encoding="utf-8"),
            *constants,
            (base / "numpy_selector.py").read_text(encoding="utf-8"),
        )
    )


def _selector_binding(source, selector, targets, lower, upper, evidence, *, facts=None,
                      memory_bytes=None, budget_trace=None):
    from excel_to_act.steps.step4.execution_plan import constraint_digest_buffer_bytes, streaming_constraint_digest
    from excel_to_act.steps.step4.selector_evidence import _admit_proof, _proof_limit, _proof_phase, selector_preflight

    if evidence is None:
        _admit_proof(source, None, memory_bytes, budget_trace)
        with _proof_limit(memory_bytes):
            return _bind(source, selector, targets, lower, upper, evidence_facts=facts), None, None

    plan, constraints, table_sources = selector_preflight(
        source, selector, targets, lower, upper, evidence, include_table_sources=True,
        memory_bytes=memory_bytes, budget_trace=budget_trace)
    tables, steps, outputs = plan
    nodes = sum(1 for _, expr in steps for _ in _walk(expr))
    prediction = 1024 * (nodes + len(steps) + len(outputs) + len(tables))
    _proof_phase("reuse metadata", memory_bytes, budget_trace,
                 prediction=prediction, buffers=constraint_digest_buffer_bytes())

    def reuse_digest(record):
        _proof_phase("reuse metadata digest", memory_bytes, budget_trace,
                     buffers=constraint_digest_buffer_bytes(record))
        return streaming_constraint_digest(record)

    with _proof_limit(memory_bytes):
        reuse = selector_reuse(
            plan, constraints, table_sources, evidence["sha256"], evidence["constraints_sha256"], reuse_digest)
    return plan, constraints, reuse


def _walk(node):
    yield node
    for child in node[1:]:
        if isinstance(child, tuple):
            yield from _walk(child)


def _can_fail(expr):
    return (expr[0] in {"^", "power_positive_exponent", "checked_div", "INDEX", "MOD", "checked_mod",
                       "ROUND", "SUMPRODUCT"}
            or any(_can_fail(child) for child in expr[1:] if isinstance(child, tuple)))


def _bind(source, selector, targets, lower, upper, *, evidence_facts=None):
    """Bind once, retaining guarded expressions inline and all other cells in dependency order."""
    if type(lower) is not int or type(upper) is not int or not 1 <= lower <= upper < 2**53:
        raise ValueError("invalid selector bounds")
    book = load_formula_workbook(source, date_serials=True)
    sheets = {ws.title.casefold(): ws for ws in book}
    tables, computed, active, steps = {}, {}, set(), []
    source_expressions = {}
    may_have_power_chain = False

    def cells(ref):
        sheet = sheets[ref.sheet.casefold()]
        return sheet.iter_rows(min_row=ref.min_row, max_row=ref.max_row,
                               min_col=ref.min_col, max_col=ref.max_col)

    def single(address):
        ref = _parse_reference(address, "")
        if not ref or not ref.single or not ref.sheet:
            raise ValueError(f"expected a qualified cell: {address}")
        return next(cells(ref))[0]

    def number(value):
        if type(value) not in (int, float) or not math.isfinite(value):
            raise ValueError(f"expected a finite numeric literal, got {value!r}")
        return float(value)

    input_cell = single(selector)
    number(input_cell.value)
    used = False
    branch_depth = 0
    inline_formulas, execution_owner, guard_path = {}, None, ()

    def fixed_cell_value(ref):
        cell = next(cells(ref))[0]
        if cell is input_cell:
            return None
        return selector_formula_number(cell.value) if cell.data_type == "f" else cell.value

    def may_bind_formula(node):
        kind, op, *args = node
        if kind == "reference":
            if not op.single:
                return True
            cell = next(cells(op))[0]
            return cell.data_type == "f" and cell is not input_cell and cell not in computed
        if kind == "call":
            operands = args[0]
            if op == "INDEX":
                operands = operands[1:]
            elif selector_if(op, operands):
                operands = operands[:1]
            return any(map(may_bind_formula, operands))
        return kind in {"binary", "unary"} and any(map(may_bind_formula, args))

    def store(address, expr):
        slot = ("slot", len(steps))
        steps.append((address, expr))
        return slot

    def read(cell):
        nonlocal used, may_have_power_chain, execution_owner, guard_path
        if cell is input_cell:
            used = True
            return ("input",)
        if cell in computed:
            return computed[cell]
        if cell.data_type != "f":
            return ("literal", number(cell.value))
        if cell in active:
            raise ValueError(f"circular reference at {cell}")
        active.add(cell)
        address = f"{cell.parent.title}!{cell.coordinate}"
        prior_owner, prior_path = execution_owner, guard_path
        if evidence_facts is not None:
            if branch_depth:
                inline_formulas.setdefault(execution_owner, []).append((address.casefold(), guard_path))
            else:
                execution_owner, guard_path = address.casefold(), ()
        try:
            tree, _ = _parse_formula(cell.value, cell.parent.title, False)
            source_expressions[cell.parent.title.casefold(), cell.row, cell.column] = tree
            may_have_power_chain |= cell.value.count("^") >= 2
            expr = emit(tree, address)
        except ValueError as exc:
            raise ValueError(f"{address}: {exc}") from exc
        finally:
            active.remove(cell)
            execution_owner, guard_path = prior_owner, prior_path
        # A guarded dependency can be invalid for inputs that skip this branch.
        if branch_depth:
            return expr
        computed[cell] = store(address, expr)
        return computed[cell]

    def lookup(args, lower_args):
        ref = args[0][1]
        if ref not in tables:
            data = []
            for row in cells(ref):
                if input_cell in row:
                    raise ValueError("selector inside static lookup range")
                data.append([number(c.value) for c in row])
            tables[ref] = (f"T{len(tables)}", data)
        name, data = tables[ref]
        if len(args) == 2 and len(data[0]) != 1:
            raise ValueError("INDEX requires a column")
        return ("INDEX", name, *lower_args(args[1:]))

    def emit(node, address, *, condition=False):
        nonlocal branch_depth, used, guard_path

        def lower_arg(arg):
            return emit(arg, address)

        def lower_args(operands):
            for index, arg in enumerate(operands):
                expr = lower_arg(arg)
                if (not branch_depth and index + 1 < len(operands) and _can_fail(expr)
                        and any(map(may_bind_formula, operands[index + 1:]))):
                    # Schedule a possible left fault before binding a later formula dependency.
                    expr = store(address, expr)
                yield expr

        kind, op, *args = node
        if kind == "literal":
            return ("literal", number(op))
        if kind == "reference" and op.single:
            return read(next(cells(op))[0])
        if kind == "unary" and op in SIGNED_UNARY:
            expr = lower_arg(args[0])
            return ("negate", expr) if op == "-" else expr
        if kind == "binary":
            a, b = lower_args(args)
            if op == "^":
                base, exponent = (_fixed_operand(arg, fixed_cell_value) for arg in args)
                if base is not None and exponent is not None:
                    value = numeric_binary(op, base, exponent, ExcelError)
                    if not isinstance(value, ExcelError):
                        return ("literal", value)
                if exponent is not None and exponent > 0:
                    return ("power_positive_exponent", a, ("literal", exponent), address)
                return (op, a, b, address)
            if op in ARITHMETIC_BINARY:
                if op == "/" and not (args[1][0] == "literal" and args[1][1] != 0):
                    return ("checked_div", a, b, address)
                return (op, a, b)
            if op in COMPARISONS:
                if not condition:
                    raise ValueError("numeric selector models support comparisons only as IF conditions")
                sign = {"=": "==", "<>": "!="}.get(op, op)
                return ("compare", sign, a, b)
        if kind == "call":
            children = args[0]
            if op == "INDEX" and len(children) in (2, 3) and children[0][0] == "reference":
                return lookup(children, lower_args)
            if (ref := reference_sum(op, children)) is not None:
                return ("SUM", *(read(c) for row in cells(ref) for c in row))
            if op == "SUMPRODUCT":
                refs, _ = sumproduct_rectangles(children)
                columns = [[read(c) for row in cells(ref) for c in row] for ref in refs]
                return ("SUMPRODUCT", *(("product", *term) for term in zip(*columns, strict=True)))
            if selector_if(op, children):
                prior_path = guard_path
                if evidence_facts is not None:
                    guard_path = (*prior_path, (address.casefold(), "IF.condition", children[0]))
                test = emit(children[0], address, condition=True)
                selected = selector_fixed_condition(children[0], fixed_cell_value)
                branch_depth += 1
                # Both arms must lower, even when one cannot establish an input dependency.
                used_before = used
                if evidence_facts is not None:
                    guard_path = (*prior_path, (address.casefold(), "IF.true", children[0]))
                yes = lower_arg(children[1])
                yes_used = used
                used = used_before
                if evidence_facts is not None:
                    guard_path = (*prior_path, (address.casefold(), "IF.false", children[0]))
                no = lower_arg(children[2])
                guard_path = prior_path
                used = used_before or (selected is not False and yes_used) or (selected is not True and used)
                branch_depth -= 1
                return ("IF", test, yes, no)
            if op == "ROUND":
                places = selector_round_places(op, children)
                if places is None:
                    raise ValueError(ROUND_PLACES_ERROR)
                return (op, lower_arg(children[0]), places)
            if len(children) == 2 and op in {"MIN", "MAX", "MOD"}:
                a, b = lower_args(children)
                if op == "MOD" and _fixed_operand(children[1], fixed_cell_value) in (None, 0):
                    return ("checked_mod", a, b, address)
                return (op, a, b)
        raise ValueError(f"unsupported selector expression {kind} {op}")

    try:
        outputs = [read(single(target)) for target in targets]
        if may_have_power_chain and (key := next(power_consumer_cells(
                source_expressions, index_selection=True), None)) is not None:
            address = cell_address(key, {key: ws.title for key, ws in sheets.items()})
            raise ValueError(f"{address}: {POWER_CONSUMER_ERROR}")
    finally:
        book.close()
    if not used:
        raise ValueError("no output depends on the selector")
    if evidence_facts is not None:
        selected = f"{input_cell.parent.title}!{input_cell.coordinate}".casefold()
        evidence_facts.update(selector=selected, programs=source_expressions, inline_formulas=inline_formulas,
                              tables={name: ref.address.casefold() for ref, (name, _) in tables.items()})
    return dict(tables.values()), steps, outputs


def _expression(
    node, tables, rust=False, physical_indexes=None, *, index_address=None, math_sites=()
):
    op, *args = node
    if op == "literal":
        return repr(args[0])
    if op == "input":
        return "n"
    if op == "slot":
        return f"v[{args[0]}]"

    def render(child):
        return _expression(
            child,
            tables,
            rust,
            physical_indexes,
            index_address=index_address,
            math_sites=math_sites,
        )

    if op == "INDEX":
        name, row, *column = args
        data = tables[name]
        authorization = physical_indexes.get(name) if physical_indexes is not None else None
        height, width = authorization["shape"] if authorization else (len(data), len(data[0]))

        def index(value, size, axis):
            if index_address is not None:
                return f"idx_at({render(value)}, {size}, {_string(index_address)}, {_string(axis)})"
            return f"idx({render(value)}, {size})"

        col = index(column[0], width, "column") if column else "0"
        row = index(row, height, "row")
        if physical_indexes is not None:
            table = f"&{name}" if rust else name
            if authorization is None or authorization["mode"] != "checked_immutable_cell":
                return f"scope.index_unproved({table}, {row}, {col})"
            return f"scope.indexed({name[1:]}, {table}, {row}, {col})"
        return f"{name}[{row}][{col}]"
    if op == "compare":
        sign, a, b = args
        test = f"{render(a)} {sign} {render(b)}"
        return f"(if {test} {{1.0}} else {{0.0}})" if rust else f"float({test})"
    if op == "negate":
        return f"(-{render(args[0])})"
    if op == "ROUND":
        helper = "scope.rounded" if physical_indexes is not None else "rounded"
        return f"{helper}({render(args[0])}, {args[1]})"
    if op == "IF":
        test, yes, no = map(render, args)
        if rust:
            return f"(if ({test}) != 0.0 {{ {yes} }} else {{ {no} }})"
        return f"({yes} if {test} else {no})"
    if op == "SUM":
        return "(" + " + ".join(map(render, args)) + ")"
    if op == "product":
        return " * ".join(map(render, args))
    if op == "SUMPRODUCT":
        return "finite_sumproduct(0.0 + " + " + ".join(map(render, args)) + ")"
    if op in {"^", "power_positive_exponent", "checked_div", "checked_mod"}:
        a, b = map(render, args[:2])
        address = _string(args[2]) if rust else repr(args[2])
        function = {"^": "power", "checked_div": "divide", "power_positive_exponent": "checked_power"}.get(op, op)
        prefix = "trial_math::" if id(node) in math_sites else ""
        return f"{prefix}{function}({a}, {b}, {address})"
    a, b = map(render, args)
    if op == "MOD":
        prefix = "trial_math::" if id(node) in math_sites else ""
        return f"{prefix}excel_mod({a}, {b})" if rust else f"({a} % {b})"
    if op in ("MIN", "MAX"):
        return ("f64::" if rust else "") + f"{op.lower()}({a}, {b})"
    return f"({a} {op} {b})"


def _batch_steps(
    plan, reuse, members, rust=False, periods=None, *, trace_indexes=False, math_sites=()
):
    tables, steps, _ = plan
    axes = {address: axis for axis, addresses in reuse["groups_by_axis"].items() for address in addresses}
    physical_indexes = reuse["physical_indexes"]
    lines = []
    mixed = 0
    groups = (periods or {}).get("groups", ())
    period_members = {slot: (number, period) for number, group in enumerate(groups)
                      for slot, period in group["members"]}
    for i in members:
        address, node = steps[i]
        expr = _expression(
            node,
            tables,
            rust,
            physical_indexes,
            index_address=address if trace_indexes else None,
            math_sites=math_sites,
        )
        axis = axes.get(address.casefold())
        if axis is not None:
            coordinate = {"fixed": "0", "P": "p", "S": "s"}[axis]
            closure = "|| " if rust else "lambda: "
            tag = {"fixed": 0, "P": 1, "S": 2}[axis]
            expr = f"scope.group({i}, {tag}, {coordinate}, {closure}{expr})"
        member = period_members.get(i)
        if member is None:
            mixed += axis is None
            lines.append(f"    v[{i}] = {expr}" + (";" if rust else ""))
            continue
        number, period = member
        group = groups[number]
        limit = f"period_limit_{number}"
        if i == group["members"][0][0]:
            endpoint = _expression(group["endpoint"], tables, rust)
            args = f"{number}, {endpoint}, {group['start']}, {group['end']}, "
            strict = group["comparison"] == "<"
            mixed_periods = tuple(sorted(p for member, p in group["members"] if steps[member][0].casefold() not in axes))
            if rust:
                lines.append(f"    let {limit} = scope.period_limit({args}{str(strict).lower()});")
            else:
                lines.append(f"    {limit} = scope.period_limit({args}{strict})")
            if mixed_periods:
                count = (f"({limit} - {group['start'] - 1}) as usize" if rust else
                         f"{limit} - ({group['start'] - 1})")
                if len(mixed_periods) != len(group["members"]):
                    count = (f"{list(mixed_periods)}.partition_point(|period| *period <= {limit})" if rust else
                             f"bisect_right({mixed_periods!r}, {limit})")
                lines.append(f"    scope.count(3, {count})" + (";" if rust else ""))
        if rust:
            lines.append(f"    v[{i}] = if {period} <= {limit} {{ {expr} }} else {{ 0.0 }};")
        else:
            lines.append(f"    v[{i}] = {expr} if {period} <= {limit} else 0.0")
    if mixed:
        lines.append(f"    scope.count(3, {mixed})" + (";" if rust else ""))
    return lines


def _coordinate_source(constraints, rust):
    mapping = constraints["scope"]["coordinate_map"]
    lower = constraints["scope"]["bounds"][0]
    if "explicit" in mapping:
        values = [tuple(row[1:]) for row in mapping["explicit"]]
        table = f"COORDINATES[{f'(input - {lower}) as usize' if rust else f'n - {lower}'}]"
        return (f"const COORDINATES: [(u64, u64); {len(values)}] = [{', '.join(map(str, values))}];",
                f"    let (p, s) = {table};") if rust else (f"COORDINATES = {tuple(values)!r}", f"    p, s = {table}")
    minor = mapping["quotient_remainder"]
    size = mapping["sizes"][minor]
    major, minor = ("s", "p") if minor == "P" else ("p", "s")
    if rust:
        return "", f"    let ({major}, {minor}) = ((input - {lower}) / {size} + 1, (input - {lower}) % {size} + 1);"
    return "", f"    {major}, {minor} = divmod(n - {lower}, {size})\n    {major} += 1\n    {minor} += 1"


def _stream_source(template, trace_record, rust):
    """Add missing-proof diagnostics to the existing standalone input loop."""
    selector = 'line?.trim().parse().expect("integer selector")' if rust else "int(line)"
    option = assignment = trace = summary = ""
    if trace_record is not None:
        work = {"period_work": {"processed_group_periods": 0, "omitted_group_periods": 0,
                                "last_request_bounds": [], "path_last_required_upper_bound": None,
                                "retention_reasons": trace_record["retention_reasons"], "enabled": False}}
        if rust:
            option = ('    let mut args = std::env::args_os().skip(1);\n'
                      '    let batch = args.next().is_some_and(|arg| arg == "--batch");\n'
                      '    let trace = batch && args.skip(1).any(|arg| arg == "--period-trace");\n')
            payload = _string(json.dumps(trace_record)[1:-1])
            trace = ('        if trace {\n'
                     '            eprintln!("{{\\"selector\\":{selector},{}}}", ' + payload + ');\n'
                     '        }\n')
            assignment = f"        let selector = {selector};\n"
            summary = ('    if batch {\n'
                       f'        eprintln!("{{}}", {_string(json.dumps(work))});\n'
                       '    }\n')
        else:
            option = ('    batch = sys.argv[1:2] == ["--batch"]\n'
                      '    trace = batch and "--period-trace" in sys.argv[3:]\n')
            trace = ('        if trace:\n'
                     f'            print(json.dumps({{"selector": selector, **{trace_record!r}}}), file=sys.stderr)\n')
            assignment = f"        selector = {selector}\n"
            summary = f"    if batch:\n        print(json.dumps({work!r}), file=sys.stderr)\n"
        selector = "selector"
    if rust:
        summary = ("    out.flush()?;\n" + summary + "    Ok(())\n" if summary else "    out.flush()\n")
    return (template.replace("__STREAM_TRACE_OPTION__", option).replace("__STREAM_INPUT__", assignment)
            .replace("__STREAM_SELECTOR__", selector).replace("__STREAM_TRACE__", trace)
            .replace("__STREAM_SUMMARY__", summary))


def _source(
    plan,
    selector,
    targets,
    lower,
    upper,
    rust=False,
    constraints=None,
    *,
    reuse=None,
    periods=None,
    native=False,
    math_sites=(),
):
    tables, bound, targets_expr = plan
    steps = [
        f"    v[{i}] = {_expression(node, tables, rust, math_sites=math_sites)}"
        + (";" if rust else "")
        for i, (_, node) in enumerate(bound)
    ]
    outputs = [_expression(node, tables, rust) for node in targets_expr]
    checked_mod = any(node[0] == "checked_mod" for _, expr in bound for node in _walk(expr))
    lines = []
    trace_record = None
    if periods is not None and reuse is None:
        trace_record = {"last_required_by_group": [], "path_last_required_upper_bound": None,
                        "retention_reasons": periods["retention_reasons"]}
    if rust:
        for name, data in tables.items():
            lines.append(f"static {name}: [[f64; {len(data[0])}]; {len(data)}] = {data};")
        main_batch = "    if let Some(result) = batch_main() { return result; }\n" if reuse is not None else ""
        stream = _RUST if native else _stream_source(_RUST + _RUST_MAIN, trace_record, rust=True)
        calculate = "calculate_cpu" if native else "calculate"
        lines += [mod_source(), stream.replace("__BATCH_MAIN__\n", main_batch),
                  f'const DIVISION_ERROR: &str = "{ZERO_DIVISOR_ERROR["/"]}";',
                  f'const ZERO_POWER_ERRORS: [&str; 2] = [{", ".join(map(_string, POWER_ZERO_ERROR))}];',
                  f"// Operator semantics: {OPERATOR_SEMANTICS_VERSION}",
                  f"fn {calculate}(input: u64) -> [f64; {len(outputs)}] {{",
                  f"    assert!(({lower}..={upper}).contains(&input));", "    let n = input as f64;",
                  f"    let mut v = [0.0_f64; {len(steps)}];", *steps, f"    [{', '.join(outputs)}]", "}"]
        if checked_mod:
            lines += [f'const MOD_ERROR: &str = "{ZERO_DIVISOR_ERROR["MOD"]}";', _RUST_MOD]
    else:
        lines += [_PYTHON, f"SELECTOR = {selector!r}", f"TARGETS = {tuple(targets)!r}",
                  f"OPERATOR_SEMANTICS_VERSION = {OPERATOR_SEMANTICS_VERSION}",
                  f'DIVISION_ERROR = {ZERO_DIVISOR_ERROR["/"]!r}', f"ZERO_POWER_ERRORS = {POWER_ZERO_ERROR!r}"]
        if checked_mod:
            lines += [f'MOD_ERROR = {ZERO_DIVISOR_ERROR["MOD"]!r}', _PYTHON_MOD]
        for name, data in tables.items():
            if reuse is not None:
                lines.append(f"{name} = tuple(map(tuple, json.loads({json.dumps(data)!r})))")
            else:
                lines.append(f"{name} = json.loads({json.dumps(data)!r})")
        lines += ["def calculate(n):", f"    if type(n) is not int or not {lower} <= n <= {upper}:",
                  "        raise ValueError('invalid selector')", f"    v = [0.0] * {len(steps)}",
                  *steps, f"    return [{', '.join(outputs)}]",
                  _ENTRY + (_stream_source(_STREAM_ENTRY, trace_record, rust=False)
                            if reuse is None else "")]
    if reuse is not None:
        coordinates, digits = _coordinate_source(constraints, rust)
        if not rust:
            lines.append(f"SELECTOR_BOUNDS = ({lower}, {upper})")
        sizes = reuse["grid"]["sizes"]
        keys = sum(len(reuse["groups_by_axis"][axis]) * sizes.get(axis, 1) for axis in ("fixed", "P", "S"))
        keys += sum(row["shape"][0] * row["shape"][1] for row in reuse["physical_indexes"].values()
                    if row["mode"] == "checked_immutable_cell")
        lines += [coordinates, selector_batch_source(rust=rust, lower=lower, upper=upper,
                                                    output_count=len(outputs), step_count=len(bound),
                                                    cache_keys=keys, periods=periods)]
        for name, bounded in (("calculate_batch", None), ("calculate_bounded_batch", periods)):
            if name == "calculate_bounded_batch" and bounded is None:
                continue
            batch = _batch_steps(
                plan, reuse, range(len(bound)), rust, bounded, math_sites=math_sites
            )
            if rust:
                lines += [f"fn {name}(input: u64, scope: &SelectorBatch) -> [f64; {len(outputs)}] {{",
                          "    let n = input as f64;", digits, f"    let mut v = [0.0_f64; {len(steps)}];",
                          *batch, f"    [{', '.join(outputs)}]", "}"]
            else:
                lines += [f"def {name}(n, scope):", digits, f"    v = [0.0] * {len(steps)}",
                          *batch, f"    return [{', '.join(outputs)}]"]
        if periods is not None:
            if rust:
                reasons = ", ".join(map(_string, periods["retention_reasons"]))
                lines += [f"const PERIOD_REASONS: &[&str] = &[{reasons}];", RUST_PERIOD_TRACE]
            else:
                lines += ["from bisect import bisect_right",
                          f"PERIOD_BOUNDS = {{'retention_reasons': {periods['retention_reasons']!r}}}"]
        if not rust:
            lines.append(_PYTHON_ENTRY.replace("__BATCH_PERIOD_OPTIONS__", "True" if periods is not None else "False"))
    if constraints is not None or periods is not None:
        from excel_to_act.steps.step4.execution_plan import constraint_json

        comment = "//" if rust else "#"
        if periods is not None:
            lines.insert(0, f"{comment} EFFECTIVE_PERIOD_BOUNDS {constraint_json(periods)}")
        if reuse is not None:
            lines.insert(0, f"{comment} EFFECTIVE_REUSE {constraint_json(reuse)}")
        if constraints is not None:
            lines.insert(0, f"{comment} EXECUTION_CONSTRAINTS {constraint_json(constraints)}")
    return "\n".join(lines) + "\n"


_PYTHON = """import json, math, sys
from decimal import Decimal, ROUND_HALF_UP

def power(base, exponent, address):
    if base == 0 and exponent <= 0:
        raise ValueError(f'{address}: ^ {ZERO_POWER_ERRORS[exponent == 0]}')
    if not (math.isfinite(base) and math.isfinite(exponent)):
        raise ValueError(f'{address}: ^ #NUM!')
    return checked_power(base, exponent, address)

def checked_power(base, exponent, address):
    try:
        value = math.pow(base, exponent)
    except (OverflowError, ValueError) as exc:
        raise ValueError(f'{address}: ^ #NUM!') from exc
    if not math.isfinite(value):
        raise ValueError(f'{address}: ^ #NUM!')
    return value

def divide(left, right, address):
    if right == 0:
        raise ZeroDivisionError(f'{address}: / {DIVISION_ERROR}')
    return left / right

def finite_sumproduct(value):
    if not math.isfinite(value):
        raise ValueError('SUMPRODUCT requires a finite numeric result')
    return value

def idx(value, size):
    if not 1 <= value < size + 1:
        raise ValueError('INDEX outside source table')
    return int(value) - 1

def rounded(value, places):
    return float(Decimal(str(value)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))
"""

_PYTHON_MOD = """
def checked_mod(left, right, address):
    if right == 0:
        raise ZeroDivisionError(f'{address}: MOD {MOD_ERROR}')
    return left % right
"""

_RUST_MOD = """
fn checked_mod(left: f64, right: f64, address: &str) -> f64 {
    assert!(right != 0.0, "{address}: MOD {MOD_ERROR}");
    excel_mod(left, right)
}
"""

_ENTRY = """
def run_model(inputs):
    if inputs.keys() != {SELECTOR}:
        raise ValueError('expected exactly ' + SELECTOR)
    values = calculate(inputs[SELECTOR])
    if not all(map(math.isfinite, values)):
        raise ValueError('non-finite output')
    return {'targets': dict(zip(TARGETS, values))}

"""

_STREAM_ENTRY = """if __name__ == '__main__':
    if any(arg == "--memory-bytes" or arg.startswith("--memory-bytes=") for arg in sys.argv[1:]):
        raise SystemExit("--memory-bytes requires a verified --batch invocation")
__STREAM_TRACE_OPTION__    for line in sys.stdin:
__STREAM_INPUT__        print(json.dumps(calculate(__STREAM_SELECTOR__), allow_nan=False))
__STREAM_TRACE____STREAM_SUMMARY__"""

_PYTHON_ENTRY = """
if __name__ == '__main__':
    if sys.argv[1:2] == ["--batch"]:
        import argparse
        import shutil
        from tempfile import TemporaryFile

        parser = argparse.ArgumentParser(prog="model.py --batch")
        parser.add_argument("cache_entries", type=int, nargs="?")
        parser.add_argument("--memory-bytes", type=int)
        if __BATCH_PERIOD_OPTIONS__:
            parser.add_argument("--bounded", action="store_true")
            parser.add_argument("--period-trace", action="store_true")
        options = parser.parse_args(sys.argv[2:])
        period = {}
        if __BATCH_PERIOD_OPTIONS__:
            def trace(record):
                print(json.dumps(record), file=sys.stderr)
            period = dict(bounded=options.bounded, period_trace=trace if options.period_trace else None)

        def selectors():
            while line := sys.stdin.readline(129):
                if len(line) == 129:
                    raise ValueError("selector input line is too long")
                yield int(line)

        copy_chars = SELECTOR_BUFFER_BYTES
        # Account for concurrent file buffers, text and encoded copies, and a single JSON row.
        copy_bytes = 8 * copy_chars
        allocator_slack = selector_allocator_slack()
        staging_bytes = copy_bytes + 128 * len(TARGETS) + allocator_slack
        scope = batch(cache_entries=options.cache_entries, memory_bytes=options.memory_bytes,
                      _pending_bytes=staging_bytes, **period)
        with TemporaryFile(mode="w+", encoding="ascii", buffering=copy_chars) as staged:
            with scope, TemporaryFile(buffering=copy_chars) as requests:
                _, checked = stage_selector_requests(selectors(), requests, *SELECTOR_BOUNDS)
                for row in scope.ordered_rows(checked):
                    print(json.dumps(row, allow_nan=False), file=staged)
            # The request spool and cache are gone before checking current delivery headroom.
            scope.stats["publication_resource_budget"] = require_memory(memory_budget(
                memory_snapshot(), memory_bytes=options.memory_bytes, minimum_bytes=copy_bytes + allocator_slack),
                "selector result publication")
            staged.seek(0)
            shutil.copyfileobj(staged, sys.stdout, length=copy_chars)
            sys.stdout.flush()
        print(json.dumps(scope.stats), file=sys.stderr)
    else:
        if any(arg == "--memory-bytes" or arg.startswith("--memory-bytes=") for arg in sys.argv[1:]):
            raise SystemExit("--memory-bytes requires a verified --batch invocation")
        for line in sys.stdin:
            print(json.dumps(calculate(int(line)), allow_nan=False))
"""


_RUST_POWER = """__VISIBILITY__fn power(base: f64, exponent: f64, address: &str) -> f64 {
    if base == 0.0 && exponent <= 0.0 {
        panic!("{address}: ^ {}", ZERO_POWER_ERRORS[usize::from(exponent == 0.0)]);
    }
    assert!(base.is_finite() && exponent.is_finite(), "{address}: ^ #NUM!");
    checked_power(base, exponent, address)
}
#[inline]
__VISIBILITY__fn checked_power(base: f64, exponent: f64, address: &str) -> f64 {
    let value = __POW__;
    assert!(value.is_finite(), "{address}: ^ #NUM!");
    value
}
"""


def rust_power_source(operation="base.powf(exponent)", visibility=""):
    return _RUST_POWER.replace("__POW__", operation).replace("__VISIBILITY__", visibility)


_RUST = (
    """
use std::io::{self, BufRead, Write};
"""
    + rust_power_source()
    + """fn divide(left: f64, right: f64, address: &str) -> f64 {
    assert!(right != 0.0, "{address}: / {DIVISION_ERROR}");
    left / right
}
fn finite_sumproduct(value: f64) -> f64 {
    assert!(value.is_finite(), "SUMPRODUCT requires a finite numeric result");
    value
}
fn idx(value: f64, size: usize) -> usize {
    assert!(value >= 1.0 && value < (size + 1) as f64);
    value as usize - 1
}
fn rounded(value: f64, places: i32) -> f64 {
    // Shift the decimal point before rounding so 1.005 stays a half-cent tie.
    let scaled: f64 = format!("{value}e{places}").parse().unwrap();
    scaled.round() / 10.0_f64.powi(places)
}
"""
)
_RUST_MAIN = """fn main() -> io::Result<()> {
__BATCH_MAIN__
    if std::env::args_os().skip(1).any(|arg| arg.to_str().is_some_and(
        |arg| arg == "--memory-bytes" || arg.starts_with("--memory-bytes=")
    )) {
        return Err(io::Error::new(io::ErrorKind::InvalidInput, "--memory-bytes requires a verified --batch invocation"));
    }
__STREAM_TRACE_OPTION__    let mut out = io::BufWriter::new(io::stdout().lock());
    for line in io::stdin().lock().lines() {
__STREAM_INPUT__        let values = calculate(__STREAM_SELECTOR__);
        assert!(values.iter().all(|v| v.is_finite()));
        writeln!(out, "{values:?}")?;
__STREAM_TRACE__    }
__STREAM_SUMMARY__}
"""
