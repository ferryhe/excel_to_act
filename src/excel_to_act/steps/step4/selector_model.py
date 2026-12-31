"""Standalone numeric models with one bounded integer input and static lookup tables."""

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
from excel_to_act.steps.step4.rust_project import _string, mod_source
from excel_to_act.steps.step4.selector_batch_source import PYTHON_BATCH, RUST_BATCH, selector_reuse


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


def write_selector_model(source, output, selector, targets, lower, upper, *, evidence=None):
    """Generate a .py or .rs model. The CLI reads one selector per line and writes ordered JSON arrays."""
    output = Path(output)
    if output.suffix not in (".py", ".rs") or not targets or len(set(targets)) != len(targets):
        raise ValueError("expected .py or .rs and distinct outputs")
    plan, constraints, reuse = _selector_binding(source, selector, targets, lower, upper, evidence)
    rust = output.suffix == ".rs"
    output.write_text(_source(plan, selector, targets, lower, upper, rust, constraints,
                              reuse=reuse), encoding="utf-8")


def _selector_binding(source, selector, targets, lower, upper, evidence):
    if evidence is None:
        return _bind(source, selector, targets, lower, upper), None, None
    from excel_to_act.steps.step4.selector_evidence import selector_preflight

    plan, constraints, table_sources = selector_preflight(
        source, selector, targets, lower, upper, evidence, include_table_sources=True)
    return plan, constraints, selector_reuse(plan, constraints, table_sources, evidence["sha256"])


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


def _expression(node, tables, rust=False, physical_indexes=None):
    op, *args = node
    if op == "literal":
        return repr(args[0])
    if op == "input":
        return "n"
    if op == "slot":
        return f"v[{args[0]}]"

    def render(child):
        return _expression(child, tables, rust, physical_indexes)

    if op == "INDEX":
        name, row, *column = args
        data = tables[name]
        authorization = physical_indexes.get(name) if physical_indexes is not None else None
        height, width = authorization["shape"] if authorization else (len(data), len(data[0]))
        col = f"idx({render(column[0])}, {width})" if column else "0"
        row = f"idx({render(row)}, {height})"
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
        return f"{function}({a}, {b}, {address})"
    a, b = map(render, args)
    if op == "MOD":
        return f"excel_mod({a}, {b})" if rust else f"({a} % {b})"
    if op in ("MIN", "MAX"):
        return ("f64::" if rust else "") + f"{op.lower()}({a}, {b})"
    return f"({a} {op} {b})"


def _batch_steps(plan, reuse, members, rust=False):
    tables, steps, _ = plan
    axes = {address: axis for axis, addresses in reuse["groups_by_axis"].items() for address in addresses}
    physical_indexes = reuse["physical_indexes"]
    lines = []
    mixed = 0
    for i in members:
        address, node = steps[i]
        expr = _expression(node, tables, rust, physical_indexes)
        axis = axes.get(address.casefold())
        if axis is not None:
            coordinate = {"fixed": "0", "P": "p", "S": "s"}[axis]
            closure = "|| " if rust else "lambda: "
            tag = {"fixed": 0, "P": 1, "S": 2}[axis]
            expr = f"scope.group({i}, {tag}, {coordinate}, {closure}{expr})"
        else:
            mixed += 1
        lines.append(f"    v[{i}] = {expr}" + (";" if rust else ""))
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


def _source(plan, selector, targets, lower, upper, rust=False, constraints=None, *, reuse=None):
    tables, bound, targets_expr = plan
    steps = [f"    v[{i}] = {_expression(node, tables, rust)}" + (";" if rust else "")
             for i, (_, node) in enumerate(bound)]
    outputs = [_expression(node, tables, rust) for node in targets_expr]
    checked_mod = any(node[0] == "checked_mod" for _, expr in bound for node in _walk(expr))
    lines = []
    if rust:
        for name, data in tables.items():
            lines.append(f"static {name}: [[f64; {len(data[0])}]; {len(data)}] = {data};")
        main_batch = "    if let Some(result) = batch_main() { return result; }\n" if reuse is not None else ""
        lines += [mod_source(), _RUST.replace("__BATCH_MAIN__\n", main_batch),
                  f'const DIVISION_ERROR: &str = "{ZERO_DIVISOR_ERROR["/"]}";',
                  f'const ZERO_POWER_ERRORS: [&str; 2] = [{", ".join(map(_string, POWER_ZERO_ERROR))}];',
                  f"// Operator semantics: {OPERATOR_SEMANTICS_VERSION}",
                  f"fn calculate(input: u64) -> [f64; {len(outputs)}] {{",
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
                  *steps, f"    return [{', '.join(outputs)}]", _ENTRY]
    if reuse is not None:
        coordinates, digits = _coordinate_source(constraints, rust)
        batch = _batch_steps(plan, reuse, range(len(bound)), rust)
        if rust:
            batch_runtime = RUST_BATCH.replace("__BOUNDS__", f"{lower}..={upper}").replace(
                "__OUTPUTS__", str(len(outputs)))
            lines += [coordinates, batch_runtime,
                      f"fn calculate_batch(input: u64, scope: &SelectorBatch) -> [f64; {len(outputs)}] {{",
                      "    let n = input as f64;", digits, f"    let mut v = [0.0_f64; {len(steps)}];",
                      *batch, f"    [{', '.join(outputs)}]", "}"]
        else:
            lines += [coordinates, PYTHON_BATCH.replace("__LOWER__", str(lower)).replace("__UPPER__", str(upper)),
                      "def calculate_batch(n, scope):", digits, f"    v = [0.0] * {len(steps)}",
                      *batch, f"    return [{', '.join(outputs)}]"]
    if constraints is not None:
        from excel_to_act.steps.step4.execution_plan import constraint_json

        comment = "//" if rust else "#"
        if reuse is not None:
            lines.insert(0, f"{comment} EFFECTIVE_REUSE {constraint_json(reuse)}")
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

if __name__ == '__main__':
    for line in sys.stdin:
        print(json.dumps(calculate(int(line)), allow_nan=False))
"""

_RUST = """
use std::io::{self, BufRead, Write};
fn power(base: f64, exponent: f64, address: &str) -> f64 {
    if base == 0.0 && exponent <= 0.0 {
        panic!("{address}: ^ {}", ZERO_POWER_ERRORS[usize::from(exponent == 0.0)]);
    }
    assert!(base.is_finite() && exponent.is_finite(), "{address}: ^ #NUM!");
    checked_power(base, exponent, address)
}
#[inline]
fn checked_power(base: f64, exponent: f64, address: &str) -> f64 {
    let value = base.powf(exponent);
    assert!(value.is_finite(), "{address}: ^ #NUM!");
    value
}
fn divide(left: f64, right: f64, address: &str) -> f64 {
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
fn main() -> io::Result<()> {
__BATCH_MAIN__
    let mut out = io::BufWriter::new(io::stdout().lock());
    for line in io::stdin().lock().lines() {
        let values = calculate(line?.trim().parse().expect("integer selector"));
        assert!(values.iter().all(|v| v.is_finite()));
        writeln!(out, "{values:?}")?;
    }
    out.flush()
}
"""
