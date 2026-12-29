"""Standalone numeric models with one bounded integer input and static lookup tables."""

import json
import math
from pathlib import Path

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps.step3.calculation import _parse_formula, _parse_reference
from excel_to_act.steps.step4.rust_project import mod_source


def write_selector_model(source, output, selector, targets, lower, upper):
    """Generate a .py or .rs model. The CLI reads one selector per line and writes ordered JSON arrays."""
    output = Path(output)
    if output.suffix not in (".py", ".rs") or not targets or len(set(targets)) != len(targets):
        raise ValueError("expected .py or .rs and distinct outputs")
    if type(lower) is not int or type(upper) is not int or not 1 <= lower <= upper < 2**53:
        raise ValueError("invalid selector bounds")
    rust = output.suffix == ".rs"
    book = load_formula_workbook(source, date_serials=True)
    sheets = {ws.title.casefold(): ws for ws in book}
    tables, computed, active, steps = {}, {}, set(), []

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

    def read(cell):
        nonlocal used
        if cell is input_cell:
            used = True
            return "n"
        if cell in computed:
            return computed[cell]
        if cell.data_type != "f":
            return repr(number(cell.value))
        if cell in active:
            raise ValueError(f"circular reference at {cell}")
        active.add(cell)
        tree, _ = _parse_formula(cell.value, cell.parent.title, False)
        expr = emit(tree)
        active.remove(cell)
        # A guarded dependency can be invalid for inputs that skip this branch.
        if branch_depth:
            return expr
        slot = f"v[{len(steps)}]"
        steps.append(f"    {slot} = {expr}" + (";" if rust else ""))
        computed[cell] = slot
        return slot

    def lookup(args):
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
        row = emit(args[1])
        col = f"idx({emit(args[2])}, {len(data[0])})" if len(args) == 3 else "0"
        return f"{name}[idx({row}, {len(data)})][{col}]"

    def emit(node, *, condition=False):
        nonlocal branch_depth
        kind, op, *args = node
        if kind == "literal":
            return repr(number(op))
        if kind == "reference" and op.single:
            return read(next(cells(op))[0])
        if kind == "unary" and op in ("+", "-"):
            expr = emit(args[0])
            return f"(-{expr})" if op == "-" else expr
        if kind == "binary":
            a, b = map(emit, args)
            if op == "^":
                return f"f64::powf({a}, {b})" if rust else f"({a} ** {b})"
            if op == "/" and rust and not (args[1][0] == "literal" and args[1][1] != 0):
                # A later MIN or MAX could otherwise hide an infinite quotient.
                return f'({a} / {{ let d = {b}; assert!(d != 0.0, "#DIV/0!"); d }})'
            if op in ("+", "-", "*", "/"):
                return f"({a} {op} {b})"
            if op in ("=", "<>", "<", ">", "<=", ">="):
                if not condition:
                    raise ValueError("numeric selector models support comparisons only as IF conditions")
                sign = {"=": "==", "<>": "!="}.get(op, op)
                return f"(if {a} {sign} {b} {{1.0}} else {{0.0}})" if rust else f"float({a} {sign} {b})"
        if kind == "call":
            children = args[0]
            if op == "INDEX" and len(children) in (2, 3) and children[0][0] == "reference":
                return lookup(children)
            if (op, len(children)) in (("SUM", 1), ("SUMPRODUCT", 2)) and all(
                    child[0] == "reference" for child in children):
                refs = [child[1] for child in children]
                if len({(r.max_row - r.min_row, r.max_col - r.min_col) for r in refs}) != 1:
                    raise ValueError("mismatched SUMPRODUCT ranges")
                columns = [[read(c) for row in cells(ref) for c in row] for ref in refs]
                return "(" + " + ".join(" * ".join(term) for term in zip(*columns)) + ")"
            if op == "IF" and len(children) == 3:
                test = emit(children[0], condition=True)
                branch_depth += 1
                yes, no = map(emit, children[1:])
                branch_depth -= 1
                if rust:
                    return f"(if ({test}) != 0.0 {{ {yes} }} else {{ {no} }})"
                return f"({yes} if {test} else {no})"
            if len(children) == 2:
                a, b = map(emit, children)
                if op == "MOD":
                    return f"excel_mod({a}, {b})" if rust else f"({a} % {b})"
                if op in ("MIN", "MAX"):
                    return ("f64::" if rust else "") + f"{op.lower()}({a}, {b})"
                if op == "ROUND" and children[1][0] == "literal" and float(b).is_integer():
                    return f"rounded({a}, {int(float(b))})"
        raise ValueError(f"unsupported selector expression {kind} {op}")

    outputs = [read(single(target)) for target in targets]
    if not used:
        raise ValueError("no output depends on the selector")
    book.close()
    lines = []
    if rust:
        for name, data in tables.values():
            lines.append(f"static {name}: [[f64; {len(data[0])}]; {len(data)}] = {data};")
        lines += [mod_source(), _RUST, f"fn calculate(input: u64) -> [f64; {len(outputs)}] {{",
                  f"    assert!(({lower}..={upper}).contains(&input));", "    let n = input as f64;",
                  f"    let mut v = [0.0_f64; {len(steps)}];", *steps, f"    [{', '.join(outputs)}]", "}"]
    else:
        lines += [_PYTHON, f"SELECTOR = {selector!r}", f"TARGETS = {tuple(targets)!r}"]
        for name, data in tables.values():
            lines.append(f"{name} = json.loads({json.dumps(data)!r})")
        lines += ["def calculate(n):", f"    if type(n) is not int or not {lower} <= n <= {upper}:",
                  "        raise ValueError('invalid selector')", f"    v = [0.0] * {len(steps)}",
                  *steps, f"    return [{', '.join(outputs)}]", _ENTRY]
    output.write_text("\n".join(lines) + "\n", encoding="utf-8")


_PYTHON = """import json, math, sys
from decimal import Decimal, ROUND_HALF_UP

def idx(value, size):
    if not 1 <= value < size + 1:
        raise ValueError('INDEX outside source table')
    return int(value) - 1

def rounded(value, places):
    return float(Decimal(str(value)).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))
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
    let mut out = io::BufWriter::new(io::stdout().lock());
    for line in io::stdin().lock().lines() {
        let values = calculate(line?.trim().parse().expect("integer selector"));
        assert!(values.iter().all(|v| v.is_finite()));
        writeln!(out, "{values:?}")?;
    }
    out.flush()
}
"""
