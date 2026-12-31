"""Lossless vertical formula templates shared by Step 3 and the calculation emitters."""

import math
import re

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from excel_to_act.references import a1_columns, traced_table_column
from excel_to_act.schemas.step3_ontology import ARITY, BINARY, UNARY, Operation
from excel_to_act.steps.step3.calculation import (
    CalculationBlocked, CellRange, ExcelError, UnparenthesizedPower, _parse_reference, _Parser, stale_operator_formula,
)

_INFIX = {symbol: op for op, symbol in BINARY.items()}
_PREFIX = {symbol: op for op, symbol in UNARY.items()}
CALLS = {op: "VLOOKUP" if op == "lookup" else op.upper()
         for op in ARITY if op not in {"discount", "area", "range"}}
_FUNCTIONS = {name: op for op, name in CALLS.items()}


ERROR_HANDLERS = frozenset({"IFERROR", "IFNA"})
LAZY_CALLS = ERROR_HANDLERS | {"IF"}
ARRAY_AGGREGATES = frozenset({"SUM", "SUMPRODUCT", "MIN", "MAX", "AVERAGE"})
SIGNED_UNARY = frozenset({UNARY["positive"], UNARY["negative"]})
ARITHMETIC_BINARY = frozenset(BINARY[op] for op in ("add", "subtract", "multiply", "divide"))
COMPARISONS = frozenset(BINARY[op] for op in ("eq", "ne", "lt", "le", "gt", "ge"))
FINITE_UNARY = frozenset(UNARY.values())
FINITE_BINARY = ARITHMETIC_BINARY | COMPARISONS | {BINARY["concat"]}
DATE_FUNCTIONS = frozenset({"YEAR", "DAY", "DATE"})
RUST_TEXT_FUNCTIONS = frozenset({"EXACT", "LEN", "LENB", "SEARCH", "SEARCHB", "UPPER", "LOWER"})
VERSIONED_TEXT_FUNCTIONS = frozenset({"LEN", "SEARCH", "FIND"})


def array_offset_error_handler(name, args):
    return name in ERROR_HANDLERS and len(args) == 2 and args[0][:2] == ("call", "OFFSET")


def valid_call_arguments(name, count):
    op = _FUNCTIONS[name]
    low, high = ARITY[op]
    return (low <= count <= high
            and (op != "countifs" or count % 2 == 0)
            and (op not in {"sumifs", "averageifs"} or count % 2 == 1))


def reference_sum(name, args):
    """The finite backends share the SUM(single reference) argument form."""
    if name == "SUM" and len(args) == 1 and args[0][0] == "reference":
        return args[0][1]
    return None


def reference_sumproduct(name, args):
    """Plan direct rectangles after structured table columns have been resolved.

    Single-cell errors (including blanks) precede errors in larger ranges.
    Both passes follow argument order. A mismatched shape has no reduction size.
    Otherwise multiply arguments at each position, then sum in worksheet row order.
    """
    if name == "SUMPRODUCT" and valid_call_arguments(name, len(args)) and all(arg[0] == "reference" for arg in args):
        refs = tuple(arg[1] for arg in args)
        shape = refs[0].shape
        return refs, math.prod(shape) if all(ref.shape == shape for ref in refs[1:]) else None
    return None


def sumproduct_rectangles(args, *, require_matching=True):
    if not valid_call_arguments("SUMPRODUCT", len(args)):
        raise ValueError("SUMPRODUCT requires one to 255 arguments")
    product = reference_sumproduct("SUMPRODUCT", args)
    if product is None or require_matching and product[1] is None:
        shape = "equally shaped " if require_matching else ""
        raise ValueError(f"SUMPRODUCT requires {shape}direct rectangles")
    return product


def finite_sumproduct(args):
    """Size for scalar operands and bounded rectangles, with mismatch reported by the reducer."""
    if not valid_call_arguments("SUMPRODUCT", len(args)):
        raise ValueError("SUMPRODUCT requires one to 255 arguments")
    shapes = []
    for arg in args:
        if arg[0] in {"array", "columns", "range"}:
            raise ValueError("SUMPRODUCT requires scalar values or bounded reference rectangles")
        shape = arg[1].shape if arg[0] == "reference" else (1, 1)
        if shape[0] >= 1_048_576:
            raise ValueError("SUMPRODUCT requires scalar values or bounded reference rectangles")
        shapes.append(shape)
    return math.prod(shapes[0]) if all(item == shapes[0] for item in shapes) else None


def finite_scalar_call(name, args):
    if name in RUST_TEXT_FUNCTIONS:
        return (valid_call_arguments(name, len(args))
                and all(arg[0] not in {"array", "columns"}
                        and (arg[0] != "reference" or arg[1].single) for arg in args))
    if name in DATE_FUNCTIONS or name == "COUNT":
        return valid_call_arguments(name, len(args))
    if name == "ROWS":
        return len(args) == 1 and args[0][0] in {"reference", "columns"}
    if name == "MATCH":
        return (len(args) == 3 and args[2][:2] == ("literal", 0) and type(args[2][1]) in (float, int)
                and args[1][0] == "reference" and args[1][1].max_row - args[1][1].min_row < 1_048_575
                and (args[1][1].min_row == args[1][1].max_row or args[1][1].min_col == args[1][1].max_col))
    return (name in {"MOD", "SUM"} or name in LAZY_CALLS) and valid_call_arguments(name, len(args))


def rust_geometry_form(node):
    if node[0] == "reference":
        return node[1].max_row - node[1].min_row < 1_048_575
    if node[0] == "range":
        return all(map(rust_geometry_form, node[1:]))
    return (node[:2] == ("call", "OFFSET") and valid_call_arguments("OFFSET", len(node[2]))
            and rust_geometry_form(node[2][0]))


def rust_range_call(name, args):
    if name == "OFFSET":
        return rust_geometry_form(("call", name, args))
    if name == "COUNTIF":
        return len(args) == 2 and args[0][0] in {"reference", "columns"}
    if name == "VLOOKUP":
        if len(args) not in (3, 4):
            return False
        table = args[1]
        if table[0] == "unary":
            while table[0] == "unary" and table[1] in FINITE_UNARY:
                table = table[2]
            return table[0] == "literal" and type(table[1]) in (int, float)
        return table[0] in {"array", "name", "literal"} or table[0] == "reference" and rust_geometry_form(table)
    if name == "INDEX":
        return len(args) in (2, 3) and args[0][0] == "array"
    if len(args) != 1:
        return False
    value = args[0]
    return (name == "SUM" and (value[:2] == ("binary", "*") or value[0] == "range"
                               or value[:2] == ("call", "OFFSET"))
            or name == "MAX" and value[0] == "reference" and rust_geometry_form(value))


def materializes_scalar_formula(node, scalar_name=None):
    kind = node[0]
    if node[:2] == ("unary", "+"):
        return materializes_scalar_formula(node[2], scalar_name)
    if kind == "reference":
        return node[1].single
    if kind == "name":
        return scalar_name is not None and scalar_name(node[1])
    if kind == "call":
        name = node[1].removeprefix("_XLFN.")
        return name == "IF" or (name in ERROR_HANDLERS and
                               any(materializes_scalar_formula(arg, scalar_name) for arg in node[2]))
    return False


def formula_program(expression: str, origin: str, *, projection: bool, table_columns=None, resolve_table=None) -> dict:
    sheet, local = origin.rsplit("!", 1)
    _, row = coordinate_from_string(local)

    def cell(target, text, single):
        col, number = coordinate_from_string(text)
        column_relative = not text.startswith("$")
        relative = not re.search(r"\$\d+$", text)
        if single and projection and relative and target.casefold() == sheet.casefold() and number == row - 1:
            return dict(op="previous", sheet=target, column=col, column_relative=column_relative)
        return dict(op="cell", sheet=target, column=col, column_relative=column_relative, relative=relative,
                    row=number - row if relative else number)

    def encode(node):
        kind, value, *rest = node
        if kind == "literal":
            if isinstance(value, ExcelError):
                return dict(op="error", value=value.code)
            return dict(op="literal", value=value)
        if kind == "array":
            return dict(op="array", rows=[[encode(item) for item in row] for row in value])
        if kind == "name":
            return dict(op="name", value=value)
        if kind == "columns":
            first, last = rest[0].upper().split(":")
            return dict(op="columns", sheet=value.sheet, first=first.lstrip("$"), last=last.lstrip("$"),
                        first_relative=not first.startswith("$"), last_relative=not last.startswith("$"))
        if kind == "reference":
            parts = rest[0].split(":")
            cells = [cell(value.sheet, text, len(parts) == 1) for text in parts]
            return cells[0] if len(parts) == 1 else dict(op="area", args=cells)
        if kind == "range":
            return dict(op="range", args=[encode(value), encode(rest[0])])
        if kind == "call":
            op = _FUNCTIONS.get(value.removeprefix("_XLFN."))
            if op is None or not ARITY[op][0] <= len(rest[0]) <= ARITY[op][1]:
                raise CalculationBlocked(f"unsupported function or arity: {value}/{len(rest[0])}")
            return dict(op=op, args=[encode(arg) for arg in rest[0]])
        if kind == "unary":
            return dict(op=_PREFIX[value], args=[encode(rest[0])])
        if kind == "binary":
            left, right = rest
            if isinstance(node, UnparenthesizedPower):
                return dict(op="power_chain", args=[encode(left), encode(right)])
            if (value == "/" and right[:2] == ("binary", "^")
                    and right[2][:2] == ("binary", "+") and right[2][2] == ("literal", 1.0)
                    and type(right[2][2][1]) is float):
                return dict(op="discount", args=[encode(left), encode(right[2][3]), encode(right[3])])
            return dict(op=_INFIX[value], args=[encode(left), encode(right)])
        raise CalculationBlocked(f"unsupported {kind}: {value}")

    if table_columns:
        def resolve_table(operand):
            return traced_table_column(table_columns, operand, sheet)

    return encode(_Parser(expression, sheet, keep_anchors=True, resolve_table=resolve_table).parse())


def stale_operator_ontology(ontology):
    return stale_operator_formula(ontology.get("operator_semantics_version"),
                                  ((formula.get("origin"), formula.get("expression"))
                                   for calc in ontology.get("calculations", {}).values()
                                   for formula in calc.get("formulas", ())))


def decision_sites(key, calculation):
    """Keep one site per distinct program and decision, independent of fill length."""
    versions = {}
    for formula in calculation.formulas:
        signature = formula.program.model_dump_json()
        prefix = versions.setdefault(signature, key if not versions else f"{key}@{formula.origin}")
        sites = []

        def visit(node):
            if node.op.upper() in LAZY_CALLS:
                sites.append(f"{prefix}:{len(sites) + 1}:{node.op}")
            for child in getattr(node, "args", ()):
                visit(child)

        visit(formula.program)
        yield formula, sites


def branch_catalog(model, exclusions=None, exception_tests=None):
    sites = {}
    tests = {} if exception_tests is None else exception_tests
    if not isinstance(tests, dict):
        raise ValueError("exception_tests must map each fallback arm to its injection test")
    for key, calc in model.calculations.items():
        for formula, labels in decision_sites(key, calc):
            for label in labels:
                sites.setdefault(label, {"object": key, "origin": formula.origin,
                                         "arms": ["true", "false"] if label.endswith(":if")
                                         else ["normal", "fallback"]})
                if f"{label}/fallback" in tests:
                    sites[label].setdefault("formula", formula.expression)
    allowed = {f"{site}/{arm}" for site, spec in sites.items() for arm in spec["arms"]}
    exclusions = {} if exclusions is None else exclusions
    if (not isinstance(exclusions, dict) or exclusions.keys() - allowed
            or any(not isinstance(x, str) or not x.strip() for x in exclusions.values())):
        raise ValueError("Each branch exclusion requires a known site/arm and a reason")
    if any(key.endswith("/fallback") for key in exclusions):
        raise ValueError("Error fallbacks require exception_tests or ordinary cases, not exclusions")
    for arm, spec in tests.items():
        if arm not in allowed or not arm.endswith("/fallback"):
            raise ValueError(f"Expected a known IFERROR or IFNA fallback: {arm}")
        site = arm.rsplit("/", 1)[0]
        if (not isinstance(spec, dict) or set(spec) != {"reason", "case_id", "forced_cell", "forced_value", "expected"}
                or not isinstance(spec["reason"], str) or not spec["reason"].strip()
                or spec["case_id"] not in model.case_ids):
            raise ValueError(f"Invalid exception test or unknown control case: {arm}")
        cell = spec["forced_cell"]
        ref = _parse_reference(cell, "") if isinstance(cell, str) else None
        if (not ref or not ref.sheet or not ref.single
                or ref.address.casefold() == sites[site]["origin"].casefold()):
            raise ValueError(f"Expected a separate injected cell for {arm}")
        codes = ("#N/A",) if site.endswith(":ifna") else (
            "#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!")
        if spec["forced_value"] not in [{"excel_error": code} for code in codes]:
            raise ValueError(f"Invalid injected Excel error for {arm}")
        expected = spec["expected"]
        if type(expected) not in (str, bool, int, float) or (type(expected) is float and not math.isfinite(expected)):
            raise ValueError(f"Expected a scalar fallback result for {arm}")
    return {"sites": sites, "exclusions": exclusions, **({"exception_tests": tests} if tests else {})}


def lower_program(program: Operation, row: int, sites=None, *, keep_anchors=False) -> tuple:
    """Build the emitter's typed expression without parsing the Excel annotation."""
    op = program.op
    if op == "unsupported":
        raise CalculationBlocked(program.value)
    if op in ("literal", "name"):
        return (op, program.value)
    if op == "array":
        return ("array", tuple(tuple(lower_program(item, row, keep_anchors=keep_anchors) for item in items) for items in program.rows))
    if op == "error":
        return ("literal", ExcelError(program.value))
    if op == "columns":
        columns = a1_columns(f"{program.first}:{program.last}", program.sheet)
        if columns is None:
            raise CalculationBlocked(f"invalid whole column at {program.sheet}!{program.first}:{program.last}")
        if keep_anchors:
            first = column_index_from_string(program.first)
            last = column_index_from_string(program.last)
            return ("columns", columns[0], ((None, (first, program.first_relative)),
                                            (None, (last, program.last_relative))))
        return ("columns", columns[0])
    if op in ("cell", "previous"):
        col = column_index_from_string(program.column)
        target = row - 1 if op == "previous" else program.row + (row if program.relative else 0)
        if not 1 <= target <= 1048576 or col > 16384:
            raise CalculationBlocked(f"invalid operator coordinate {program.sheet}!{program.column}{target}")
        reference = ("reference", CellRange(program.sheet, target, col, target, col))
        if keep_anchors:
            row_relative = op == "previous" or program.relative
            return (*reference, (((target, row_relative), (col, program.column_relative)),))
        return reference
    label = next(sites) if sites is not None and op.upper() in LAZY_CALLS else None
    args = [lower_program(arg, row, sites, keep_anchors=keep_anchors) for arg in program.args]
    if op == "area":
        start, end = (arg[1] for arg in args)
        if start.sheet.casefold() != end.sheet.casefold():
            raise CalculationBlocked("area endpoints must use the same sheet")
        reference = ("reference", CellRange(start.sheet, min(start.min_row, end.min_row), min(start.min_col, end.min_col),
                                           max(start.max_row, end.max_row), max(start.max_col, end.max_col)))
        if keep_anchors:
            return (*reference, args[0][2] + args[1][2])
        return reference
    if op == "range":
        return ("range", *args)
    if op == "discount":
        amount, rate, periods = args
        return ("binary", "/", amount, ("binary", "^", ("binary", "+", ("literal", 1.0), rate), periods))
    if op == "power_chain":
        return UnparenthesizedPower(("binary", "^", *args))
    if op in UNARY:
        return ("unary", UNARY[op], *args)
    if op in BINARY:
        return ("binary", BINARY[op], *args)
    return ("call", CALLS[op], args, label) if label else ("call", CALLS[op], args)
