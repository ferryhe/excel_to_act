"""Lossless vertical formula templates shared by Step 3 and the Python emitter."""

import re

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from excel_to_act.schemas.step3_ontology import ARITY, BINARY, UNARY, Operation
from excel_to_act.steps.step3.calculation import CalculationBlocked, CellRange, ExcelError, _Parser

_INFIX = {symbol: op for op, symbol in BINARY.items()}
_PREFIX = {symbol: op for op, symbol in UNARY.items()}
CALLS = {op: "VLOOKUP" if op == "lookup" else op.upper()
         for op in ARITY if op not in {"discount", "area", "range"}}
_FUNCTIONS = {name: op for op, name in CALLS.items()}


def formula_program(expression: str, origin: str, *, projection: bool) -> dict:
    sheet, local = origin.rsplit("!", 1)
    _, row = coordinate_from_string(local)

    def cell(target, text, single):
        col, number = coordinate_from_string(text)
        relative = not re.search(r"\$\d+$", text)
        if single and projection and relative and target.casefold() == sheet.casefold() and number == row - 1:
            return dict(op="previous", sheet=target, column=col)
        return dict(op="cell", sheet=target, column=col, relative=relative,
                    row=number - row if relative else number)

    def encode(node):
        kind, value, *rest = node
        if kind == "literal":
            if isinstance(value, ExcelError):
                return dict(op="error", value=value.code)
            return dict(op="literal", value=value)
        if kind == "name":
            return dict(op="name", value=value)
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
            if (value == "/" and right[:2] == ("binary", "^")
                    and right[2][:2] == ("binary", "+") and right[2][2] == ("literal", 1.0)
                    and type(right[2][2][1]) is float):
                return dict(op="discount", args=[encode(left), encode(right[2][3]), encode(right[3])])
            return dict(op=_INFIX[value], args=[encode(left), encode(right)])
        raise CalculationBlocked(f"unsupported {kind}: {value}")

    return encode(_Parser(expression, sheet, keep_anchors=True).parse())


def decision_sites(key, calculation):
    """Keep one site per distinct program and decision, independent of fill length."""
    versions = {}
    for formula in calculation.formulas:
        signature = formula.program.model_dump_json()
        prefix = versions.setdefault(signature, key if not versions else f"{key}@{formula.origin}")
        sites = []

        def visit(node):
            if node.op in ("if", "iferror", "ifna"):
                sites.append(f"{prefix}:{len(sites) + 1}:{node.op}")
            for child in getattr(node, "args", ()):
                visit(child)

        visit(formula.program)
        yield formula, sites


def branch_catalog(model, exclusions=None):
    sites = {}
    for key, calc in model.calculations.items():
        for formula, labels in decision_sites(key, calc):
            for label in labels:
                sites.setdefault(label, {"object": key, "origin": formula.origin,
                                         "arms": ["true", "false"] if label.endswith(":if")
                                         else ["normal", "fallback"]})
    allowed = {f"{site}/{arm}" for site, spec in sites.items() for arm in spec["arms"]}
    exclusions = {} if exclusions is None else exclusions
    if (not isinstance(exclusions, dict) or exclusions.keys() - allowed
            or any(not isinstance(x, str) or not x.strip() for x in exclusions.values())):
        raise ValueError("Each branch exclusion requires a known site/arm and a reason")
    return {"sites": sites, "exclusions": exclusions}


def lower_program(program: Operation, row: int, sites=None) -> tuple:
    """Build the emitter's typed expression without parsing the Excel annotation."""
    op = program.op
    if op == "unsupported":
        raise CalculationBlocked(program.value)
    if op in ("literal", "name"):
        return (op, program.value)
    if op == "error":
        return ("literal", ExcelError(program.value))
    if op in ("cell", "previous"):
        col = column_index_from_string(program.column)
        target = row - 1 if op == "previous" else program.row + (row if program.relative else 0)
        if not 1 <= target <= 1048576 or col > 16384:
            raise CalculationBlocked(f"invalid operator coordinate {program.sheet}!{program.column}{target}")
        return ("reference", CellRange(program.sheet, target, col, target, col))
    label = next(sites) if sites is not None and op in ("if", "iferror", "ifna") else None
    args = [lower_program(arg, row, sites) for arg in program.args]
    if op == "area":
        start, end = (arg[1] for arg in args)
        if start.sheet != end.sheet:
            raise CalculationBlocked("area endpoints must use the same sheet")
        return ("reference", CellRange(start.sheet, start.min_row, start.min_col, end.max_row, end.max_col))
    if op == "range":
        return ("range", *args)
    if op == "discount":
        amount, rate, periods = args
        return ("binary", "/", amount, ("binary", "^", ("binary", "+", ("literal", 1.0), rate), periods))
    if op in UNARY:
        return ("unary", UNARY[op], *args)
    if op in BINARY:
        return ("binary", BINARY[op], *args)
    return ("call", CALLS[op], args, label) if label else ("call", CALLS[op], args)
