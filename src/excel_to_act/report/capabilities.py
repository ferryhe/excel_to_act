"""Read-only capability screening of workbook formulas and their static precedents."""

from bisect import bisect_left, bisect_right
from collections import Counter, defaultdict, deque
from contextlib import closing
from functools import partial
from hashlib import file_digest
import math
from pathlib import Path
import re

from openpyxl.worksheet.formula import ArrayFormula

from excel_to_act.ingest.openpyxl_reader import WORKBOOK_READ_ERRORS
from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.references import (
    a1_columns, a1_reference, a1_rows, geometry_operands, static_name_definition,
    workbook_table_column, workbook_tables,
)
from excel_to_act.schemas.step3_ontology import TEXT_ARITY
from excel_to_act.steps.step3.calculation import CalculationBlocked, ExcelError, _Parser
from excel_to_act.steps.step3.operators import (
    DATE_FUNCTIONS, ERROR_HANDLERS, FINITE_BINARY, FINITE_UNARY, finite_scalar_call, materializes_scalar_formula,
    reference_sum, reference_sumproduct, rust_geometry_form, rust_range_call, valid_call_arguments,
)
from excel_to_act.steps.step3.workflow import _scc
from excel_to_act.steps.step4.exact_case_schedule import is_vector
from excel_to_act.steps.step4.gpu_program import _CUDA_ARITHMETIC, _CUDA_UNARY
from excel_to_act.steps.step4.modular_compiler import _CALLS, CONDITIONAL_AGGREGATES, criteria_range_operand
from excel_to_act.steps.step4.modular_runtime import (
    _CRITERION_ERRORS, _aggregate_text_number, _criterion_number, _excel_text, count_argument, if_condition, iso_date_serial,
)


_LIMITS = {
    "python_modular": "Requires a reviewed design, source bindings, a calculation schedule and approved cases.",
    "rust_generic": (
        "Formal trials require an approved finite case schedule and bound scalar outputs. "
        "Standalone replay also supports single-cell CSE results and mapped multi-cell array results. "
        "Supports typed scalars, concatenation, SUM of elementwise products or bounded dynamic windows, "
        "MAX of a bounded range, SUMPRODUCT of two direct rectangles, scalar INDEX of an array constant, "
        "numeric YEAR/DAY/DATE in the workbook's date system, and ROWS of direct ranges. "
        "COUNT and COUNTIF can read sparse worksheet columns. COUNT can also read a bound OFFSET window. "
        "COUNTIF supports typed criteria, numeric "
        "comparisons and plain ASCII text equality. OFFSET and dynamic range endpoints require bound worksheet coordinates. "
        "MATCH requires explicit mode 0 and a bounded row or column, with plain ASCII for text lookups. "
        "Date text, formatted computed text in COUNT, and text-to-number coercion in scalar arithmetic are outside this subset."
    ),
    "python_selector": "Requires a bounded integer selector used by the selected outputs, static numeric tables and finite numeric results.",
    "rust_selector": "Requires a bounded integer selector used by the selected outputs, static numeric tables and finite numeric results.",
    "cuda_device": "Requires FP64, one to eight scalar reads per formula, at least two approved cases with the same active coordinates, and an approved GPU partition. Recurrences must stay on CPU.",
    "cuda_hybrid_cpu": "Requires a finite numeric CPU partition inside the approved CUDA trial, common active coordinates and ordered reads across cases.",
    "ruby": "The project has no Ruby generator, runtime or reconciliation path.",
}
_PY, _RUST, _SELECT_PY, _SELECT_RS, _GPU, _HYBRID, _RUBY = _LIMITS
_BACKENDS = tuple(_LIMITS)[:-1]
_SELECTORS = (_SELECT_PY, _SELECT_RS)
_STATUSES = ("supported", "unverified", "unsupported")
_COMPARISONS = {"=", "<>", "<", ">", "<=", ">="}
_SCALAR_RUST = {"number", "logical", "text", "blank", "error"}
_NON_TEXT_CALLS = DATE_FUNCTIONS | {"COUNT", "COUNTIF", "MATCH", "MAX", "MOD", "ROWS", "SUM", "SUMPRODUCT"}
_NON_TEXT = object()
_UNKNOWN_VALUE = object()
_EXTERNAL = re.compile(r"^[^!]*\[[^\]]+\][^!]*!")
_PARSE_ERRORS = (CalculationBlocked, ValueError, IndexError, OverflowError, RecursionError)
_SPILL_SUFFIX = "[__excel_to_act_spill__]"
_SPILL = re.compile(r'''"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(?P<cell>(?<![\w.$])\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})\#(?![\w.])''', re.IGNORECASE)
_NEGATE_COMPARE = {"<": ">=", "<=": ">", ">": "<=", ">=": "<", "=": "<>", "<>": "="}
_SWAP_COMPARE = {"<": ">", "<=": ">=", ">": "<", ">=": "<=", "=": "=", "<>": "<>"}


def _rust_countif_criterion(criterion):
    prefix = next((op for op in ("<=", ">=", "<>", "<", ">", "=") if criterion.startswith(op)), "")
    operand = criterion[len(prefix):]
    if not operand or _criterion_number(operand) is not None or operand.upper() in ("TRUE", "FALSE", *_CRITERION_ERRORS):
        return "typed"
    if prefix in ("", "=", "<>") and operand.isascii() and not any(c in operand for c in "*?~"):
        return "text"
    return "unsupported"


def _key(ref):
    return ref.sheet.casefold(), ref.min_row, ref.min_col


def _shape(ref):
    return ref.max_row - ref.min_row + 1, ref.max_col - ref.min_col + 1


def _contains(area, row, column):
    return area.min_row <= row <= area.max_row and area.min_col <= column <= area.max_col


def _type(value):
    if value is None:
        return "blank"
    if type(value) is bool:
        return "logical"
    if type(value) in (int, float):
        return "number" if math.isfinite(value) else "nonfinite"
    if isinstance(value, ExcelError):
        return "error"
    return "text" if isinstance(value, str) else "unknown"


def _label(node):
    kind, value = node[:2]
    if kind == "call":
        return "function", value.removeprefix("_XLFN.")
    if kind in {"unary", "binary"}:
        return "operator", value
    if kind == "range":
        return "operator", ":"
    if kind == "array":
        return "array", "constant"
    if kind == "literal":
        return "literal", _type(value)
    return "reference", {"columns": "whole_columns", "name": "name"}.get(kind, "reference")


def _children(node):
    kind = node[0]
    if kind == "call":
        return node[2]
    if kind in {"binary", "unary"}:
        return node[2:]
    if kind == "range":
        return node[1:]
    if kind == "array":
        return tuple(item for row in node[1] for item in row)
    return ()


def _parse_fragments(formula, sheet, resolve_table):
    completed = {}

    class Fragments(_Parser):
        def _expression(self, minimum):
            node = super()._expression(minimum)
            completed[id(node)] = node
            return node

    parser = Fragments(formula, sheet, resolve_table=resolve_table)
    while parser.position < len(parser.tokens):
        start = parser.position
        try:
            parser._expression(0)
        except _PARSE_ERRORS:
            parser.position = max(start + 1, parser.position)
    nested = set()
    pending = [child for node in completed.values() for child in _children(node)]
    while pending:
        node = pending.pop()
        if id(node) not in nested:
            nested.add(id(node))
            pending.extend(_children(node))
    return (node for ident, node in completed.items() if ident not in nested)


def _aggregate_shape(node):
    kind, value = node[:2]
    if kind in {"reference", "columns"}:
        return _shape(value)
    if kind == "array":
        return len(value), len(value[0])
    return (1, 1) if kind == "literal" else None


def _if_results(args):
    test, yes, *fallback = args
    no = fallback[0] if fallback else ("literal", False)
    if test[0] == "literal":
        selected = if_condition(test[1], error_type=ExcelError)
        if isinstance(selected, ExcelError):
            return (("literal", selected),)
        return (yes if selected else no,)
    return yes, no


def _plain_decimal_text(text):
    try:
        _aggregate_text_number(text)
    except ValueError:
        return False
    return "," not in text


def _catches_error(handler, value):
    return isinstance(value, ExcelError) and (handler == "IFERROR" or value.code == "#N/A")


class _Scan:
    def __init__(self, book, selector, bounds):
        self.book = book
        self.sheets = {ws.title.casefold(): ws for ws in book.worksheets}
        self.resolve_table = partial(workbook_table_column, tables=workbook_tables(book))
        self.selector = selector
        self.selector_domain = (*bounds, True) if bounds is not None else None
        self.coverage = Counter(workbooks=1, sheets=len(self.sheets), formula_cells=0, parsed_formula_cells=0,
                                unparsed_formula_cells=0, expressions=0, recovered_expressions=0,
                                array_anchors=0, array_followers=0)
        self.operations = {}
        self.gaps = {}
        self.results = {}
        self.selector_risks = {}
        self.precedents = {}
        self.arrays = defaultdict(dict)
        self.columns = defaultdict(lambda: defaultdict(list))
        self.range_facts = {}
        self.operand_facts = {}
        self.arithmetic_checked = set()
        for sheet, ws in self.sheets.items():
            for (row, col), cell in ws._cells.items():
                if cell.value is not None:
                    self.columns[sheet][col].append(row)
                if isinstance(cell.value, ArrayFormula):
                    self.coverage["array_anchors"] += 1
                    area = a1_reference(cell.value.ref or "", ws.title)
                    if area and _contains(area[0], row, col):
                        self.arrays[sheet][(row, col)] = area[0]
                        height, width = _shape(area[0])
                        self.coverage["array_followers"] += height * width - 1
            for rows in self.columns[sheet].values():
                rows.sort()

    def cell_type(self, key):
        cell = self.sheets[key[0]]._cells.get(key[1:])
        if self.array_owner(key) is not None or cell is not None and cell.data_type == "f":
            return "formula"
        return "error" if cell is not None and cell.data_type == "e" else _type(cell.value if cell else None)

    def static_cell_operand(self, key):
        sheet = self.sheets.get(key[0])
        if sheet is None:
            return _UNKNOWN_VALUE
        cell = sheet._cells.get(key[1:])
        if cell is None:
            return None
        if cell.data_type == "e":
            return ExcelError(cell.value)
        if cell.data_type != "f":
            return cell.value if _type(cell.value) in _SCALAR_RUST else _UNKNOWN_VALUE
        if key not in self.operand_facts:
            self.operand_facts[key] = (None, _UNKNOWN_VALUE)  # A reference may lead back to this formula.
            if isinstance(cell.value, str):
                try:
                    tree = _Parser(cell.value, sheet.title, resolve_table=self.resolve_table).parse()
                    operand = self.static_operand(tree)
                    if operand is None and materializes_scalar_formula(tree, lambda _: True):
                        operand = 0
                except _PARSE_ERRORS:
                    pass
                else:
                    self.operand_facts[key] = tree, operand
        return self.operand_facts[key][1]

    def static_operand(self, node):
        # Screen text coercion without evaluating workbook arithmetic.
        kind, value = node[:2]
        if kind == "literal":
            return value
        if kind == "reference" and value.single:
            return self.static_cell_operand(_key(value))
        if kind == "unary" or kind == "binary" and value != "&":
            return _NON_TEXT
        if kind == "binary":
            left, right = map(self.static_operand, node[2:])
            for item in (left, right):
                if isinstance(item, ExcelError):
                    return item
                if item in (_UNKNOWN_VALUE, _NON_TEXT):
                    return _UNKNOWN_VALUE
            return _excel_text(left) + _excel_text(right)
        if kind != "call":
            return _UNKNOWN_VALUE
        op, args = value.removeprefix("_XLFN."), node[2]
        if op in _NON_TEXT_CALLS:
            return _NON_TEXT
        if op == "IF" and len(args) in (2, 3):
            choices = tuple(map(self.static_operand, _if_results(args)))
        elif op in ERROR_HANDLERS and len(args) == 2:
            first = self.static_operand(args[0])
            if first in (_UNKNOWN_VALUE, _NON_TEXT):
                choices = (first, self.static_operand(args[1]))
            elif _catches_error(op, first):
                return self.static_operand(args[1])
            else:
                return first
        else:
            return _UNKNOWN_VALUE
        if all(type(item) is type(choices[0]) and item == choices[0] for item in choices):
            return choices[0]
        if all(not isinstance(item, str) and item is not _UNKNOWN_VALUE for item in choices):
            return _NON_TEXT
        return _UNKNOWN_VALUE

    def count_text_status(self, node):
        if node[0] in {"literal", "reference", "columns"}:
            return 0
        if node[:2] == ("call", "IF") and len(node[2]) in (2, 3):
            return max(map(self.count_text_status, _if_results(node[2])))
        operand = self.static_operand(node)
        if operand is _UNKNOWN_VALUE:
            return 1
        return 2 if (isinstance(operand, str) and count_argument(operand, epoch=self.book.epoch)
                     and not _plain_decimal_text(operand)) else 0

    def arithmetic_text_limits(self, arguments=(), range_arguments=()):
        pending = [iter((node, False) for node in arguments), iter((node, True) for node in range_arguments)]
        limited = set()
        sources = set()

        def source_programs(cells):
            for key in cells:
                if key in sources or key in self.arithmetic_checked:
                    continue
                if key not in self.operand_facts:
                    sheet = self.sheets.get(key[0])
                    cell = sheet._cells.get(key[1:]) if sheet is not None else None
                    if cell is None or cell.data_type != "f":
                        continue
                    self.static_cell_operand(key)
                tree, _ = self.operand_facts[key]
                if tree is not None:
                    sources.add(key)
                    yield tree, False

        while pending and len(limited) < 2:
            item = next(pending[-1], None)
            if item is None:
                pending.pop()
                continue
            node, reads_range = item
            kind, op = node[:2]
            if kind in {"reference", "columns"}:
                if op.single:
                    pending.append(source_programs((_key(op),)))
                elif reads_range:
                    pending.append(source_programs(self.populated(op)))
                continue
            if kind == "call":
                op = op.removeprefix("_XLFN.")
                if op == "IF" and len(node[2]) in (2, 3):
                    arms = [(branch, reads_range) for branch in _if_results(node[2])]
                    pending.append(iter([(node[2][0], False), *arms]))
                elif op in ERROR_HANDLERS and len(node[2]) == 2:
                    first, fallback = node[2]
                    value = self.static_operand(first)
                    may_fall_back = value in (_UNKNOWN_VALUE, _NON_TEXT) or _catches_error(op, value)
                    selected = (first, fallback) if may_fall_back else (first,)
                    pending.append(iter((child, False) for child in selected))
                continue
            if kind not in {"binary", "unary"}:
                continue
            children = node[2:]
            pending.append(iter((child, False) for child in children))
            if op not in {"+", "-", "*", "/", "^", "%"}:
                continue
            for value in map(self.static_operand, children):
                if not isinstance(value, str):
                    continue
                if _plain_decimal_text(value):
                    limited.update((_PY, _RUST))
                elif iso_date_serial(value, self.book.epoch) != value:
                    limited.add(_RUST)
                    if kind != "binary" or op not in {"+", "-"}:
                        limited.add(_PY)
        if not limited:
            self.arithmetic_checked.update(sources)
        return tuple(backend for backend in (_PY, _RUST) if backend in limited)

    def array_owner(self, key):
        sheet, row, col = key
        return next(((sheet, *anchor) for anchor, area in self.arrays[sheet].items()
                     if _contains(area, row, col)), None)

    def populated(self, area):
        sheet = area.sheet.casefold()
        for col, rows in self.columns[sheet].items():
            if area.min_col <= col <= area.max_col:
                for row in rows[bisect_left(rows, area.min_row):bisect_right(rows, area.max_row)]:
                    yield sheet, row, col

    def ascii_text_range_status(self, area):
        unknown = False
        for key in self.populated(area):
            item = self.static_cell_operand(key)
            if isinstance(item, str) and not item.isascii():
                return 2
            unknown |= item is _UNKNOWN_VALUE
        return int(unknown)

    def range_types(self, area):
        if area not in self.range_facts:
            cells = list(self.populated(area))
            types = {self.cell_type(cell) for cell in cells}
            if len(cells) != math.prod(_shape(area)):
                types.add("blank")
            self.range_facts[area] = types, self.selector in cells
        return self.range_facts[area]

    def is_selector(self, node):
        return node[0] == "reference" and node[1].single and _key(node[1]) == self.selector

    def branch_domain(self, test, yes, domain):
        # shortcut: direct selector comparisons only, extend when another guard form needs a static proof.
        if domain is None:
            return None
        low, high, certain = domain
        if low > high:
            return domain
        if test[0] == "literal" and _type(test[1]) == "number":
            return domain if bool(test[1]) == yes else (1, 0, certain)
        if test[0] != "binary" or test[1] not in _COMPARISONS:
            return low, high, False
        op, first, second = test[1:]
        if second[0] != "literal" and first[0] == "literal":
            op, first, second = _SWAP_COMPARE[op], second, first
        if not self.is_selector(first) or second[0] != "literal" or _type(second[1]) != "number":
            return low, high, False
        if not yes:
            op = _NEGATE_COMPARE[op]
        limit = second[1]
        if op in {"<", "<="}:
            high = min(high, math.ceil(limit) - 1 if op == "<" else math.floor(limit))
        elif op in {">", ">="}:
            low = max(low, math.floor(limit) + 1 if op == ">" else math.ceil(limit))
        elif op == "=":
            low, high = max(low, math.ceil(limit)), min(high, math.floor(limit))
        elif low == limit:
            low += 1
        elif high == limit:
            high -= 1
        elif low < limit < high and float(limit).is_integer():
            certain = False
        return low, high, certain

    def index_status(self, index, size, domain):
        if domain is not None and domain[0] > domain[1]:
            return 0
        if self.is_selector(index) and domain is not None:
            low, high, certain = domain
        elif index[0] == "literal" and _type(index[1]) == "number":
            low = high = index[1]
            certain = domain is None or domain[2]
        else:
            return 1
        return 0 if 1 <= low <= high < size + 1 else 2 if certain else 1

    def fixed_number(self, node):
        kind, value = node[:2]
        if kind == "reference" and value.single and self.selector is not None and not self.is_selector(node):
            address = _key(value)
            if address[0] not in self.sheets or self.cell_type(address) != "number":
                return None
            value = self.sheets[address[0]]._cells[address[1:]].value
        elif kind != "literal":
            return None
        return float(value) if _type(value) == "number" else None

    def divisor_status(self, node, domain, guarded):
        if domain is not None and domain[0] > domain[1]:
            return 0
        while node[0] == "unary" and node[1] in {"+", "-"}:
            node = node[2]
        if self.is_selector(node):
            return 0
        value = self.fixed_number(node)
        if value is None:
            return 0 if node[0] == "literal" else 1
        if value != 0:
            return 0
        certain = domain[2] if domain is not None else not guarded
        return 2 if certain else 1

    def power_span(self, node, domain, *, shift=True):
        # shortcut: scalar operands and one constant shift, extend when another power form needs a static proof.
        sign = 1
        while node[0] == "unary" and node[1] in {"+", "-"}:
            if node[1] == "-":
                sign = -sign
            node = node[2]
        if self.is_selector(node) and domain is not None:
            low, high, integer = float(domain[0]), float(domain[1]), True
        elif (value := self.fixed_number(node)) is not None:
            low, high, integer = value, value, value.is_integer()
        elif shift and node[0] == "binary" and node[1] in {"+", "-"}:
            left = self.power_span(node[2], domain, shift=False)
            right = self.power_span(node[3], domain, shift=False)
            if left is None or right is None or left[0] != left[1] and right[0] != right[1]:
                return None
            if node[1] == "+":
                low, high = left[0] + right[0], left[1] + right[1]
            else:
                low, high = left[0] - right[1], left[1] - right[0]
            integer = left[2] and right[2]
        else:
            return None
        if not math.isfinite(low) or not math.isfinite(high):
            return None
        return (low, high, integer) if sign > 0 else (-high, -low, integer)

    def power_status(self, base, exponent, domain, guarded):
        if domain is not None and domain[0] > domain[1]:
            return 0
        base = self.power_span(base, domain)
        exponent = self.power_span(exponent, domain)
        if base is None or exponent is None:
            return 1
        low, high, _ = base
        first, last, integer = exponent
        certain = domain[2] if domain is not None else not guarded
        if low < 0 and not integer:
            return 2 if certain and first == last else 1
        if first < 0 and low < 0 < high:
            return 1
        try:
            # On a constant-sign base, the extrema of absolute power lie at the range endpoints.
            for value in (low, high):
                for power in (first, last):
                    math.pow(abs(value), power)
        except (OverflowError, ValueError):
            return 2 if certain and (low == high or first == last) else 1
        return 0

    @staticmethod
    def record(index, key, address):
        row = index.setdefault(key, {"count": 0, "examples": []})
        row["count"] += 1
        if len(row["examples"]) < 5 and address not in row["examples"]:
            row["examples"].append(address)

    def scan_cell(self, cell):
        sheet = cell.parent.title
        key = sheet.casefold(), cell.row, cell.column
        address = f"{sheet}!{cell.coordinate}"
        values = [0] * len(_BACKENDS)
        precedents = {}
        gpu_reads = set()
        pending = []
        expression_count = "expressions"
        repaired_spill = False
        selector_risk = 0

        def gap(backends, code, op, reason, status=2, *, structural=True):
            for backend in backends:
                self.record(self.gaps, (backend, code, op, reason, _STATUSES[status]), address)
                if structural:
                    for i in range(len(values)) if backend == "all" else (_BACKENDS.index(backend),):
                        values[i] = max(values[i], status)

        def check_divisor(op, node, domain, guarded):
            nonlocal selector_risk
            status = self.divisor_status(node, domain, guarded)
            if status == 2:
                gap(_SELECTORS, "zero_divisor", op, "A reachable fixed zero divisor prevents numeric selector execution.",
                    structural=False)
            elif status == 1:
                gap(_SELECTORS, "divisor_unverified", op, "Verify that the divisor is nonzero whenever this expression runs.",
                    1, structural=False)
            selector_risk = max(selector_risk, status)

        def visit(node, parent, index, accepts_range, geometry, domain, guarded):
            nonlocal selector_risk
            kind, value = node[:2]
            group, op = _label(node)
            spill = repaired_spill and kind == "unsupported_reference" and value.endswith(_SPILL_SUFFIX)
            if spill:
                group, op = "array", "spill_reference"
            self.coverage[expression_count] += 1
            self.record(self.operations, (group, op), address)
            if kind == "call":
                args = node[2]
                entry = _CALLS.get(op)
                if entry is None:
                    gap((_PY,), "unsupported_operation", op, "No modular Python implementation.")
                elif not valid_call_arguments(op, len(args)):
                    gap((_PY,), "unsupported_arguments", op, "Argument count is outside the modular Python contract.")
                if op.lower() in TEXT_ARITY and not op.endswith("B") and self.book.text_compatibility_version not in (1, 2):
                    gap((_PY,), "unknown_text_version", op, "Workbook text compatibility version is unsupported.", 1)
                if op in {"INDIRECT", "OFFSET"}:
                    gap((_PY,), "dynamic_reference", op, "Reference selection requires bound inputs, coordinates and case evidence.", 1)
                product = reference_sumproduct(op, args)
                if op == "SUMPRODUCT" and product is None:
                    shapes = [s for arg in args if (s := _aggregate_shape(arg)) is not None]
                    if len(set(shapes)) > 1:
                        gap((_PY,), "unsupported_shape", op, "SUMPRODUCT requires equally shaped arrays.")

                sum_reference = reference_sum(op, args)
                if sum_reference is not None and not is_vector(sum_reference):
                    gap((_RUST, _HYBRID), "unsupported_shape", op, "This SUM implementation requires one row or one column.")
                finite = finite_scalar_call(op, args)
                rust_range = rust_range_call(op, args)
                if product is None and not finite and not rust_range:
                    reason = {
                        "MATCH": "Rust MATCH requires literal mode 0 and a direct bounded row or column.",
                        "ROWS": "Rust ROWS requires a direct worksheet range.",
                    }.get(op, "This function or argument form is outside the generic Rust subset.")
                    gap((_RUST,), "unsupported_operation", op, reason)
                if op == "OFFSET" and rust_range:
                    gap((_RUST,), "dynamic_reference", op, "Verify the selected coordinates in the frozen case.", 1)
                if op == "COUNTIF" and rust_range:
                    criterion = self.static_operand(args[1])
                    if criterion is _UNKNOWN_VALUE:
                        gap((_RUST,), "criteria_unverified", op, "Verify the computed COUNTIF criterion in the frozen case.", 1)
                    elif isinstance(criterion, str):
                        mode = _rust_countif_criterion(criterion)
                        if mode == "unsupported":
                            gap((_RUST,), "unsupported_context", op,
                                "Rust COUNTIF requires plain ASCII text equality or a supported typed comparison.")
                        elif mode == "text":
                            text_status = self.ascii_text_range_status(args[0][1])
                            if text_status == 2:
                                gap((_RUST,), "unsupported_context", op,
                                    "Rust COUNTIF text criteria require plain ASCII text in the worksheet range.")
                            elif text_status == 1:
                                gap((_RUST,), "text_operand_unverified", op,
                                    "Verify that computed values in the COUNTIF range fit Rust's plain ASCII text rules.", 1)
                if op == "MATCH" and finite:
                    needle = self.static_operand(args[0])
                    text_status = int(needle is _UNKNOWN_VALUE)
                    if isinstance(needle, str):
                        if not needle.isascii() or any(mark in needle for mark in "*?~"):
                            text_status = 2
                        else:
                            text_status = self.ascii_text_range_status(args[1][1])
                    if text_status == 2:
                        gap((_RUST,), "unsupported_context", op,
                            "Rust exact MATCH supports plain ASCII text. Unicode and wildcard matching are limited to Python.")
                    elif text_status == 1:
                        gap((_RUST,), "text_operand_unverified", op,
                            "Verify the computed lookup value and range fit Rust's plain ASCII text rules.", 1)
                if op in DATE_FUNCTIONS and finite:
                    operands = tuple(map(self.static_operand, args))
                    if any(isinstance(item, str) and ("," in item or iso_date_serial(item, self.book.epoch) != item)
                           for item in operands):
                        gap((_RUST,), "unsupported_context", op,
                            "Rust date functions support numeric inputs and plain decimal text. Formatted date text requires Python.")
                    elif _UNKNOWN_VALUE in operands:
                        gap((_RUST,), "text_operand_unverified", op,
                            "Verify the computed date argument fits Rust's numeric and plain decimal input rules.", 1)
                if op == "COUNT" and finite:
                    text_status = max(map(self.count_text_status, args))
                    if text_status == 2:
                        gap((_RUST,), "unsupported_context", op, "Rust COUNT only coerces plain decimal text from a computed value.")
                    elif text_status == 1:
                        gap((_RUST,), "text_operand_unverified", op,
                            "Verify the computed COUNT argument fits Rust's plain decimal text rules.", 1)
                if finite and (op in DATE_FUNCTIONS or op in {"COUNT", "MATCH"}):
                    if op == "COUNT":
                        limited = self.arithmetic_text_limits(range_arguments=args)
                    elif op == "MATCH":
                        lookup = () if isinstance(needle, ExcelError) else args[1:2]
                        limited = self.arithmetic_text_limits(args[:1], lookup)
                    else:
                        limited = self.arithmetic_text_limits(args)
                    if limited:
                        gap(limited, "arithmetic_text_coercion", op,
                            "This argument depends on text-to-number coercion in scalar arithmetic.")
                gap((_GPU,), "unsupported_operation", op, "Device kernels lower scalar arithmetic without function calls.")
                if sum_reference is None:
                    gap((_HYBRID,), "unsupported_operation", op, "Hybrid CPU supports arithmetic and SUM of one reference.")

                range_call = (op, len(args)) in {("SUM", 1), ("SUMPRODUCT", 2)}
                index_call = op == "INDEX" and len(args) in (2, 3)
                ref_args = args[:1] if index_call else args
                range_form = (range_call or index_call) and all(arg[0] == "reference" for arg in ref_args)
                round_form = (op == "ROUND" and len(args) == 2 and args[1][0] == "literal"
                              and _type(args[1][1]) == "number" and float(args[1][1]).is_integer())
                if not (value == op and (range_form or round_form or op == "IF" and len(args) == 3
                                         or op in {"MIN", "MAX", "MOD"} and len(args) == 2)):
                    gap(_SELECTORS, "unsupported_operation", op, "Outside the numeric selector emitter's function and argument forms.")
                if round_form and not -(2**31) <= args[1][1] < 2**31:
                    gap((_SELECT_RS,), "unsupported_arguments", op, "Rust selector ROUND requires a 32-bit integer place count.")
                if value == "MOD" and len(args) == 2:
                    check_divisor(op, args[1], domain, guarded)
                if range_form and op == "SUMPRODUCT" and len({_shape(arg[1]) for arg in args}) != 1:
                    gap(_SELECTORS, "unsupported_shape", op, "Numeric selector SUMPRODUCT requires matching reference rectangles.")
                if range_form and index_call:
                    area = args[0][1]
                    height, width = _shape(area)
                    if len(args) == 2 and width != 1:
                        gap(_SELECTORS, "unsupported_shape", op, "Two-argument INDEX requires one column.")
                    if area.sheet.casefold() in self.sheets:
                        types, contains_selector = self.range_types(area)
                        if types != {"number"} or contains_selector:
                            gap(_SELECTORS, "unsupported_context", op, "INDEX requires a complete static numeric table outside the selector.")
                    status = max(self.index_status(arg, size, domain) for arg, size in zip(args[1:], (height, width)))
                    if status == 2:
                        gap(_SELECTORS, "index_out_of_bounds", op, "A reachable selector input in this formula indexes outside the static table.",
                            structural=False)
                    elif status == 1:
                        gap(_SELECTORS, "index_bounds_unverified", op, "Verify INDEX positions and their guards for the requested selector range.",
                            1, structural=False)
                    selector_risk = max(selector_risk, status)

                for i, arg in reversed(list(enumerate(args))):
                    allow = ()
                    if sum_reference is not None:
                        allow = (_RUST, _HYBRID)
                    elif product or finite and (op in {"ROWS", "COUNT"} or op == "MATCH" and i == 1
                                                or op == "IF" and i > 0 and _RUST in accepts_range):
                        allow = (_RUST,)
                    elif rust_range and i == 0:
                        allow = (_RUST,)
                    if finite and (op == "COUNT" or op == "IF" and i > 0 and _PY in accepts_range):
                        allow += (_PY,)
                    if range_form and (range_call or i == 0):
                        allow += _SELECTORS
                    use_geometry = op in {"ROW", "ROWS"} or geometry and op == "IF" and i > 0
                    use_geometry |= op == "OFFSET" and i == 0 and rust_range
                    arm = op == "IF" and i in (1, 2)
                    active = self.branch_domain(args[0], i == 1, domain) if arm else domain
                    pending.append((arg, op, i, allow, use_geometry, active, guarded or arm))
                return

            if kind in {"binary", "unary"}:
                if kind == "unary":
                    children = node[2:]
                    rust_ops, numeric_ops = FINITE_UNARY, {"+", "-"}
                else:
                    children = node[2:]
                    rust_ops = FINITE_BINARY
                    numeric_ops = {"+", "-", "*", "/", "^"} | _COMPARISONS
                if op not in rust_ops:
                    gap((_RUST,), "unsupported_operation", op, "Operator is outside the generic Rust scalar subset.")
                if op not in numeric_ops:
                    gap(_SELECTORS, "unsupported_operation", op, "Operator is outside the numeric selector subset.")
                if op == "/":
                    check_divisor(op, children[1], domain, guarded)
                elif op == "^":
                    status = self.power_status(*children, domain, guarded)
                    if status == 2:
                        gap(_SELECTORS, "power_domain", op, "A reachable power cannot produce a finite real selector result.",
                            structural=False)
                    elif status == 1:
                        gap(_SELECTORS, "power_domain_unverified", op, "Verify that the power is finite and real for the requested selector range.",
                            1, structural=False)
                    selector_risk = max(selector_risk, status)
                if op in _COMPARISONS and (parent, index) != ("IF", 0):
                    gap(_SELECTORS, "unsupported_context", op, "Numeric selector comparisons are supported only directly in an IF condition.")
                if op not in (_CUDA_UNARY if kind == "unary" else _CUDA_ARITHMETIC):
                    gap((_GPU, _HYBRID), "unsupported_operation", op, "CUDA arithmetic supports unary +/− and binary +, − and ×.")
                matrix_math = (_RUST in accepts_range and parent in {"SUM", "matrix_arithmetic"}
                               and kind == "binary" and op in {"+", "-", "*", "/"})
                allow = (_RUST,) if matrix_math else ()
                context = "matrix_arithmetic" if matrix_math else ""
                pending.extend((child, context, -1, allow, False, domain, guarded) for child in reversed(children))
            elif kind in {"range", "array"}:
                gap((*_SELECTORS, _GPU, _HYBRID), "unsupported_shape", op,
                    "This path does not lower dynamic ranges or matrix constants.")
                dynamic = kind == "range" and rust_geometry_form(node)
                if dynamic:
                    gap((_RUST,), "dynamic_reference", op, "Verify the range endpoints and coordinates in the frozen case.", 1)
                elif kind == "range" or _RUST not in accepts_range:
                    gap((_RUST,), "unsupported_shape", op, "Rust requires bound range endpoints or an array-consuming operand.")
                allow = (_RUST,) if dynamic else ()
                pending.extend((child, "", -1, allow, dynamic, domain, guarded) for child in reversed(_children(node)))
            elif kind == "unsupported_reference":
                if spill:
                    gap(("all",), "spill_reference", op, "The dynamic spill extent and its values are unverified.", 1)
                else:
                    code = "external_reference" if _EXTERNAL.search(value) else "unresolved_reference"
                    gap(("all",), code, op, "The workbook does not supply a supported local reference binding.", 1)
            elif kind == "name":
                if parent == "COUNT" or parent == "IF" and _RUST in accepts_range:
                    gap((_RUST,), "unsupported_context", "COUNT", "Rust COUNT requires directly bound references or scalar value arguments.")
                definition, _ = static_name_definition(self.book, sheet, value)
                area = a1_reference(definition.attr_text or "", sheet) if definition else None
                if area and area[0].sheet.casefold() in self.sheets:
                    if not geometry:
                        precedents[area[0]] = precedents.get(area[0], False) or not guarded
                    if area[0].single:
                        self.check_type(self.cell_type(_key(area[0])), "name", gap, (_RUST,))
                    else:
                        gap((_RUST,), "unsupported_shape", "name", "Generic Rust requires a scalar name binding.")
                elif not definition:
                    gap(("all",), "missing_input", "name", "The defined name is unavailable in this workbook.", 1)
                else:
                    gap((_PY, _RUST), "unresolved_name", "name", "The name requires a reviewed source or case binding.", 1)
                gap((*_SELECTORS, _GPU, _HYBRID), "unsupported_operation", "name", "This path does not lower named operands.")
            elif kind in {"reference", "columns"}:
                if parent == "matrix_arithmetic" and not rust_geometry_form(node):
                    accepts_range = tuple(backend for backend in accepts_range if backend != _RUST)
                ref = _key(value)
                if ref[0] not in self.sheets:
                    gap(("all",), "missing_input", "reference", "The referenced worksheet is unavailable.", 1)
                    return
                if not geometry:
                    precedents[value] = precedents.get(value, False) or not guarded
                if value.single:
                    gpu_reads.add(ref)
                    self.check_type(self.cell_type(ref), op, gap)
                else:
                    if kind == "columns" and not (geometry or _PY in accepts_range
                                                  or parent in CONDITIONAL_AGGREGATES and criteria_range_operand(parent, index)):
                        gap((_PY,), "unsupported_context", op, "Whole columns require a supported worksheet criteria or geometry context.")
                    for backend in (item for item in _BACKENDS[1:] if item not in accepts_range):
                        gap((backend,), "unsupported_shape", op, "A non-scalar reference needs a supported range-consuming argument.")
                    if accepts_range and not geometry:
                        types, _ = self.range_types(value)
                        for item in sorted(types - {"formula", "number"}):
                            self.check_type(item, op, gap, accepts_range)
            elif kind == "literal":
                if isinstance(value, ExcelError) and value.code == "#REF!":
                    gap(("all",), "unresolved_reference", "reference", "Excel recorded a missing reference as #REF!.", 1)
                self.check_type(_type(value), op, gap)

        value = cell.value
        formula = value.text if isinstance(value, ArrayFormula) else value
        self.coverage["formula_cells"] += 1
        single_cell_cse = False
        if isinstance(value, ArrayFormula):
            self.record(self.operations, ("array", "anchor"), address)
            gap((*_SELECTORS, _GPU, _HYBRID), "unsupported_shape", "array_formula", "This path does not publish array anchors and follower cells.")
            extent = self.arrays[key[0]].get((cell.row, cell.column))
            single_cell_cse = extent is not None and extent.single
            if single_cell_cse:
                gap((_RUST,), "unsupported_shape", "array_formula",
                    "Formal Rust trials cannot bind the required logical array axes for single-cell CSE targets. "
                    "Standalone replay can evaluate the array and publish its top-left value.")
            else:
                gap((_RUST,), "unsupported_shape", "array_formula",
                    "Formal Rust trials reject multi-cell array bindings. Standalone replay can publish mapped array members.")
            if extent is None:
                gap(("all",), "unknown_array_extent", "array_formula", "Array formula has no valid follower extent.", 1)
        parser = None
        try:
            if not isinstance(formula, str) or not formula.startswith("="):
                raise CalculationBlocked("formula text unavailable")
            parser = _Parser(formula, sheet, resolve_table=self.resolve_table)
            tree = parser.parse()
        except _PARSE_ERRORS:
            self.coverage["unparsed_formula_cells"] += 1
            gap(("all",), "parse_error", "formula", "The project parser could not recover the complete formula tree.", 1)
            if parser is None and isinstance(formula, str) and "#" in formula:
                # Replace only spill operands so the existing tokenizer can recover sibling branches.
                masked = _SPILL.sub(lambda m: m["cell"] + _SPILL_SUFFIX if m["cell"] else m[0], formula)
                if masked != formula:
                    try:
                        parser = _Parser(masked, sheet, resolve_table=self.resolve_table)
                    except _PARSE_ERRORS:
                        pass
                    else:
                        formula, repaired_spill = masked, True
            if parser is not None:
                expression_count = "recovered_expressions"
                fragments = _parse_fragments(formula, sheet, self.resolve_table)
                pending.extend((node, "", -1, (), False, self.selector_domain, False) for node in reversed(list(fragments)))
                for token in parser.tokens:
                    if token.type == "FUNC" and token.subtype == "OPEN":
                        self.record(self.operations, ("token_function", token.value[:-1].upper()), address)
                    elif token.type.startswith("OPERATOR-"):
                        self.record(self.operations, ("token_operator", token.value), address)
        else:
            self.coverage["parsed_formula_cells"] += 1
            range_consumers = (_RUST,) if single_cell_cse and tree[0] == "reference" and rust_geometry_form(tree) else ()
            pending.append((tree, "", -1, range_consumers, False, self.selector_domain, False))
        while pending:
            visit(*pending.pop())
        if expression_count == "expressions" and parser is not None and parser.tokens:
            if values[_BACKENDS.index(_GPU)] != 2 and not 1 <= len(gpu_reads) <= 8:
                gap((_GPU,), "unsupported_context", "formula", "Device lowering requires one to eight distinct scalar read coordinates.")
        if parser is not None:
            for i, token in enumerate(parser.tokens):
                if token.type != "OPERAND" or token.subtype != "RANGE":
                    continue
                raw = token.value
                if "[" in raw and not _EXTERNAL.search(raw) and not (repaired_spill and raw.endswith(_SPILL_SUFFIX)):
                    self.record(self.operations, ("table", "structured_reference"), address)
                    gap(_SELECTORS, "unsupported_context", "structured_reference", "The numeric selector parser has no table resolver.")
                elif ":" in raw:
                    area = a1_reference(raw, sheet) or a1_columns(raw, sheet)
                    if (area is not None and ":" in area[1]
                            or a1_rows(raw, sheet) and i in geometry_operands(None, parser.tokens)):
                        self.record(self.operations, ("operator", ":"), address)
        self.results[key] = tuple(values)
        self.precedents[key] = precedents
        if selector_risk:
            self.selector_risks[key] = selector_risk

    @staticmethod
    def check_type(kind, op, gap, paths=_BACKENDS[1:]):
        if kind == "unknown" or kind == "nonfinite":
            gap(("all",), "unknown_type", op, "The source value has no verified Excel scalar type.", 1)
        elif kind != "formula":
            if kind != "number":
                for subset in (_SELECTORS, (_GPU, _HYBRID)):
                    if affected := tuple(path for path in subset if path in paths):
                        gap(affected, "unsupported_type", op, "This path requires finite numeric values.")

    def target_status(self, *, scoped):
        # Propagate static gaps once through reverse edges, including dependencies in unselected branches.
        dependents = defaultdict(dict)

        def add(precedent, consumer, eager):
            edges = dependents[precedent]
            edges[consumer] = edges.get(consumer, False) or eager

        for consumer, areas in self.precedents.items():
            for area, eager in areas.items():
                sheet = area.sheet.casefold()
                if area.single:
                    precedent = self.array_owner(_key(area)) or _key(area)
                    if precedent in self.results or precedent == self.selector:
                        add(precedent, consumer, eager)
                    continue
                for precedent in self.populated(area):
                    if precedent in self.results or precedent == self.selector:
                        add(precedent, consumer, eager)
                for (row, col), array in self.arrays[sheet].items():
                    if (array.min_row <= area.max_row and area.min_row <= array.max_row
                            and array.min_col <= area.max_col and area.min_col <= array.max_col):
                        add((sheet, row, col), consumer, eager)
        graph = {key: consumers for key, consumers in dependents.items() if key in self.results}
        iterative = self.book.calculation is not None and self.book.calculation.iterate is True
        reason = ("The workbook enables iterative calculation. No reviewed iterative schedule was verified."
                  if iterative else "This dependency is circular. No reviewed schedule or inactive branch was verified.")
        for component in _scc(list(self.results), graph):
            if len(component) == 1 and component[0] not in graph.get(component[0], ()):
                continue
            for key in component:
                ws = self.sheets[key[0]]
                address = f"{ws.title}!{ws._cells[key[1:]].coordinate}"
                values = list(self.results[key])
                for index, backend in enumerate(_BACKENDS):
                    selector = backend in _SELECTORS
                    detail = "The numeric selector generator rejects circular dependencies." if selector else reason
                    status = 2 if selector else 1
                    self.record(self.gaps, (backend, "circular_reference", "reference", detail, _STATUSES[status]), address)
                    values[index] = max(values[index], status)
                self.results[key] = tuple(values)
        status = self.results.copy() if scoped else {}
        selector_risks = self.selector_risks.copy()
        if scoped:
            pending = deque(k for k, values in status.items() if any(values) or k in selector_risks)
            while pending:
                precedent = pending.popleft()
                for consumer, eager in dependents[precedent].items():
                    updated = tuple(map(max, status[consumer], status[precedent]))
                    previous_risk = selector_risks.get(consumer, 0)
                    # Both arms must lower, but a guard can avoid a selector run-time error.
                    risk = min(selector_risks.get(precedent, 0), 2 if eager else 1)
                    if updated != status[consumer] or risk > previous_risk:
                        status[consumer] = updated
                        if risk > previous_risk:
                            selector_risks[consumer] = risk
                        pending.append(consumer)
            for key, risk in selector_risks.items():
                status[key] = self.with_selector_risk(status[key], risk)
        for key, risk in self.selector_risks.items():
            self.results[key] = self.with_selector_risk(self.results[key], risk)
        reached = {self.selector} if self.selector else set()
        pending = deque(reached)
        while pending:
            for consumer in dependents[pending.popleft()].keys() - reached:
                reached.add(consumer)
                pending.append(consumer)
        return status, reached

    @staticmethod
    def with_selector_risk(values, risk):
        return tuple(max(value, risk) if backend in _SELECTORS else value
                     for backend, value in zip(_BACKENDS, values, strict=True))


def _counts(values):
    counts = Counter(values)
    return {name: counts[i] for i, name in enumerate(_STATUSES)}


def capability_report(workbook: str | Path, *, targets: list[str] | None = None, selector: str | None = None,
                      bounds: tuple[int, int] | None = None, expected_sha256: str | None = None) -> dict:
    """Screen an xlsx/xlsm locally. Targets and selector are optional qualified source cells."""
    path = Path(workbook)
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise ValueError("Expected an .xlsx or .xlsm workbook.")
    if (selector is None) != (bounds is None) or bounds is not None and (
            not isinstance(bounds, (list, tuple)) or len(bounds) != 2 or any(type(n) is not int for n in bounds)
            or not 1 <= bounds[0] <= bounds[1] < 2**53):
        raise ValueError("Provide a selector and inclusive integer bounds between 1 and 2**53 - 1.")

    def qualified(address):
        ref = a1_reference(address, "") if isinstance(address, str) else None
        if ref is None or not ref[0].sheet or not ref[0].single:
            raise ValueError("Expected a qualified single-cell address, such as Model!B4.")
        return ref[0]

    if targets is not None and not isinstance(targets, (list, tuple)):
        raise ValueError("Provide a sequence of qualified target cells.")
    selected = [qualified(item) for item in (targets or [])]
    if len({_key(item) for item in selected}) != len(selected):
        raise ValueError("Provide distinct targets.")
    selector_ref = qualified(selector) if selector is not None else None
    selector_key = _key(selector_ref) if selector_ref else None
    try:
        with path.open("rb") as source:
            digest = file_digest(source, "sha256").hexdigest()
            if expected_sha256 is not None and digest != expected_sha256:
                raise ValueError("工作簿已变化，请重新提取。")
            source.seek(0)
            try:
                opened = load_formula_workbook(source, keep_links=False, date_serials=True, recover_invalid_shared=True)
            except WORKBOOK_READ_ERRORS as exc:
                raise ValueError(f"Could not read workbook ({type(exc).__name__}).") from exc
    except OSError as exc:
        raise ValueError(f"Could not read workbook ({type(exc).__name__}).") from exc
    with closing(opened) as book:
        scan = _Scan(book, selector_key, bounds)
        for ws in book.worksheets:
            for _, cell in sorted(ws._cells.items()):
                if cell.data_type == "f":
                    scan.scan_cell(cell)

        closure, reached = scan.target_status(scoped=bool(selected))
        target_types = {}
        target_results = []
        for target in selected:
            key = _key(target)
            if key[0] not in scan.sheets:
                scan.record(target_types, "missing", target.address)
                target_results.append((1,) * len(_BACKENDS))
                continue
            owner = scan.array_owner(key) or key
            source_type = scan.cell_type(key)
            kind = "array_follower" if owner != key else ("formula" if key in closure else
                                                          "missing" if source_type == "blank" else "source_value")
            scan.record(target_types, kind, target.address)
            if owner in closure:
                target_results.append(closure[owner])
            elif kind == "missing":
                target_results.append((1,) * len(_BACKENDS))
            else:
                target_results.append((0, 0 if source_type in _SCALAR_RUST else 2, *([0 if source_type == "number" else 2] * 4)))

        if selector_key is None:
            selector_status = "selector_and_integer_bounds_missing"
        elif selector_key[0] not in scan.sheets or scan.cell_type(selector_key) != "number":
            selector_status = "selector_requires_a_finite_numeric_source_cell"
        elif not selected:
            selector_status = "targets_missing"
        elif not any(_key(target) in reached for target in selected):
            selector_status = "selector_dependency_not_established"
        else:
            selector_status = "selector_and_target_dependency_present"

        backends = {}
        for i, name in enumerate(_BACKENDS):
            backends[name] = {
                "formula_cells": _counts(row[i] for row in scan.results.values()),
                "selected_targets": _counts(row[i] for row in target_results) if selected else None,
                "code_generation": "not_attempted",
                "independent_run": {"status": "unverified", "requirements": _LIMITS[name]},
                "reconciliation": "unverified",
            }
            if name in _SELECTORS:
                backends[name]["selector_context"] = selector_status
        backends[_RUBY] = {"code_generation": "not_integrated",
                           "independent_run": {"status": "not_integrated", "requirements": _LIMITS[_RUBY]},
                           "reconciliation": "not_integrated"}
        candidates = [name for name in (_PY, _RUST) if selected and backends[name]["selected_targets"]["supported"] == len(selected)]
        if selector_status == "selector_and_target_dependency_present":
            candidates.extend(name for name in _SELECTORS
                              if backends[name]["selected_targets"]["supported"] == len(selected))

    return {
        "schema_version": "excel.formula_capabilities.v1", "workbook": {"sha256": digest},
        "method": "static_expression_screen",
        "coverage": dict(scan.coverage),
        "targets": {"status": "provided" if selected else "unspecified", "total": len(selected),
                    "addresses": [target.address for target in selected],
                    "counts": {kind: row["count"] for kind, row in sorted(target_types.items())},
                    "examples": {kind: row["examples"] for kind, row in sorted(target_types.items())}},
        "selector": {"address": selector_ref.address if selector_ref else None, "bounds": list(bounds) if bounds else None},
        "operations": [{"kind": kind, "operation": op, **row} for (kind, op), row in sorted(scan.operations.items())],
        "gaps": [{"backend": backend, "code": code, "operation": op, "reason": reason, "status": status, **row}
                 for (backend, code, op, reason, status), row in sorted(scan.gaps.items())],
        "backends": backends,
        "recommendation": {"candidates": candidates,
                           "reason": "Prioritize modular Python, then a formal Rust trial where the selected formulas, "
                                     "dependencies and bindings fit. Consider selector paths only for bound numeric "
                                     "selectors. Confirm CUDA partition, inputs and device separately."},
    }
