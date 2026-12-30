"""Static A1 rectangles shared by dependency graphs and formula evaluation."""

from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, quote_sheetname, range_boundaries


_CELL = r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}"
_QUALIFIER = r"(?:'(?:[^']|'')+'|[^'!:][^!:]*)!"
A1_REFERENCE = re.compile(
    rf"(?P<start_sheet>{_QUALIFIER})?(?P<start>{_CELL})"
    rf"(?::(?P<end_sheet>{_QUALIFIER})?(?P<end>{_CELL}))?",
    re.IGNORECASE | re.ASCII,
)
_COLUMNS = re.compile(
    rf"(?P<start_sheet>{_QUALIFIER})?(?P<start>\$?[A-Z]{{1,3}}):"
    rf"(?P<end_sheet>{_QUALIFIER})?(?P<end>\$?[A-Z]{{1,3}})",
    re.IGNORECASE | re.ASCII,
)
_ROWS = re.compile(
    rf"(?P<start_sheet>{_QUALIFIER})?(?P<start>\$?[1-9][0-9]{{0,6}}):"
    rf"(?P<end_sheet>{_QUALIFIER})?(?P<end>\$?[1-9][0-9]{{0,6}})",
    re.IGNORECASE | re.ASCII,
)
_SPARSE_AGGREGATE = re.compile(r"\b(?:COUNT(?:IFS?)?|SUMIFS?|AVERAGEIFS)\(", re.IGNORECASE)
_TABLE_COLUMN = re.compile(r"(?P<table>[^!\[\]]+)\[(?P<column>[^\[\]]+)\]")
_ROWS_CALL = re.compile(r"\bROWS?\(", re.IGNORECASE)
EMPTY_TABLE_COLUMN = object()


class A1Translator(Translator):
    """Translate A1 endpoints while preserving their spelling and worksheet qualifiers."""

    @classmethod
    def translate_range(cls, operand, rdelta, cdelta):
        # openpyxl normally moves only the part after the last worksheet qualifier.
        if operand.count("!") > 1 and (match := A1_REFERENCE.fullmatch(operand)):
            start_sheet, start, end_sheet, end = match.groups()
            if end_sheet:
                return (f"{start_sheet}{super().translate_range(start, rdelta, cdelta)}:"
                        f"{end_sheet}{super().translate_range(end, rdelta, cdelta)}")
        return super().translate_range(operand, rdelta, cdelta)


@dataclass(frozen=True)
class CellRange:
    sheet: str
    min_row: int
    min_col: int
    max_row: int
    max_col: int

    @property
    def address(self) -> str:
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        end = f"{get_column_letter(self.max_col)}{self.max_row}"
        return f"{self.sheet}!{start}" if start == end else f"{self.sheet}!{start}:{end}"

    @property
    def single(self) -> bool:
        return self.min_row == self.max_row and self.min_col == self.max_col

    @property
    def shape(self) -> tuple[int, int]:
        return self.max_row - self.min_row + 1, self.max_col - self.min_col + 1


def _sheet_name(qualifier: str) -> str:
    sheet = qualifier[:-1]
    return sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet.strip()


@lru_cache(maxsize=2048)
def a1_reference(text: str, current_sheet: str) -> tuple[CellRange, str] | None:
    """Return canonical bounds and the original unqualified, anchored endpoints."""
    match = A1_REFERENCE.fullmatch(text)
    if match is None:
        return None
    start_sheet, start, end_sheet, end = match.groups()
    sheet = _sheet_name(start_sheet) if start_sheet else current_sheet
    if end_sheet and (not start_sheet or sheet.casefold() != _sheet_name(end_sheet).casefold()):
        return None
    if start_sheet and any(character in sheet for character in "[]:"):
        return None
    local = f"{start}:{end}" if end else start
    col1, row1, col2, row2 = range_boundaries(local.upper())
    if max(col1, col2) > 16_384 or max(row1, row2) > 1_048_576:
        return None
    return (CellRange(sheet, min(row1, row2), min(col1, col2), max(row1, row2), max(col1, col2)), local)


@lru_cache(maxsize=256)
def a1_columns(text: str, current_sheet: str) -> tuple[CellRange, str] | None:
    """Parse whole columns separately so ordinary range readers stay finite."""
    match = _COLUMNS.fullmatch(text)
    if match is None:
        return None
    start_sheet, start, end_sheet, end = match.groups()
    sheet = _sheet_name(start_sheet) if start_sheet else current_sheet
    if (any(character in sheet for character in "[]:")
            or end_sheet and (not start_sheet or sheet.casefold() != _sheet_name(end_sheet).casefold())):
        return None
    local = f"{start}:{end}"
    first, _, last, _ = range_boundaries(local.upper())
    if max(first, last) > 16_384:
        return None
    return CellRange(sheet, 1, min(first, last), 1_048_576, max(first, last)), local


@lru_cache(maxsize=256)
def a1_rows(text: str, current_sheet: str) -> tuple[CellRange, str] | None:
    """Return a whole-row extent and anchored A1 endpoints for geometry lowering."""
    match = _ROWS.fullmatch(text)
    if match is None:
        return None
    start_sheet, start, end_sheet, end = match.groups()
    sheet = _sheet_name(start_sheet) if start_sheet else current_sheet
    if (any(character in sheet for character in "[]:")
            or end_sheet and (not start_sheet or sheet.casefold() != _sheet_name(end_sheet).casefold())):
        return None
    first, last = int(start.lstrip("$")), int(end.lstrip("$"))
    if max(first, last) > 1_048_576:
        return None
    return CellRange(sheet, min(first, last), 1, max(first, last), 16_384), f"$A{start}:$XFD{end}"


def static_range(text: str, sheet: str) -> CellRange | None:
    parsed = a1_reference(text, sheet) or a1_columns(text, sheet)
    return parsed[0] if parsed else None


def approved_reference_geometry(declarations):
    result = {}
    for item in declarations:
        kind = item.get("kind", "range")
        area = static_range(item.get("source_ref") or "", "")
        if area and area.sheet and (kind == "range" or area.single and kind in {"scalar", "variable_coordinate"}):
            result[item.get("scope", "workbook").casefold(), item["name"].casefold()] = area
    return result


def if_arm_shape(arms, sheet, resolve_name):
    """Static array dimensions for IF, without evaluating either branch or reading its cells."""
    def shape(node):
        kind = node[0]
        if kind == "array":
            return len(node[1]), len(node[1][0])
        if kind == "reference" or kind == "name" and resolve_name:
            area = node[1] if kind == "reference" else resolve_name(node[1], sheet)
            if area is not None:
                return area.max_row - area.min_row + 1, area.max_col - area.min_col + 1
        if kind == "unary":
            return shape(node[2])
        if kind == "binary":
            return extent(node[2:4])
        if kind == "call":
            name, args = node[1:3]
            if name == "IF" and args:
                return extent(args)
            if name == "ROW" and args:
                return shape(args[0])[0], 1
            if name == "OFFSET" and args:
                dims = list(shape(args[0]))
                for axis, arg in enumerate(args[3:5]):
                    dims[axis] = (int(arg[1]) if arg[0] == "literal" and type(arg[1]) in (int, float)
                                  and 1 <= arg[1] <= (1_048_576, 16_384)[axis] else 1)
                return tuple(dims)
        return 1, 1

    def extent(nodes):
        return tuple(map(max, zip(*(shape(node) for node in nodes))))

    return extent(arms)


def table_column_parts(operand):
    match = _TABLE_COLUMN.fullmatch(operand)
    if match and not match["column"].startswith(("@", "#", "'")):
        return match["table"], match["column"]
    return None


def table_column_range(sheet, address, header, columns, header_rows, totals_rows, totals_shown):
    """Resolve a direct table column using the data rows and declared field names."""
    if (type(header_rows) is not int or header_rows not in {0, 1}
            or type(totals_rows) is not int or totals_rows not in {0, 1}
            or totals_shown is True and totals_rows == 0):
        return None
    try:
        first_col, top, last_col, bottom = range_boundaries(address)
    except ValueError:
        return None
    if (None in (first_col, top, last_col, bottom) or len(columns) != last_col - first_col + 1
            or not all(isinstance(name, str) and name for name in columns)
            or top + header_rows > bottom - totals_rows):
        return None
    for offset, name in enumerate(columns):
        if name.casefold() == header.casefold():
            column = first_col + offset
            return CellRange(sheet, top + header_rows, column, bottom - totals_rows, column)
    return None


def workbook_tables(workbook):
    return {table.displayName.casefold(): (sheet.title, table)
            for sheet in workbook.worksheets for table in sheet.tables.values()}


def workbook_table_column(operand, tables):
    parts = table_column_parts(operand)
    if parts is None or (entry := tables.get(parts[0].casefold())) is None:
        return None
    sheet, table = entry
    totals = int(table.totalsRowShown is True) if table.totalsRowCount is None else table.totalsRowCount
    area = table_column_range(sheet, table.ref, parts[1], [column.name for column in table.tableColumns],
                              table.headerRowCount, totals, table.totalsRowShown)
    return EMPTY_TABLE_COLUMN if area and area.single and table.insertRow is True else area


def traced_table_column(columns, operand, sheet):
    address = columns.get(operand.casefold(), "")
    return EMPTY_TABLE_COLUMN if address is None else static_range(address, sheet)


def qualified_range(reference):
    return f"{quote_sheetname(reference.sheet)}!{reference.address.rsplit('!', 1)[1]}"


def populated_columns(worksheet):
    """Index actual workbook coordinates and array followers once, excluding styled blanks."""
    columns = defaultdict(set)
    for (row, col), cell in worksheet._cells.items():
        if cell.value is not None:
            columns[col].add(row)
    for area in worksheet.array_formulae.values():
        first_col, first_row, last_col, last_row = range_boundaries(area)
        for col in range(first_col, last_col + 1):
            columns[col].update(range(first_row, last_row + 1))
    return columns


def has_sparse_aggregate(formula):
    return bool(_SPARSE_AGGREGATE.search(formula))


def sparse_range_operands(formula, tokens):
    """Locate range operands of COUNT and conditional aggregates."""
    if not has_sparse_aggregate(formula):
        return set()
    from excel_to_act.steps.step4.modular_runtime import CONDITIONAL_AGGREGATES, criteria_range_operand

    stack = []
    operands = set()
    for index, token in enumerate(tokens):
        if token.subtype == "OPEN":
            if token.type == "FUNC":
                stack.append([token.value[:-1].upper().removeprefix("_XLFN."), 0])
            else:
                stack.append(["", 0])
        elif token.subtype == "CLOSE":
            if stack:
                stack.pop()
        elif token.type == "SEP" and token.subtype == "ARG" and stack:
            stack[-1][1] += 1
        elif token.type == "OPERAND" and token.subtype == "RANGE":
            for name, argument in reversed(stack):
                if not name or name == "IF" and argument > 0:
                    continue
                if name == "COUNT" or name in CONDITIONAL_AGGREGATES and criteria_range_operand(name, argument):
                    operands.add(index)
                break
    return operands


def sparse_operands(formula):
    if not has_sparse_aggregate(formula):
        return
    try:
        tokens = Tokenizer(formula).items
    except (TokenizerError, IndexError, ValueError):
        return
    for index in sorted(sparse_range_operands(formula, tokens)):
        yield tokens[index].value


def geometry_operands(formula, tokens, *, include_anchors=False):
    """Find ROW/ROWS operands, plus lazy worksheet anchors for bundle verification."""
    if formula is not None and not _ROWS_CALL.search(formula):
        return set()
    significant = [(index, token) for index, token in enumerate(tokens)
                   if token.type not in {"WSPACE", "WHITE-SPACE"}]
    stack, groups = [], {}
    for position, (_, token) in enumerate(significant):
        if token.subtype == "OPEN":
            stack.append((position, []))
        elif token.subtype == "CLOSE" and stack:
            start, separators = stack.pop()
            groups[start] = position, separators
        elif token.type == "SEP" and token.subtype == "ARG" and stack:
            stack[-1][1].append(position)

    result = set()

    def visit(start, end):
        while start < end and significant[start][1].type == "PAREN" and groups.get(start) == (end - 1, []):
            start += 1
            end -= 1
        if start >= end:
            return
        index, token = significant[start]
        if end == start + 1 and token.type == "OPERAND" and token.subtype == "RANGE":
            result.add(index)
        elif token.type == "FUNC" and token.value.upper() == "IF(" and start in groups:
            close, separators = groups[start]
            if close == end - 1 and len(separators) in {1, 2}:
                for left, right in zip(separators, (*separators[1:], close), strict=True):
                    visit(left + 1, right)
        elif include_anchors and token.type == "FUNC" and token.value.upper() == "OFFSET(" and start in groups:
            close, separators = groups[start]
            if close == end - 1 and separators:
                visit(start + 1, separators[0])

    for start, (end, separators) in groups.items():
        token = significant[start][1]
        if token.type == "FUNC" and token.value.upper().removeprefix("_XLFN.") in {"ROW(", "ROWS("} and not separators:
            visit(start + 1, end)
        elif include_anchors and token.type == "FUNC":
            if token.value.upper() == "IF(":
                visit(start, end + 1)
            elif token.value.upper() == "SUMIF(" and len(separators) == 2:
                visit(separators[-1] + 1, end)
    return result


def geometry_operand_texts(formula):
    if _ROWS_CALL.search(formula) or "IF(" in formula.upper():
        try:
            tokens = Tokenizer(formula).items
        except (TokenizerError, IndexError, ValueError):
            return
        for index in sorted(geometry_operands(None, tokens, include_anchors=True)):
            yield tokens[index].value


def static_name_definition(workbook, sheet, name):
    key = name.casefold()
    for scope, definitions in ((sheet, workbook[sheet].defined_names), ("workbook", workbook.defined_names)):
        result = definitions.get(name) or next(
            (item for candidate, item in definitions.items() if candidate.casefold() == key), None)
        if result is not None:
            return result, scope
    return None, "workbook"
