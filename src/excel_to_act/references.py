"""Static A1 rectangles shared by dependency graphs and formula evaluation."""

from collections import defaultdict
from dataclasses import dataclass
from functools import lru_cache
import re

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries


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
_CONDITIONAL_CALL = re.compile(r"\b(?:COUNTIFS?|SUMIFS|AVERAGEIFS)\(", re.IGNORECASE)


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


def static_range(text: str, sheet: str) -> CellRange | None:
    parsed = a1_reference(text, sheet) or a1_columns(text, sheet)
    return parsed[0] if parsed else None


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


def has_conditional_aggregate(formula):
    return bool(_CONDITIONAL_CALL.search(formula))


def conditional_range_operands(formula, tokens):
    """Locate range operands of conditional aggregates, apart from their scalar criteria."""
    if not has_conditional_aggregate(formula):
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
                if name in CONDITIONAL_AGGREGATES and criteria_range_operand(name, argument):
                    operands.add(index)
                break
    return operands


def conditional_operands(formula):
    if not has_conditional_aggregate(formula):
        return
    try:
        tokens = Tokenizer(formula).items
    except (TokenizerError, IndexError, ValueError):
        return
    for index in sorted(conditional_range_operands(formula, tokens)):
        yield tokens[index].value


def static_name_definition(workbook, sheet, name):
    key = name.casefold()
    for scope, definitions in ((sheet, workbook[sheet].defined_names), ("workbook", workbook.defined_names)):
        result = definitions.get(name) or next(
            (item for candidate, item in definitions.items() if candidate.casefold() == key), None)
        if result is not None:
            return result, scope
    return None, "workbook"
