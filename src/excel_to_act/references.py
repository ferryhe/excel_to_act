"""Static A1 rectangles shared by dependency graphs and formula evaluation."""

from dataclasses import dataclass
from functools import lru_cache
import re

from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries


_CELL = r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}"
_QUALIFIER = r"(?:'(?:[^']|'')+'|[^'!:][^!:]*)!"
A1_REFERENCE = re.compile(
    rf"(?P<start_sheet>{_QUALIFIER})?(?P<start>{_CELL})"
    rf"(?::(?P<end_sheet>{_QUALIFIER})?(?P<end>{_CELL}))?",
    re.IGNORECASE | re.ASCII,
)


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
