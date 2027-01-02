"""Small standalone Excel-value helpers for source-bound family output."""

from __future__ import annotations

import ast
from bisect import bisect_left
from collections import OrderedDict
from contextvars import ContextVar
from dataclasses import dataclass, replace
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP, getcontext
from functools import cached_property, lru_cache, partial
from itertools import product, groupby
import math
import operator as op
import re
import sys
from typing import Any, Callable, Iterable
from unicodedata import combining, decomposition, normalize

from excel_to_act.steps.scalar_arithmetic import (
    NUMBER_ACTIONS as NUMBER_ACTIONS,
    NUMERIC_BINARY as NUMERIC_BINARY,
    OPERAND_ORDER as OPERAND_ORDER,
    POWER_ZERO_ERROR as POWER_ZERO_ERROR,
    UNARY_RULES as UNARY_RULES,
    VALUE_KINDS,
    ZERO_DIVISOR_ERROR as ZERO_DIVISOR_ERROR,
    _AGGREGATE_NUMBER_TEXT as _AGGREGATE_NUMBER_TEXT,
    _CRITERION_FORMATTED_NUMBER as _CRITERION_FORMATTED_NUMBER,
    _aggregate_text_number, _criterion_number, numeric_binary, numeric_unary, operand_error, operator_number, value_kind,
)


class CalculationBlocked(RuntimeError):
    """A source-bound model reached an input or feature it cannot represent."""


def validate_rate_inputs(data: Any, source_sha256: str, scenario_sha256: str,
                         age_keys: list[Any], vector_lengths: dict[str, int]) -> dict[str, Any]:
    """Check the argument against the source-bound external rate layout."""
    if (not isinstance(data, dict)
            or set(data) != {"schema_version", "source_sha256", "scenario_sha256", "age_keys", "values"}
            or data["schema_version"] != "step4.rate_inputs.v1"
            or data["source_sha256"] != source_sha256 or data["scenario_sha256"] != scenario_sha256):
        raise CalculationBlocked("rate file does not match the current workbook and saved scenario")
    keys = data["age_keys"]
    if (not isinstance(keys, list) or keys != age_keys
            or any(type(key) not in (int, float) for key in keys)):
        raise CalculationBlocked("rate file age keys differ from the workbook axis")
    values = data["values"]
    if not isinstance(values, dict) or set(values) != set(vector_lengths):
        raise CalculationBlocked("rate file vector IDs differ from the external input boundary")
    for name, length in vector_lengths.items():
        vector = values[name]
        if not isinstance(vector, list) or len(vector) != length:
            raise CalculationBlocked(f"rate file vector has the wrong length: {name}")
        try:
            finite = all(type(item) in (int, float) and math.isfinite(item) for item in vector)
        except OverflowError:
            finite = False
        if not finite:
            raise CalculationBlocked(f"rate file vector must contain finite numbers: {name}")
    return values


@dataclass(frozen=True)
class ExcelError(Exception):
    code: str

    def __post_init__(self) -> None:
        Exception.__init__(self, self.code)


@dataclass(frozen=True)
class MissingSourceValue:
    """A declared source/model slot that was not populated by the active plan."""

    address: str


@dataclass(frozen=True)
class PendingFormula:
    """An unevaluated logical output in a demand-driven model."""

    slot: int


class FormulaRequired(Exception):
    """Suspend a calculation until the indicated slot has been filled."""


class _IndexedKeys(list):
    """First occurrence of each simple key, preserving Excel's text and numeric equality."""

    @staticmethod
    def normalize(key):
        if isinstance(key, str):
            return _narrow_text(key)
        return key

    @classmethod
    def prepare(cls, keys):
        if any(type(k) not in (int, float, str, type(None))
               or type(k) is int and abs(k) > 2**53
               or type(k) is float and not math.isfinite(k) for k in keys):
            return keys
        result = cls(keys)
        result.first = {}
        for row, key in enumerate(keys):
            result.first.setdefault(cls.normalize(key), row)
        return result


@dataclass(frozen=True)
class TableView:
    rows: tuple[tuple[Any, ...], ...]

    def column(self, index: int) -> tuple[Any, ...]:
        if index < 1 or not self.rows or index > len(self.rows[0]):
            raise ExcelError("#REF!")
        return tuple(row[index - 1] for row in self.rows)


@dataclass(frozen=True)
class ColumnOverlayTable:
    """A source table whose derived columns are requested only when selected."""

    row_count: int
    column_count: int
    columns: dict[int, Any]
    resolve_item: Callable[[Any], Any] | None = None
    index_keys: bool = False

    @cached_property
    def indexed_keys(self):
        return _IndexedKeys.prepare(self.column(1))

    def column(self, index: int) -> list[Any]:
        if not isinstance(index, int) or isinstance(index, bool) or not 1 <= index <= self.column_count:
            raise ExcelError("#REF!")
        if index not in self.columns:
            raise CalculationBlocked(f"table column {index} is unavailable in the approved saved-case scope")
        column = force(self.columns[index])
        if self.resolve_item is not None:
            column = [self.resolve_item(item) for item in column]
        values = _vector(column)
        if len(values) != self.row_count:
            raise CalculationBlocked(
                f"table column {index} has {len(values)} values; expected {self.row_count}")
        return values

    def cell(self, index: int, row: int) -> Any:
        """Read one selected table cell without forcing unrelated return rows."""
        if (not isinstance(index, int) or isinstance(index, bool)
                or not 1 <= index <= self.column_count):
            raise ExcelError("#REF!")
        if index not in self.columns:
            raise CalculationBlocked(f"table column {index} is unavailable in the approved saved-case scope")
        if not isinstance(row, int) or isinstance(row, bool) or not 0 <= row < self.row_count:
            raise ExcelError("#REF!")
        column = self.columns[index]
        if isinstance(column, (list, tuple)):
            if len(column) != self.row_count:
                raise CalculationBlocked(
                    f"table column {index} has {len(column)} values; expected {self.row_count}")
            item = column[row]
            return literal(self.resolve_item(item) if self.resolve_item is not None else force(item))
        # Keep support for existing whole-column providers. Source adapters use
        # per-cell providers below so unselected header/missing cells stay lazy.
        return self.column(index)[row]


@dataclass(frozen=True)
class LogicalReference:
    """A source-mapped view used only by Excel reference helpers."""

    data: Any
    start: tuple[int, ...]
    shape: tuple[int, ...]
    # A logical vector can originate from either a worksheet row or column.
    # Retain the source range orientation for operations such as TRANSPOSE.
    source_shape: tuple[int, int] | None = None
    sheet: str | None = None
    read_cell: Callable[[int, int], Any] | None = None
    logical_rank: int | Callable[[], int] | None = None
    read_column: Callable[[int, int, int], list[Any] | None] | None = None
    criteria_range: Callable[[tuple[int, int], tuple[int, int]], CriteriaRange | ExcelError] | None = None
    read_index_cell: Callable[..., Any] | None = None
    read_index_column: Callable[[int, int, int], list[Any] | None] | None = None
    source_slot: tuple[Any, str] | None = None
    read_paths: tuple[list[str], ...] = ()


class IndexedReference(LogicalReference):
    """A return from INDEX that still has worksheet reference semantics."""


def execution_path_result(observed):
    result = {}
    for (sheet, row, column), events in observed.items():
        if not events:
            continue
        letters = ""
        while column > 0:
            column, letter = divmod(column - 1, 26)
            letters = chr(ord("A") + letter) + letters
        result[f"{sheet.casefold()}!{letters}{row}"] = events
    return result


_SOURCE_READS = ContextVar("source_reads", default=None)


def begin_source_reads():
    reads = []
    return reads, _SOURCE_READS.set(reads)


def _finish_source_reads(capture):
    reads, token = capture
    _SOURCE_READS.reset(token)
    previous = _SOURCE_READS.get()
    if previous is not None:
        previous.extend(reads)
    return reads


def finish_source_reads(path, operation, capture):
    path.append([operation, sorted(_finish_source_reads(capture))])


def observe_source_reads(path, operation, read):
    capture = begin_source_reads()
    try:
        return read()
    finally:
        finish_source_reads(path, operation, capture)


def _read_with_observer(reads, read, *args, **kwargs):
    first = len(reads)
    token = _SOURCE_READS.set(reads)
    try:
        return read(*args, **kwargs)
    finally:
        _SOURCE_READS.reset(token)
        previous = _SOURCE_READS.get()
        if previous is not None and previous is not reads:
            previous.extend(reads[first:])


def _track_reference_reads(reference, reads):
    if isinstance(reference, CriteriaRange):
        resize = reference.resize
        return replace(
            reference,
            read=partial(_read_with_observer, reads, reference.read),
            resize=(lambda shape: _track_reference_reads(resize(shape), reads))
            if resize is not None
            else None,
        )
    if not isinstance(reference, LogicalReference):
        return reference
    if reference.source_slot is not None and reference.read_cell is None:
        return replace(reference, read_paths=(*reference.read_paths, reads))

    def wrap(read):
        return partial(_read_with_observer, reads, read) if read is not None else None

    def criteria_range(start, shape):
        return _track_reference_reads(reference.criteria_range(start, shape), reads)

    return replace(
        reference,
        read_cell=wrap(reference.read_cell),
        read_column=wrap(reference.read_column),
        read_index_cell=wrap(reference.read_index_cell),
        read_index_column=wrap(reference.read_index_column),
        criteria_range=criteria_range if reference.criteria_range is not None else None,
    )


def _track_selection_reads(reference, path, operation, reads=None):
    reads = [] if reads is None else reads
    path.append([f"{operation}_READ", reads])
    return _track_reference_reads(reference, reads)


def _record_source(address, read_paths=()):
    if address is not None:
        current = _SOURCE_READS.get()
        if current is not None or read_paths:
            sheet, _, cell = address.rpartition("!")
            coordinate = f"{sheet.casefold()}!{cell.upper()}"
            if current is not None:
                current.append(coordinate)
            for reads in read_paths:
                if reads is not current:
                    reads.append(coordinate)


def _record_slot(values, variable, indices, read_paths=()):
    _record_source(values.get("__source_slots__", {}).get((variable, tuple(indices))), read_paths)


def source_slots(layout, variant=None):
    slots = {}
    ledger = [*layout["raw_bindings"], *(variant or layout)["formula_cells"]]
    if variant is not None:
        ledger.extend(variant.get("fixed_raw_bindings", ()))
    for binding in ledger:
        key = binding["variable_id"], tuple(binding["indices"])
        address = binding["address"]
        slots[key] = address if slots.get(key, address) == address else None
    for binding in layout.get("external_bindings", ()):
        for i, address in enumerate(binding["addresses"]):
            slots[binding["variable_id"], (i,)] = address
    for group, binding in layout.get("adapter_metadata_groups", {}).items():
        for i, address in enumerate(binding["addresses"]):
            slots[group, (i,)] = address
    return slots


def _lookup_origin(value):
    if isinstance(value, LogicalReference) and value.sheet is not None:
        return [value.sheet.casefold(), *value.start]
    return None


def observe_reference(value, path, operation):
    if path is not None and isinstance(value, LogicalReference) and value.sheet is not None:
        path.append([operation, value.sheet.casefold(), *value.start, *value.source_shape])
    return value


def observe_offset(resolve, path):
    # The range may materialize now or keep its reader until a consumer uses it.
    reads = []
    reference = _read_with_observer(reads, resolve)
    if isinstance(reference, LogicalReference) and reference.sheet is not None:
        observe_reference(reference, path, "OFFSET")
        return _track_selection_reads(reference, path, "OFFSET", reads)
    return reference


def force(value: Any) -> Any:
    return value() if callable(value) else value


def literal(value: Any) -> Any:
    if type(value) is float or type(value) is int:
        return value
    if isinstance(value, PendingFormula):
        raise FormulaRequired(value.slot)
    if isinstance(value, MissingSourceValue):
        raise CalculationBlocked(f"active source or formula value is missing: {value.address}")
    if isinstance(value, dict) and "excel_error" in value:
        return ExcelError(str(value["excel_error"]))
    return value


def logical_reference(data: Any, start: tuple[int, ...], shape: tuple[int, ...],
                      source_shape: tuple[int, int] | None = None) -> LogicalReference:
    return LogicalReference(data, start, shape, source_shape)


def bound_reference(values, variable, start, shape, source_shape=None):
    if "__source_slots__" not in values:
        return LogicalReference(values[variable], start, shape, source_shape)
    reference = logical_reference(values[variable], start, shape, source_shape)
    return replace(reference, source_slot=(values, variable))


def table_view(rows: list[list[Any]]) -> TableView:
    """Materialize mapped scalar cells in worksheet order."""
    return TableView(tuple(tuple(reference_value(item) for item in row) for row in rows))


def _nested_at(value: Any, indices: tuple[int, ...]) -> Any:
    for index in indices:
        value = value[index]
    return value


def _logical_read(reference, indices):
    if reference.source_slot is not None:
        _record_slot(*reference.source_slot, indices, reference.read_paths)
    return _nested_at(reference.data, indices)


def _reference_values(reference: LogicalReference) -> list[Any]:
    if reference.read_cell is not None:
        if reference.data is not None:
            return reference.data
        return _worksheet_values(reference.start, reference.source_shape,
                                 reference.read_cell, reference.read_column)
    if reference.source_slot is not None:
        return [
            literal(_logical_read(reference, indices))
            for indices in product(
                *(
                    range(start, start + size)
                    for start, size in zip(reference.start, reference.shape)
                )
            )
        ]
    if not reference.shape:
        return [literal(_nested_at(reference.data, reference.start))]
    if len(reference.shape) == 1:
        start = reference.start[0]
        return [literal(reference.data[start + index]) for index in range(reference.shape[0])]
    if len(reference.shape) == 2:
        start_row, start_col = reference.start
        rows, cols = reference.shape
        return [literal(reference.data[row][col])
                for row in range(start_row, start_row + rows)
                for col in range(start_col, start_col + cols)]
    raise CalculationBlocked("logical references support at most two axes")


def reference_value(value: Any) -> Any:
    if type(value) is float or type(value) is int:
        return value
    if not isinstance(value, LogicalReference):
        return literal(value)
    if not value.shape:
        if value.read_cell is not None:
            return literal(value.read_cell(*value.start))
        if value.source_slot is not None:
            return literal(_logical_read(value, value.start))
        return literal(_nested_at(value.data, value.start))
    return _reference_values(value)


def range_values(values: Iterable[Any]) -> list[Any]:
    return [reference_value(value) for value in values]


def _valid_worksheet_range(row, col, height, width):
    return (1 <= row <= row + height - 1 <= 1_048_576
            and 1 <= col <= col + width - 1 <= 16_384)


def _worksheet_values(start, shape, read_cell, read_column):
    row, col = start
    height, width = shape
    if width == 1 and read_column is not None:
        values = read_column(row, col, height)
        if values is not None:
            return values
    return [literal(read_cell(r, c)) for r in range(row, row + height) for c in range(col, col + width)]


def _worksheet_reference(sheet, start, shape, read_cell, *, scalar=False, logical_rank=None,
                         read_column=None, materialize=False, criteria_range=None, indexed=False,
                         read_index_cell=None, read_index_column=None):
    if not _valid_worksheet_range(*start, *shape):
        return ExcelError("#REF!")
    data = _worksheet_values(start, shape, read_cell, read_column) if materialize else None
    reference = IndexedReference if indexed else LogicalReference
    return reference(data, start, () if scalar else shape, shape, sheet, read_cell, logical_rank,
                     read_column, criteria_range, read_index_cell, read_index_column)


def _literal_slice(data, start, length, *, metrics=None):
    if isinstance(data, (list, tuple)) and 0 <= start <= len(data) - length:
        items = data[start:start + length]
        if metrics is None:
            return [literal(value) for value in items]
        values = []
        for item in items:
            metrics.index_reads += 1
            values.append(literal(item))
        return values
    return None


def _resize_worksheet_reference(base, start, shape, *, materialize=False):
    return _worksheet_reference(base.sheet, start, shape, base.read_cell,
                                logical_rank=base.logical_rank if 1 in shape else 2,
                                read_column=base.read_column, materialize=materialize,
                                criteria_range=base.criteria_range, read_index_cell=base.read_index_cell,
                                read_index_column=base.read_index_column)


def worksheet_reference(resolve, sheet, start, shape):
    """Bind a direct resolver's logical container to a concrete worksheet anchor."""
    @lru_cache(maxsize=1)
    def binding():
        base = force(resolve)
        if not isinstance(base, LogicalReference):
            base = logical_reference(base, (), ())
        source_height, source_width = base.source_shape or shape
        return base, source_height == 1 and source_width > 1

    def read_cell(row, col):
        base, horizontal = binding()
        row_delta, col_delta = row - start[0], col - start[1]
        if not base.start:
            indices = () if (row_delta, col_delta) == (0, 0) else None
        elif len(base.start) == 1:
            varying, fixed = (col_delta, row_delta) if horizontal else (row_delta, col_delta)
            indices = (base.start[0] + varying,) if fixed == 0 else None
        else:
            indices = (base.start[0] + row_delta, base.start[1] + col_delta)
        if indices is not None and base.source_slot is not None:
            _record_slot(*base.source_slot, indices, base.read_paths)
        return _offset_value(base.data, indices)

    def read_column(row, col, height):
        base, horizontal = binding()
        if len(base.start) == 1 and not horizontal and col == start[1]:
            offset = base.start[0] + row - start[0]
            result = _literal_slice(base.data, offset, height)
            if result is not None and base.source_slot is not None:
                for position in range(offset, offset + height):
                    _record_slot(*base.source_slot, (position,), base.read_paths)
            return result

    return _worksheet_reference(sheet, start, shape, read_cell, scalar=shape == (1, 1),
                                logical_rank=lambda: len(binding()[0].start), read_column=read_column)


def mapped_worksheet_reference(values, anchor, shape, owner, logical_rank=None, *, materialize=False, scalar=True,
                               criteria=False):
    """Read through the exact source-to-logical bindings for this plan."""
    if isinstance(anchor, str):
        sheet, _, position = anchor.rpartition("!")
        row, col = map(int, position.split(":"))
    else:
        sheet, row, col = anchor
    sheet_bindings = values.get("__worksheet_bindings__", {}).get(sheet, {})
    cells = sheet_bindings.get("cells", {})
    columns = sheet_bindings.get("columns", {})
    rows = sheet_bindings.get("rows", {})
    populated = sheet_bindings.get("criteria_columns", {})
    complete = sheet_bindings.get("criteria_complete")

    def run_at(lines, coordinate, fixed):
        runs = lines.get(str(fixed), ())
        low, high = 0, len(runs)
        while low < high:
            middle = (low + high) // 2
            run = runs[middle]
            if coordinate < run[0]:
                high = middle
            elif coordinate > run[1]:
                low = middle + 1
            else:
                return run

    def binding_at(row, col):
        binding = cells.get(f"{row}:{col}")
        if binding is not None:
            return binding.get(owner) if isinstance(binding, dict) else binding
        coordinate, run = row, run_at(columns, row, col)
        if run is None:
            coordinate, run = col, run_at(rows, col, row)
        if run is not None:
            first, _last, variable, indices, axis = run
            return "variable", variable, (*indices[:axis], indices[axis] + coordinate - first, *indices[axis + 1:])

    def read_column(row, col, height, *, metrics=None):
        coordinate, run = row, run_at(columns, row, col)
        if run is None and height == 1:
            coordinate, run = col, run_at(rows, col, row)
        if run is not None:
            first, last, variable, indices, _axis = run
            if len(indices) == 1 and coordinate + height - 1 <= last:
                start = indices[0] + coordinate - first
                result = _literal_slice(values.get(variable), start, height, metrics=metrics)
                if result is not None and _SOURCE_READS.get() is not None:
                    for index in range(start, start + height):
                        _record_slot(values, variable, (index,))
                return result

    def read_binding(binding):
        kind, key, indices = binding
        if kind == "literal":
            return source_literal(values, key)
        if kind == "metadata":
            return adapter_metadata(values, key, indices)
        return at(values, key, indices)

    def read_cell(row, col, *, allow_blank=False):
        binding = binding_at(row, col)
        if binding is None:
            if allow_blank and complete and (column := populated.get(str(col))) is not None:
                offset = bisect_left(column, row)
                if offset == len(column) or column[offset] != row:
                    return None
            raise CalculationBlocked(f"worksheet coordinate is missing or ambiguous: {sheet}, row {row}, column {col}")
        return read_binding(binding)

    def read_index_cell(row, col, *, reuse=True):
        cache, version, source, raw_slots, overrides, replaced = index_reuse
        if not reuse:
            cache.index_reads += 1
            return read_cell(row, col)
        binding = binding_at(row, col)
        if binding is not None and cache.max_bytes:
            kind, key, indices = binding
            address = (key if kind == "literal" else raw_slots.get((key, tuple(indices)))
                       if kind == "variable" and key not in replaced else None)
            if address is not None and address in source and address not in overrides:
                identity = ("index-cell", version, sheet, row, col, kind, key, tuple(indices), address)
                hit = cache.get(identity)
                if hit is not None:
                    cache.lookup_reuses += 1
                    return hit[0]
                cache.index_reads += 1
                item = read_binding(binding)
                if type(item) in (int, float, str, bool, type(None)):
                    cache[identity] = (item,)
                    cache.interval_updates += identity in cache.entries
                return item
        cache.index_reads += 1
        return read_cell(row, col) if binding is None else read_binding(binding)

    def criteria_range(start, shape):
        row, col = start
        height, width = shape
        if not _valid_worksheet_range(row, col, height, width):
            return ExcelError("#REF!")
        positions = None
        if height == 1_048_576:
            if not criteria and (not complete or any(str(column) not in populated
                                                      for column in range(col, col + width))):
                raise CalculationBlocked(f"whole-column criteria occupancy is unavailable: {sheet}")
            positions = {(member - 1) * width + column - col
                         for column in range(col, col + width)
                         for member in populated.get(str(column), ())}

        def read(position):
            if positions is not None and position not in positions:
                return None
            index, offset = divmod(position, width)
            return read_cell(row + index, col + offset, allow_blank=True)

        return CriteriaRange(shape, read, positions, partial(resize_sumif, start, partial(criteria_range, start)))
    if criteria:
        return criteria_range((row, col), shape)
    index_reuse = values.get("__index_reuse__")
    return _worksheet_reference(sheet, (row, col), shape, read_cell,
                                scalar=scalar and shape == (1, 1) and not materialize,
                                logical_rank=logical_rank, read_column=read_column, materialize=materialize,
                                criteria_range=criteria_range, read_index_cell=read_index_cell if index_reuse else None,
                                read_index_column=partial(read_column, metrics=index_reuse[0]) if index_reuse else None)


def range_between(start: Callable[[], Any], end: Callable[[], Any]) -> Any:
    left, right = force(start), force(end)
    if isinstance(left, ExcelError):
        return left
    if isinstance(right, ExcelError):
        return right
    if not isinstance(left, LogicalReference) or not isinstance(right, LogicalReference):
        return ExcelError("#VALUE!")
    if left.sheet is not None or right.sheet is not None:
        if left.sheet is None or left.sheet != right.sheet:
            return ExcelError("#REF!")
        low_row, low_col = min(left.start[0], right.start[0]), min(left.start[1], right.start[1])
        high_row = max(left.start[0] + left.source_shape[0], right.start[0] + right.source_shape[0])
        high_col = max(left.start[1] + left.source_shape[1], right.start[1] + right.source_shape[1])
        return _resize_worksheet_reference(left, (low_row, low_col), (high_row - low_row, high_col - low_col))
    if any(index < 0 for index in (*left.start, *right.start)):
        raise CalculationBlocked("range endpoint has an unverified negative logical index")
    if left.data is not right.data or len(left.start) != len(right.start) or len(left.start) not in {1, 2}:
        return ExcelError("#REF!")
    if len(left.start) == 1:
        low, high = sorted((left.start[0], right.start[0]))
        size = high - low + 1
        return LogicalReference(left.data, (low,), (size,), (size, 1))
    low_row, high_row = sorted((left.start[0], right.start[0]))
    low_col, high_col = sorted((left.start[1], right.start[1]))
    shape = (high_row - low_row + 1, high_col - low_col + 1)
    return LogicalReference(left.data, (low_row, low_col),
                            shape, shape)


def range_to_row_offset(column: Callable[[], list[Any]], rows: Callable[[], Any],
                        anchor: Callable[[], Any] | None = None) -> Any:
    """Return the source column from its first cell through a dynamic row offset."""
    try:
        end = int(_number(force(rows)))
    except ExcelError as exc:
        return exc
    except (ValueError, OverflowError):
        return ExcelError("#VALUE!")
    base = force(anchor)
    if isinstance(base, ExcelError):
        return base
    if base is not None and not _valid_worksheet_range(base.start[0] + end, base.start[1], 1, 1):
        return ExcelError("#REF!")
    if base is not None and end < 0:
        return _resize_worksheet_reference(base, (base.start[0] + end, base.start[1]), (1 - end, 1))
    data = force(column)
    if not 0 <= end < len(data):
        if base is not None:
            return _resize_worksheet_reference(base, base.start, (end + 1, 1))
        return ExcelError("#REF!")
    size = end + 1
    if base is None:
        return logical_reference(data, (0,), (size,), (size, 1))

    def read_column(row, col, height):
        first = row - base.start[0]
        if col == base.start[1] and 0 <= first <= size - height:
            return _literal_slice(data, first, height)
        if base.read_column is not None:
            return base.read_column(row, col, height)

    return _worksheet_reference(base.sheet, base.start, (size, 1), base.read_cell,
                                logical_rank=1, read_column=read_column)


def _offset_value(data, indices):
    if indices is None or any(index < 0 for index in indices):
        raise CalculationBlocked("OFFSET has no source binding for the selected coordinate")
    try:
        return _nested_at(data, indices)
    except (IndexError, KeyError, TypeError) as exc:
        raise CalculationBlocked("OFFSET has no source binding for the selected coordinate") from exc


def offset(
    reference: Callable[[], Any],
    rows: Callable[[], Any],
    columns: Callable[[], Any],
    height: Callable[[], Any] | None = None,
    width: Callable[[], Any] | None = None,
    *,
    materialize: bool = True,
    criteria: bool = False,
    path=None,
) -> Any:
    base = force(reference)
    if isinstance(base, ExcelError):
        return base
    if not isinstance(base, LogicalReference):
        return ExcelError("#VALUE!")
    try:
        row_delta = int(_number(force(rows)))
        col_delta = int(_number(force(columns)))
        base_height, base_width = base.source_shape or (
            base.shape if len(base.shape) == 2 else (base.shape[0] if base.shape else 1, 1))
        height = int(_number(force(height))) if height is not None else base_height
        width = int(_number(force(width))) if width is not None else base_width
    except ExcelError as exc:
        return exc
    except (ValueError, OverflowError):
        return ExcelError("#VALUE!")
    if height == 0 or width == 0:
        return ExcelError("#REF!")
    if width < 0 and (force(base.logical_rank) == 1 or (base.sheet is None and len(base.start) == 1)):
        # Preserve the previous vector behavior for unverified negative widths.
        if col_delta:
            return ExcelError("#REF!")
        width = 1
    if height < 0 or width < 0:
        return ExcelError("#VALUE!")
    if base.sheet is not None:
        start = (base.start[0] + row_delta, base.start[1] + col_delta)
        try:
            if criteria and base.criteria_range is not None:
                result = base.criteria_range(start, (height, width))
                if path is not None and not isinstance(result, ExcelError):
                    path.append(["OFFSET", base.sheet.casefold(), *start, height, width])
                    return _track_selection_reads(result, path, "OFFSET")
                return result
            if path is not None:
                return observe_offset(
                    lambda: _resize_worksheet_reference(
                        base, start, (height, width), materialize=materialize
                    ),
                    path,
                )
            return _resize_worksheet_reference(base, start, (height, width), materialize=materialize)
        except (IndexError, KeyError, TypeError) as exc:
            raise CalculationBlocked("OFFSET has no source binding for the selected coordinate") from exc
    if len(base.start) == 2:
        start = (base.start[0] + row_delta, base.start[1] + col_delta)
        result = LogicalReference(base.data, start, (height, width), (height, width))
    elif len(base.start) == 1:
        horizontal = base_height == 1 and base_width > 1
        varying, fixed = (col_delta, row_delta) if horizontal else (row_delta, col_delta)
        size, perpendicular = (width, height) if horizontal else (height, width)
        if fixed or perpendicular != 1:
            raise CalculationBlocked("OFFSET cannot resolve an unbound worksheet axis")
        result = LogicalReference(base.data, (base.start[0] + varying,), (size,), (height, width))
    elif (row_delta, col_delta, height, width) == (0, 0, 1, 1):
        result = logical_reference([base.data], (0,), (1,), (1, 1))
    else:
        raise CalculationBlocked("OFFSET has no source binding for the selected coordinate")
    if any(index < 0 for index in result.start):
        raise CalculationBlocked("OFFSET has an unverified negative logical index")
    try:
        _reference_values(result)
    except (IndexError, KeyError, TypeError) as exc:
        raise CalculationBlocked("OFFSET has no source binding for the selected coordinate") from exc
    return result


def lookup_name(values: dict[str, Any], name: str, *, criteria: bool = False, index_metrics=None) -> Any:
    names = values.get("__names__", {})
    if not isinstance(name, str) or not isinstance(names, dict):
        raise CalculationBlocked(f"dynamic source name is not mapped: {name!r}")
    key = name.casefold()
    cache = None if criteria else values.get("__lookup_cache__")
    if cache is not None and key in cache:
        return cache[key]
    binding = names.get(key)
    if not isinstance(binding, dict):
        raise CalculationBlocked(f"dynamic source name is not mapped: {name!r}")
    kind = binding.get("kind")
    if kind == "variable":
        variable_id = binding.get("variable_id")
        if not isinstance(variable_id, str) or variable_id not in values:
            raise CalculationBlocked(f"dynamic source name has no logical variable: {name!r}")
        if _SOURCE_READS.get() is not None:
            _record_slot(values, variable_id, ())
        return values[variable_id]
    if kind == "coordinate":
        variable_id, indices = binding.get("variable_id"), binding.get("indices")
        if not isinstance(variable_id, str) or not isinstance(indices, list):
            raise CalculationBlocked(f"dynamic source name has an invalid logical coordinate: {name!r}")
        return at(values, variable_id, indices)
    if kind == "source_literal":
        address = binding.get("address")
        if not isinstance(address, str):
            raise CalculationBlocked(f"dynamic source name has no declared source address: {name!r}")
        return source_literal(values, address)
    index_names = values.get("__lookup_index_names__")
    index_keys = cache is not None and (index_names is None or key in index_names)
    if kind == "vector":
        items = binding.get("items", [])
        if criteria and binding.get("criteria_verified"):
            return CriteriaRange(tuple(binding["criteria_shape"]),
                                 lambda position: _binding_item(values, items[position], criteria=True))
        if index_metrics is None:
            result = [_binding_item(values, item) for item in items]
        else:
            result = []
            for item in items:
                index_metrics.index_reads += 1
                result.append(_binding_item(values, item))
        if not index_keys:
            return result
        result = _IndexedKeys.prepare(result)
    elif kind == "table":
        columns = binding.get("columns", {})
        if not isinstance(columns, dict):
            raise CalculationBlocked(f"dynamic source table has invalid columns: {name!r}")
        if index_keys:
            index_keys = all(_captured_lookup_item(values, item) for item in columns.get("1", ()))
        result = ColumnOverlayTable(
            row_count=binding.get("row_count", 0),
            column_count=binding.get("column_count", 0),
            columns={int(column): items for column, items in columns.items()},
            resolve_item=lambda item: _binding_item(values, item, criteria=criteria),
            index_keys=index_keys,
        )
    else:
        raise CalculationBlocked(f"dynamic source name is unsupported in the saved scope: {name!r}")
    if cache is not None:
        cache[key] = result
    return result


def _captured_lookup_item(values, item):
    # Inspect stored slots only. Indexing must not force a pending or unavailable key.
    try:
        indices = tuple(item.get("indices", ()))
        if "variable_id" in item:
            value = _nested_at(values[item["variable_id"]], indices)
        elif "adapter_metadata_group" in item:
            value = _nested_at(values["__adapter_metadata__"][item["adapter_metadata_group"]], indices)
        else:
            value = values["__source_values__"][item.get("address") or item["missing_address"]]
    except (KeyError, IndexError, TypeError):
        return False
    return not isinstance(value, (MissingSourceValue, PendingFormula))


def prepare_lookup_cache(values: dict[str, Any], formula_cells: Iterable[dict[str, Any]]) -> None:
    """Index only named keys the selected driver cannot change during this request."""
    written = {cell["variable_id"] for cell in formula_cells}
    stable = set()
    for name, binding in values["__names__"].items():
        kind = binding.get("kind")
        if kind == "vector":
            items = binding.get("items", [])
        elif kind == "table":
            items = binding.get("columns", {}).get("1", [])
        else:
            continue
        if items and all(item.get("variable_id") not in written for item in items):
            stable.add(name)
    values["__lookup_index_names__"] = stable
    values["__lookup_cache__"] = {}


def source_literal(values: dict[str, Any], address: str) -> Any:
    """Read one source-declared metadata literal without adding a model variable."""
    source_values = values.get("__source_values__", {})
    if not isinstance(address, str) or not isinstance(source_values, dict):
        raise CalculationBlocked("source metadata literal has an invalid address ledger")
    _record_source(address)
    return literal(source_values.get(address, MissingSourceValue(address)))


def adapter_metadata(values: dict[str, Any], group_id: str, indices: tuple[int, ...]) -> Any:
    """Read a source-bound metadata slot by logical group/index, never by cell address."""
    groups = values.get("__adapter_metadata__", {})
    if not isinstance(group_id, str) or not isinstance(groups, dict) or group_id not in groups:
        raise CalculationBlocked(f"adapter metadata group is missing: {group_id!r}")
    value = groups[group_id]
    if _SOURCE_READS.get() is not None:
        _record_slot(values, group_id, indices)
    for index in indices:
        if not isinstance(index, int) or isinstance(index, bool):
            raise CalculationBlocked(f"adapter metadata index is invalid: {index!r}")
        try:
            value = value[index]
        except (IndexError, KeyError, TypeError) as exc:
            raise CalculationBlocked(f"adapter metadata index is outside {group_id}: {index}") from exc
    return literal(value)


def adapter_metadata_reference(values: dict[str, Any], group_id: str, start: tuple[int, ...],
                               shape: tuple[int, ...],
                               source_shape: tuple[int, int] | None = None) -> LogicalReference:
    groups = values.get("__adapter_metadata__", {})
    if not isinstance(groups, dict) or group_id not in groups:
        raise CalculationBlocked(f"adapter metadata group is missing: {group_id!r}")
    return logical_reference(groups[group_id], start, shape, source_shape)


def _binding_item(values: dict[str, Any], item: dict[str, Any], *, criteria: bool = False) -> Any:
    if criteria and item.get("criteria_blank"):
        return None
    metadata_group = item.get("adapter_metadata_group")
    if isinstance(metadata_group, str):
        indices = item.get("indices", [])
        if not isinstance(indices, list):
            raise CalculationBlocked(f"named table metadata binding is invalid: {metadata_group}")
        return adapter_metadata(values, metadata_group, tuple(indices))
    variable_id = item.get("variable_id")
    if isinstance(variable_id, str):
        indices = item.get("indices", [])
        if not isinstance(indices, list) or variable_id not in values:
            raise CalculationBlocked(f"named table variable binding is invalid: {variable_id}")
        return at(values, variable_id, indices)
    address = item.get("address") or item.get("missing_address")
    if not isinstance(address, str):
        raise CalculationBlocked("named table cell binding has no logical variable or source address")
    return source_literal(values, address)


def at(values: dict[str, Any], variable_id: str, indices: Iterable[int]) -> Any:
    if variable_id not in values:
        raise CalculationBlocked(f"logical variable is missing: {variable_id}")
    value = values[variable_id]
    if _SOURCE_READS.get() is not None:
        indices = tuple(indices)
        _record_slot(values, variable_id, indices)
    for index in indices:
        if not isinstance(index, int) or isinstance(index, bool):
            raise CalculationBlocked(f"logical index is invalid for {variable_id}: {index!r}")
        try:
            value = value[index]
        except (IndexError, KeyError, TypeError) as exc:
            raise CalculationBlocked(f"logical index is outside {variable_id}: {index}") from exc
    return literal(value)


def period_stop(values, owner, rule):
    """Apply a verified logical loop bound to the effective scalars of this request."""
    stop = rule["stop"]
    work = values.get("__period_work__")
    if work is None:
        return stop
    last = None
    if work["enabled"] and "__branches__" in values and rule["branch_hit"] is None:
        work["retention_reasons"].append("observable_branches")
    elif work["enabled"]:
        limit = rule["constant"] - rule["strict"]
        for key, (coefficient, minimum, maximum) in rule["inputs"].items():
            value = values[key]
            if (type(value) not in (int, float) or not minimum <= value <= maximum or int(value) != value):
                work["retention_reasons"].append("effective_input_outside_bound_domain")
                break
            limit += coefficient * int(value)
        else:
            last = max(rule["period_start"] - 1, min(rule["period_end"], limit))
            stop = rule["start"] + last - rule["period_start"] + 1
    work["last_required_by_group"][owner] = last
    work["processed_group_periods"] += stop - rule["start"]
    work["omitted_group_periods"] += rule["stop"] - stop
    return stop


def record_branch_hit(hits, site, mask):
    if hits is not None and mask:
        hits[site] = hits.get(site, 0) | mask


def _error(value: Any) -> bool:
    return isinstance(reference_value(value), ExcelError)


def _number(value: Any) -> float:
    if type(value) is float:
        return value
    value = reference_value(value)
    if isinstance(value, ExcelError):
        raise value
    if value is None or value == "":
        return 0.0
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    raise ExcelError("#VALUE!")


def _truth(value: Any) -> bool:
    value = reference_value(value)
    if isinstance(value, ExcelError):
        raise value
    if value is None or value == "":
        return False
    if isinstance(value, str):
        return value.casefold() not in {"false", "0", ""}
    return bool(value)


def _first_error(values: Iterable[Any]) -> ExcelError | None:
    return next((value for value in values if _error(value)), None)


def _flatten(value: Any) -> list[Any]:
    value = force(value)
    if isinstance(value, LogicalReference):
        return _reference_values(value)
    if isinstance(value, TableView):
        return [item for row in value.rows for item in row]
    if isinstance(value, (list, tuple)):
        result: list[Any] = []
        for item in value:
            result.extend(_flatten(item))
        return result
    return [literal(value)]


CONDITIONAL_AGGREGATES = frozenset({"COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIFS"})
_CRITERION_OPERATORS = {"=": op.eq, "<>": op.ne, "<": op.lt, ">": op.gt, "<=": op.le, ">=": op.ge}
_CRITERION_ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA")
_CRITERION_TEXT_RANK = {ch: index for index, ch in enumerate(
    " !\"#$%&()*,./:;?@[\\]^_`{|}~+<=>0123456789abcdefghijklmnopqrstuvwxyz")}

# These rules are also emitted into the standalone Rust and Ruby runtimes.
SUM_ACTIONS = (
    dict(zip(VALUE_KINDS, ("ignore", "number", "numeric_text", "logical", "error"), strict=True)),
    dict(zip(VALUE_KINDS, ("ignore", "number", "ignore", "ignore", "error"), strict=True)),
)
# Direct argument errors precede errors from cells in a SUM reference.
SUM_ERROR_ORDER = (False, True)
# SUMPRODUCT scans singleton blanks and errors before larger reference errors and shape errors.
PRODUCT_ERROR_ORDER = ("singleton", "reference", "shape")
COMPARISON_BLANK = {"blank": 0, "number": 0, "text": "", "logical": False}
COMPARISON_RANK = {kind: rank for rank, kind in enumerate(("number", "text", "logical"))}
COMPARE_ORDERS = {"=": (0,), "<>": (-1, 1), "<": (-1,), "<=": (-1, 0), ">": (1,), ">=": (0, 1)}
FORMAT_BLANK = ""
FORMAT_LOGICAL = ("FALSE", "TRUE")
CONDITION_TEXT = {"true": True, "false": False}
ERROR_HANDLING = {"IFERROR": None, "IFNA": "#N/A"}
TEXT_PRECISION = 15
TEXT_FIXED_LIMIT = 20
TEXT_ACCENTS = {"\u0301": 1, "\u0300": 2, "\u0302": 3}
SUPERSCRIPT_DIGITS = dict(zip("¹²³", "123", strict=True))


def caught_error(name, value, error_type=ExcelError):
    code = ERROR_HANDLING[name]
    return isinstance(value, error_type) and (code is None or code == value.code)


@dataclass(frozen=True)
class CriteriaRange:
    shape: tuple[int, int]
    read: Callable[[int], Any]
    positions: Iterable[int] | None = None
    resize: Callable[[tuple[int, int]], CriteriaRange | ExcelError] | None = None


def resize_sumif(start, resize, shape):
    height = min(shape[0], 1_048_577 - start[0])
    width = min(shape[1], 16_385 - start[1])
    area = resize((height, width))
    if shape == (height, width):
        return area

    # SUMIF ignores the part of its implied sum range outside the worksheet.
    def read(position):
        row, col = divmod(position, shape[1])
        return area.read(row * width + col) if row < height and col < width else None

    return CriteriaRange(shape, read)


def row_count(value, error_type=ExcelError):
    if isinstance(value, error_type):
        return value
    if isinstance(value, LogicalReference):
        shape = value.source_shape or value.shape
        return shape[0] if shape else 1
    if isinstance(value, CriteriaRange):
        return value.shape[0]
    if isinstance(value, ColumnOverlayTable):
        return value.row_count
    if isinstance(value, TableView):
        return len(value.rows)
    return len(value) if isinstance(value, (list, tuple)) else 1


def rows(operand):
    return row_count(force(operand))


def row_numbers(start, height, array):
    return [[row] for row in range(start, start + height)] if array and height > 1 else start


def row(operand, *, array=False):
    reference = force(operand)
    if isinstance(reference, ExcelError):
        return reference
    if not isinstance(reference, LogicalReference) or not reference.start:
        return ExcelError("#VALUE!")
    return row_numbers(reference.start[0], row_count(reference), array)


_CLOCK_TEXT = re.compile(
    r"(?:[01]?[0-9]|2[0-3]):[0-5][0-9](?::[0-5][0-9](?:\.[0-9]+)?)?"
    r"|(?:0?[1-9]|1[0-2]):[0-5][0-9](?::[0-5][0-9])? ?(?:AM|PM)", re.IGNORECASE)


def count_argument(value, *, epoch=None):
    if isinstance(value, CriteriaRange):
        height, width = value.shape
        positions = range(height * width) if value.positions is None else sorted(value.positions)
        return sum(is_number(value.read(position)) for position in positions)
    if isinstance(value, LogicalReference) and not value.shape:
        return int(is_number(reference_value(value)))
    if (matrix := _array_matrix(value)) is not None:
        return sum(is_number(literal(item)) for row in matrix for item in row)
    return int(is_number(value) or type(value) is bool or isinstance(value, str) and (
        _criterion_number(value) is not None or is_number(iso_date_serial(value, epoch))
        or _CLOCK_TEXT.fullmatch(value.strip()) is not None))


def count(*operands, epoch=None):
    return sum(count_argument(force(operand), epoch=epoch) for operand in operands)


def criteria_range_operand(name, index):
    return index % 2 == (1 if name in {"SUMIFS", "AVERAGEIFS"} else 0) or (
        index == 0 and name in {"SUMIFS", "AVERAGEIFS"})


def _argument_number(value):
    if isinstance(value, str):
        if value.isascii() and value.strip(" ") == value.strip():
            return _criterion_number(value)
        return None
    return value if type(value) in (int, float, bool) and math.isfinite(value) else None


@lru_cache(maxsize=512)
def _wildcard_pattern(text, *, character_starts=False):
    # CV2 SEARCH skips positions inside surrogate pairs but still matches UTF-16 units.
    pieces = [r"(?!(?<=[\ud800-\udbff])[\udc00-\udfff])"] if character_starts else []
    for token in re.findall(r"~(?:.|$)|.", text, re.DOTALL):
        if token == "*":
            if not pieces or pieces[-1] != ".*":
                pieces.append(".*")
        elif token == "?":
            pieces.append(".")
        elif token != "~":
            pieces.append(re.escape(token[-1]))
    return re.compile("".join(pieces), re.DOTALL)


def criterion_matcher(criterion, error_type=ExcelError):
    """Compile a worksheet criterion once before scanning its range."""
    operator = "="
    if isinstance(criterion, str):
        prefix = next((token for token in ("<=", ">=", "<>", "<", ">", "=")
                       if criterion.startswith(token)), "")
        if prefix:
            operator, criterion = prefix, criterion[len(prefix):]
        if criterion == "":
            if not prefix:
                return lambda value: value is None or value == ""
            if operator in ("=", "<>"):
                return lambda value: (value is None) == (operator == "=")
            return lambda value: False
        if (numeric := _criterion_number(criterion)) is not None:
            criterion = numeric
        elif criterion.upper() in ("TRUE", "FALSE"):
            criterion = criterion.upper() == "TRUE"
        elif criterion.upper() in _CRITERION_ERRORS:
            criterion = error_type(criterion.upper())
    elif criterion is None:
        criterion = 0

    compare = _CRITERION_OPERATORS[operator]
    other_type = operator == "<>"
    if type(criterion) in (int, float):
        def match_number(value):
            if type(value) in (int, float):
                return compare(value, criterion)
            if operator == "=" and isinstance(value, str):
                return _criterion_number(value) == criterion
            return other_type
        return match_number
    if isinstance(criterion, bool):
        return lambda value: compare(value, criterion) if isinstance(value, bool) else other_type
    if isinstance(criterion, error_type):
        if operator in ("=", "<>") or criterion.code not in _CRITERION_ERRORS:
            return lambda value: (isinstance(value, error_type) and value.code == criterion.code) != other_type
        rank = _CRITERION_ERRORS.index(criterion.code)
        return lambda value: (isinstance(value, error_type) and value.code in _CRITERION_ERRORS
                              and compare(_CRITERION_ERRORS.index(value.code), rank))
    if not isinstance(criterion, str):
        return lambda value: compare(value, criterion) if type(value) is type(criterion) else other_type
    if operator in ("=", "<>"):
        if "*" in criterion or "?" in criterion:
            pattern = _wildcard_pattern(_lookup_units(criterion))
            return lambda value: (isinstance(value, str) and bool(pattern.fullmatch(_lookup_units(value)))) != other_type
        needle = _wide_text(criterion)
        return lambda value: (isinstance(value, str) and _wide_text(value) == needle) != other_type
    ordering = _text_order(criterion)
    return lambda value: isinstance(value, str) and compare(_text_order(value), ordering)


@lru_cache(maxsize=1024)
def _narrow_character(char):
    if ord(char) > 0xFFFF:
        return char
    mapping = decomposition(char).split()
    if len(mapping) == 1 and int(mapping[0], 16) <= 0xFFFF:
        char = chr(int(mapping[0], 16))
    folded = char.casefold()
    if len(folded) == 1 and not (mapping and mapping[0] == "<compat>"):
        return folded
    lower = char.lower()
    return lower if len(lower) == 1 else char


def _narrow_text(text):
    return text.lower() if text.isascii() else _narrow_unicode_text(text)


def _ordered_marks(text):
    if not any(map(combining, text)):
        return text
    return "".join("".join(sorted(run, key=combining) if marks else run)
                   for marks, run in groupby(text, lambda char: bool(combining(char))))


@lru_cache(maxsize=2048)
def _narrow_unicode_text(text):
    # Reorder existing combining marks while preserving the number of matching units.
    return _ordered_marks("".join(char.lower() if char.isascii() else _narrow_character(char) for char in text))


_TEXT_EXPANSIONS = {
    "ß": "ss", "æ": "ae", "œ": "oe", "þ": "th", "ĳ": "ij",
    **{chr(code): normalize("NFKC", chr(code)) for code in range(0xFB00, 0xFB07)},
    **{char: normalize("NFKC", char).lower() for char in "㎏㎚㎞㎸㎹㎐㎝㎜㎩㎊㎃㎄㏑"},
    "㎡": "m²",
}
_TEXT_IGNORABLE = frozenset("\u00ad\u200c\u200d\ufeff" + "".join(map(chr, range(0xFE00, 0xFE10))))


@lru_cache(maxsize=2048)
def _wide_unicode_text(text):
    # shortcut: measured English collation mappings, extend when native evidence covers more scripts.
    result = []
    for char in text:
        if char in _TEXT_IGNORABLE:
            continue
        # Excel leaves Hangul syllables distinct from their Jamo spelling.
        if "\uac00" <= char <= "\ud7a3":
            result.append(char)
            continue
        lower = char.lower() if char == "İ" else _narrow_character(char)
        result.append(normalize("NFD", _TEXT_EXPANSIONS.get(lower, lower)))
    return _ordered_marks("".join(result))


def _wide_text(text):
    return text.lower() if text.isascii() else _wide_unicode_text(text)


@lru_cache(maxsize=2048)
def _text_order(text):
    primary, accents, punctuation = [], [], []
    for index, char in enumerate(_wide_text(text)):
        if char in "'-":
            punctuation.append((index, char))
        elif combining(char) and accents:
            accents[-1].append(TEXT_ACCENTS.get(char, ord(char)))
        else:
            rank = _CRITERION_TEXT_RANK.get(char, ord(char) - 32 if char < " " else 100 + ord(char))
            if char in SUPERSCRIPT_DIGITS:
                rank = _CRITERION_TEXT_RANK[SUPERSCRIPT_DIGITS[char]]
            primary.append(rank)
            accents.append([ord(char)] if char in SUPERSCRIPT_DIGITS else [])
    return primary, accents, punctuation


def excel_serial(value, epoch):
    if epoch is None or value is None or type(value) in (int, float, bool, str):
        return value
    if isinstance(value, dict) and "excel_datetime" in value:
        text = value["excel_datetime"]
        value = time.fromisoformat(text) if ":" in text and "-" not in text else datetime.fromisoformat(text)
    if isinstance(value, datetime):
        instant = value
    elif isinstance(value, date):
        instant = datetime.combine(value, time())
    elif isinstance(value, time):
        return (3600 * value.hour + 60 * value.minute + value.second + value.microsecond / 1_000_000) / 86400
    elif isinstance(value, timedelta):
        return value.total_seconds() / 86_400
    else:
        return value
    delta = instant - epoch
    # The Windows date system reserves a serial for Excel's fictitious 1900 leap day.
    days = delta.days - (epoch.year == 1899 and 0 < delta.days <= 60)
    fraction = (delta.seconds + delta.microseconds / 1_000_000) / 86_400
    return days + fraction if fraction else days


_ISO_CALENDAR_TEXT = re.compile(
    r"([0-9]{4}-[0-9]{2}-[0-9]{2})"
    r"(?: (24:00(?::00(?:\.0+)?)?)| ([0-9]{1,2}:[0-9]{2}(?::[0-9]{2}(?:\.[0-9]+)?)?))?"
)


def iso_date_serial(text, epoch):
    match = _ISO_CALENDAR_TEXT.fullmatch(text) if epoch is not None else None
    if match is None:
        return text
    if isinstance(epoch, str):
        epoch = datetime.fromisoformat(epoch)
    date_text, midnight, clock = match.groups()
    fictitious_day = epoch.year == 1899 and date_text == "1900-02-29"
    if fictitious_day:
        date_text = "1900-02-28"
    if clock:
        if clock[1] == ":":
            clock = "0" + clock
        date_text += " " + clock
    try:
        instant = datetime.fromisoformat(date_text)
    except ValueError:
        return text
    if instant.date() < (date(1900, 1, 1) if epoch.year == 1899 else epoch.date()):
        return text
    # Advance the serial rather than the civil date across Excel's fictitious leap day.
    return excel_serial(instant, epoch) + fictitious_day + (midnight is not None)


def reduce_criteria(name, ranges, criteria, error_type=ExcelError, *, epoch=None):
    """Reduce equal worksheet shapes, visiting sparse column positions plus implicit blanks."""
    if error := next((value for value in ranges if isinstance(value, error_type)), None):
        return error
    if not ranges or not all(isinstance(value, CriteriaRange) for value in ranges):
        return error_type("#VALUE!")
    if name == "SUMIF":
        test, amounts = ranges[0], ranges[-1]
        if test.shape != amounts.shape and amounts.resize is not None:
            amounts = amounts.resize(test.shape)
            if isinstance(amounts, error_type):
                return amounts
        ranges = [amounts, test]
    shape = ranges[0].shape
    if any(value.shape != shape for value in ranges):
        return error_type("#VALUE!")
    height, width = shape
    size = height * width
    counting = name in {"COUNTIF", "COUNTIFS"}
    tests = ranges if counting else ranges[1:]
    matches = [criterion_matcher(excel_serial(criterion, epoch), error_type) for criterion in criteria]
    if all(value.positions is not None for value in ranges):
        positions = sorted({position for value in ranges for position in value.positions})
        count = size - len(positions) if counting and all(match(None) for match in matches) else 0
    else:
        positions = range(size)
        count = 0
    total = 0.0
    result_error = None
    for position in positions:
        # Every criterion range is an input even when another criterion rejects this position.
        matched = all([match(excel_serial(value.read(position), epoch))
                       for value, match in zip(tests, matches, strict=True)])
        if matched:
            if counting:
                count += 1
            else:
                value = excel_serial(ranges[0].read(position), epoch)
                if isinstance(value, error_type):
                    result_error = result_error or value
                elif type(value) in (int, float):
                    total += value
                    count += 1
    if result_error is not None:
        return result_error
    if name == "AVERAGEIFS":
        return total / count if count else error_type("#DIV/0!")
    return count if counting else total


def conditional_aggregate(name, *operands, epoch=None):
    ranges, criteria = [], []
    for index, operand in enumerate(operands):
        value = force(operand)
        if criteria_range_operand(name, index):
            if isinstance(value, ColumnOverlayTable):
                height, width = value.row_count, value.column_count
                def read(position, table=value, width=width):
                    row, col = divmod(position, width)
                    return table.cell(col + 1, row)
                value = CriteriaRange((height, width), read)
            elif isinstance(value, TableView):
                height, width = len(value.rows), len(value.rows[0]) if value.rows else 0
                def read(position, rows=value.rows, width=width):
                    row, col = divmod(position, width)
                    return literal(rows[row][col])
                value = CriteriaRange((height, width), read)
            elif isinstance(value, LogicalReference):
                height, width = value.source_shape or (1, 1)
                if value.read_cell is not None:
                    row, col = value.start
                    def read(position, ref=value, row=row, col=col, width=width):
                        return literal(ref.read_cell(row + position // width, col + position % width))
                else:
                    items = _reference_values(value)
                    read = items.__getitem__
                value = CriteriaRange((height, width), read)
            ranges.append(value)
        else:
            criteria.append(reference_value(value))
    return reduce_criteria(name, ranges, criteria, epoch=datetime.fromisoformat(epoch) if epoch else None)


def reference_argument(value: Any, source_shape: tuple[int, int] | None = None, *,
                       preserve_vector: bool = False) -> Any:
    if isinstance(value, LogicalReference):
        if value.source_shape is None and source_shape is not None:
            return replace(value, source_shape=source_shape)
        return value
    if isinstance(value, (TableView, ColumnOverlayTable, CriteriaRange)):
        return value
    if isinstance(value, (tuple, list)):
        # MATCH keeps the original keyed vector for indexed lookup.
        return value if preserve_vector and isinstance(value, _IndexedKeys) else TableView((tuple(value),))
    return logical_reference(value, (), ())


def _array_matrix(value):
    if isinstance(value, LogicalReference):
        if not value.shape:
            return None
        flat = _reference_values(value)
        rows, cols = _aggregate_shape(value, len(flat))
        return [flat[row * cols:(row + 1) * cols] for row in range(rows)]
    if isinstance(value, TableView):
        return value.rows
    if isinstance(value, ColumnOverlayTable):
        return list(_overlay_rows(value))
    if isinstance(value, _IndexedKeys):
        return [value]
    if isinstance(value, (list, tuple)):
        return [row if isinstance(row, (list, tuple)) else [row] for row in value]
    return None


def _broadcast_at(matrix, row, col):
    return matrix[0 if len(matrix) == 1 else row][0 if len(matrix[0]) == 1 else col]


def fit_array(value, rows, columns, *, error_type=ExcelError):
    """Distribute a CSE result over its declared cells in worksheet order."""
    matrix = _array_matrix(value)
    if matrix is None:
        matrix = [[reference_value(value)]]
    result = []
    for row in range(rows):
        items = []
        for col in range(columns):
            try:
                item = _broadcast_at(matrix, row, col)
            except IndexError:
                item = error_type("#N/A")
            items.append(0 if item is None else item)
        result.append(items)
    return result


def array_binary_values(operator, left, right, apply, error_type=ExcelError):
    """Broadcast singleton axes and fill uncovered array positions with #N/A."""
    if not left or not right or not left[0] or not right[0]:
        return error_type("#VALUE!")
    result = []
    for row in range(max(len(left), len(right))):
        items = []
        for col in range(max(len(left[0]), len(right[0]))):
            try:
                a, b = _broadcast_at(left, row, col), _broadcast_at(right, row, col)
            except IndexError:
                items.append(error_type("#N/A"))
            else:
                items.append(apply(operator, a, b))
        result.append(items)
    return result


def array_compare(operator, a, b, error_type=ExcelError, *, epoch=None):
    if (error := operand_error(a, b, error_type)) is not None:
        return error
    if epoch is not None and (isinstance(a, (date, time, dict)) or isinstance(b, (date, time, dict))):
        calendar = datetime.fromisoformat(epoch) if isinstance(epoch, str) else epoch
        a, b = excel_serial(a, calendar), excel_serial(b, calendar)
    if a is None:
        a = COMPARISON_BLANK.get(value_kind(b, error_type), 0)
    if b is None:
        b = COMPARISON_BLANK.get(value_kind(a, error_type), 0)

    def key(value):
        if (rank := COMPARISON_RANK.get(value_kind(value, error_type))) is not None:
            return rank, value
        if isinstance(value, date):
            return 3, value.isoformat()
        if isinstance(value, dict) and "excel_datetime" in value:
            return 3, value["excel_datetime"]
        return 4, str(value)

    if isinstance(a, str) and isinstance(b, str):
        transform = _wide_text if operator in {"=", "<>"} else _text_order
        return _COMPARISONS[operator](transform(a), transform(b))
    return _COMPARISONS[operator](key(a), key(b))


def _aggregate_arithmetic_operand(value: Any, *, numeric: bool, epoch=None) -> Any:
    if numeric and isinstance(value, str):
        return iso_date_serial(value, epoch)
    return value


def _numeric_text_value(value: str) -> Any:
    try:
        return _aggregate_text_number(value)
    except ValueError:
        return ExcelError("#VALUE!")


_ORDER_TEST = {(0,): op.eq, (-1, 1): op.ne, (-1,): op.lt, (-1, 0): op.le, (1,): op.gt, (0, 1): op.ge}
_COMPARISONS = {operator: _ORDER_TEST[orders] for operator, orders in COMPARE_ORDERS.items()}


def binary(operator: str, left: Callable[[], Any], right: Callable[[], Any], *, epoch=None, legacy_concat=False,
           legacy_coercion=False) -> Any:
    # Both operands are precedents, even when IFERROR will handle the left error.
    return binary_values(operator, _error_handler_value(force(left)), _error_handler_value(force(right)),
                         epoch=epoch, legacy_concat=legacy_concat, legacy_coercion=legacy_coercion)


def aggregate_binary(operator: str, left: Callable[[], Any], right: Callable[[], Any], *,
                     epoch=None, compare_singletons=False, legacy_concat=False) -> Any:
    numeric = operator != "&" and operator not in _COMPARISONS
    a, b = force(left), force(right)

    def apply(operator, first, second):
        return binary_values(operator, _aggregate_arithmetic_operand(first, numeric=numeric, epoch=epoch),
                             _aggregate_arithmetic_operand(second, numeric=numeric, epoch=epoch),
                             legacy_concat=legacy_concat)

    first, second = _array_matrix(a), _array_matrix(b)
    if first is not None or second is not None:
        return array_binary_values(
            operator, [[reference_value(a)]] if first is None else first,
            [[reference_value(b)]] if second is None else second,
            partial(array_compare, epoch=epoch) if operator in _COMPARISONS else apply,
        )
    if compare_singletons:
        return array_compare(operator, _error_handler_value(a), _error_handler_value(b), epoch=epoch)
    return apply(operator, _error_handler_value(a), _error_handler_value(b))


def binary_values(operator: str, a: Any, b: Any, *, epoch=None, legacy_concat=False, legacy_coercion=False,
                  error_type=ExcelError) -> Any:
    if legacy_coercion or operator == "&":
        if (error := operand_error(a, b, error_type)) is not None:
            return error
    if operator == "&":
        if legacy_concat:
            return ("" if a is None else str(a)) + ("" if b is None else str(b))
        return _excel_text(a) + _excel_text(b)
    try:
        if operator in _COMPARISONS:
            return array_compare(operator, a, b, error_type)
        if epoch is not None and operator in {"+", "-"}:
            a = iso_date_serial(a, epoch) if isinstance(a, str) else a
            b = iso_date_serial(b, epoch) if isinstance(b, str) else b
        return numeric_binary(operator, a, b, error_type, legacy_number=_number if legacy_coercion else None)
    except ExcelError as exc:
        return error_type(exc.code)
    except (OverflowError, ValueError):
        return error_type("#NUM!")


def once(cache, key, compute):
    if key not in cache:
        value = compute()
        # A selected name can still be pending until its caller forces it.
        if not isinstance(value, (float, int, str, type(None))):
            return value
        cache[key] = value
    return cache[key]


def unary_value(operator, value, *, legacy_coercion=False, error_type=ExcelError):
    try:
        return numeric_unary(operator, value, error_type, legacy_number=_number if legacy_coercion else None)
    except ExcelError as exc:
        return error_type(exc.code)


def unary(operator: str, value: Callable[[], Any], *, legacy_coercion=False) -> Any:
    return unary_value(operator, _error_handler_value(force(value)), legacy_coercion=legacy_coercion)


def aggregate_unary(operator: str, value: Callable[[], Any], *, preserve_blank=False) -> Any:
    item = force(value)

    def apply(value):
        if operator == "+" and not isinstance(value, (list, tuple, TableView, ColumnOverlayTable)):
            return 0 if value is None and not preserve_blank else value
        coerced = _aggregate_arithmetic_operand(value, numeric=operator != "+")
        return unary(operator, lambda: coerced)

    if (matrix := _array_matrix(item)) is not None:
        return [[apply(value) for value in row] for row in matrix]
    return apply(_error_handler_value(item))


def _numeric_arguments(values, error_type):
    numbers = []
    for value in values:
        if isinstance(value, error_type):
            return value
        try:
            number = _aggregate_text_number(value) if isinstance(value, str) else float(0 if value is None else value)
        except (OverflowError, TypeError, ValueError):
            return error_type("#VALUE!")
        if not math.isfinite(number):
            return error_type("#NUM!")
        numbers.append(number)
    return numbers


def round_values(value, digits, error_type=ExcelError):
    numbers = _numeric_arguments((value, digits), error_type)
    if isinstance(numbers, error_type):
        return numbers
    value, places = numbers
    places = int(places)
    if places > 323:
        return value
    if places < -308:
        return 0.0
    scaled = Decimal(str(value)).scaleb(places)
    rounded = float(scaled.to_integral_value(rounding=ROUND_HALF_UP).scaleb(-places))
    return rounded if math.isfinite(rounded) else error_type("#NUM!")


def excel_round(value, digits, *, metrics=None):
    value, digits = _error_handler_value(force(value)), _error_handler_value(force(digits))
    if metrics is not None:
        metrics.rounds += 1
    return round_values(value, digits)


def rank_values(name, items, rank, direct, error_type=ExcelError):
    if error := next((item for item in items if isinstance(item, error_type)), None):
        return error
    position = _numeric_arguments([rank], error_type)
    if isinstance(position, error_type):
        return position
    if direct:
        numbers = _numeric_arguments(items, error_type)
        if isinstance(numbers, error_type):
            return numbers
    else:
        numbers = sorted(item for item in items if type(item) in (int, float))
    k = position[0]
    if not 1 <= k <= len(numbers):
        return error_type("#NUM!")
    return numbers[int(k - 1 if name == "SMALL" else len(numbers) - k)]


def rank(name, array, position):
    value = force(array)
    direct = not isinstance(value, (LogicalReference, TableView, ColumnOverlayTable, list, tuple))
    return rank_values(name, _aggregate_items(value), _error_handler_value(force(position)), direct)


def _xirr(values, dates, guess, error_type):
    if len(values) != len(dates) or not dates:
        return error_type("#NUM!")
    flows = []
    for amount, day in zip(values, dates, strict=True):
        if isinstance(amount, bool) or isinstance(day, bool):
            return error_type("#VALUE!")
        pair = _numeric_arguments((amount, day), error_type)
        if isinstance(pair, error_type):
            return pair
        if not 0 <= pair[1] < 2958466:
            return error_type("#NUM!")
        if not flows:
            origin = int(pair[1])
        flows.append((pair[0], (int(pair[1]) - origin) / 365))
    amounts = [amount for amount, _ in flows]
    if not min(amounts) < 0 < max(amounts) or all(t == 0 for _, t in flows):
        return error_type("#NUM!")

    # Excel brackets XIRR from zero, doubling positive rates or halving the distance to -1.
    total = sum(amounts)
    positive = amounts[0] * total <= 0
    if total == 0 and amounts[0]:
        positive = guess >= 0
    if positive and guess < 0 or not positive and abs(guess) >= 1:
        return error_type("#NUM!")

    def crossed(rate):
        if amounts[0] == 0:
            # Excel bisects the initial bracket toward zero, retaining its normal tolerance.
            return True
        balance = sum(amount / (1 + rate) ** t for amount, t in flows)
        if total == 0:
            # Zero is already a root. Search in the guessed direction for the next crossing.
            return balance * amounts[0] * rate >= 0
        return balance < 0 < total or total < 0 < balance

    near, far = 0.0, guess or 0.00001
    if not positive:
        far = -abs(far)
    for _ in range(100):
        if far <= -1:
            break
        if crossed(far):
            for _ in range(100):
                mid = (near + far) / 2
                if crossed(mid):
                    far = mid
                else:
                    near = mid
                if abs(far - near) <= 1e-8 * (0.5 + abs(mid)):
                    return mid
            break
        near, far = far, (2 * far if positive else (far - 1) / 2)
    return error_type("#NUM!")


def return_rate_values(values, dates, guess, error_type=ExcelError):
    estimate = _numeric_arguments([guess], error_type)
    if isinstance(estimate, error_type):
        return estimate
    if dates is not None:
        try:
            return _xirr(values, dates, estimate[0], error_type)
        except (OverflowError, ZeroDivisionError):
            return error_type("#NUM!")
    if estimate[0] <= -1 or any(isinstance(value, error_type) for value in values):
        return error_type("#VALUE!")
    amounts = [value for value in values if type(value) in (int, float)]
    if not amounts or not min(amounts) < 0 < max(amounts):
        return error_type("#NUM!")

    # Solve discounted cash flow in log growth. A common scaling keeps distant payments finite.
    flows = [(t, amount) for t, amount in enumerate(amounts) if amount]
    growth = math.log1p(estimate[0])
    for _ in range(100):
        offset = flows[0 if growth >= 0 else -1][0]
        terms = [amount * math.exp((offset - t) * growth) for t, amount in flows]
        total = math.fsum(terms)
        if abs(total) <= 1e-14 * math.fsum(map(abs, terms)):
            return math.expm1(growth)
        slope = -math.fsum(t * term for (t, _), term in zip(flows, terms, strict=True))
        if not slope:
            break
        growth -= max(-1, min(1, total / slope))
        if growth < -37 or growth > 709:
            break
    return error_type("#NUM!")


def return_rate(values, dates=None, guess=None):
    return return_rate_values(_aggregate_items(force(values)), _aggregate_items(force(dates)) if dates else None,
                              _error_handler_value(force(guess)) if guess else 0.1)


def date_function_values(name, values, epoch, error_type=ExcelError):
    if isinstance(epoch, str):
        epoch = datetime.fromisoformat(epoch)
    windows = epoch.year == 1899
    last_serial = (date.max - epoch.date()).days
    values = _numeric_arguments(
        (iso_date_serial(value, epoch) if isinstance(value, str) else value for value in values), error_type
    )
    if isinstance(values, error_type):
        return values
    if name == "DATE":
        year, month, day = values
        if not 0 <= year < 10_000:
            return error_type("#NUM!")
        year = int(year)
        if year < 1900:
            year += 1900
        month, day = math.floor(month), math.floor(day)
        if not -32_767 <= month < 32_767:
            return error_type("#NUM!")
        # Excel uses the maximum day offset when its signed day argument overflows.
        if not -32_768 <= day <= 32_767:
            day = 32_767
        year_offset, month = divmod(month - 1, 12)
        year += year_offset
        if not (1900 if windows else 1904) <= year <= 9999:
            return error_type("#NUM!")
        # Roll days in Excel's own timeline, including the extra day in February 1900.
        serial = excel_serial(date(year, month + 1, 1), epoch) + day - 1
        return serial if 0 <= serial <= last_serial else error_type("#NUM!")
    number, = values
    if not 0 <= number < last_serial + 1:
        return error_type("#NUM!")
    # Excel extracts the date after rounding to a second, without changing the stored serial.
    serial = int(number + 0.5 / 86_400)
    if serial > last_serial:
        return error_type("#NUM!")
    if windows and serial in (0, 60):
        return 1900 if name == "YEAR" else (29 if serial == 60 else 0)
    instant = epoch.date() + timedelta(days=serial + (windows and serial < 60))
    return instant.year if name == "YEAR" else instant.day


def date_function(name, *args, epoch):
    if epoch is None:
        raise CalculationBlocked("date function is missing the workbook epoch")
    return date_function_values(name, [_error_handler_value(force(arg)) for arg in args], epoch)


def mod_values(dividend, divisor, error_type=ExcelError):
    numbers = _numeric_arguments((dividend, divisor), error_type)
    if isinstance(numbers, error_type):
        return numbers
    a, b = numbers
    return a % b if b else error_type("#DIV/0!")


def mod(dividend, divisor):
    return mod_values(reference_value(force(dividend)), reference_value(force(divisor)))


def is_number(value):
    return (type(value) in (int, float) or isinstance(value, (date, time))
            or isinstance(value, dict) and "excel_datetime" in value)


def isnumber(argument):
    value = force(argument)
    rows = _array_matrix(value)
    if rows is None:
        return is_number(reference_value(value))
    return [[is_number(item) for item in row] for row in rows]


def index_window(shape, row, column=(), *, error_type=ExcelError):
    height, width = shape
    numbers = _numeric_arguments((row, *column), error_type)
    if isinstance(numbers, error_type):
        return numbers
    # Excel INDEX selectors use absolute tolerances near zero and the next positive integer.
    if any(number < -2 ** -23 for number in numbers):
        return error_type("#VALUE!")
    r, *cols = (int(number + 2.3853e-7) for number in numbers)
    if not cols and height == 1 and width > 1:
        r, c = 1, r
    else:
        c = cols[0] if cols else 0
    if r > height or c > width:
        return error_type("#REF!")
    # An implicit column on a singleton source produces a scalar unless row zero was requested.
    whole_axis = (not r or not c) and (shape != (1, 1) or bool(cols) or not r)
    return (max(0, r - 1), max(0, c - 1)), (1 if r else height, 1 if c else width), whole_axis


def index_selected(matrix, start, shape, *, keep_vector=False):
    row, col = start
    height, width = shape
    if shape == (1, 1) and not keep_vector:
        return matrix[row][col]
    return [list(items[col:col + width]) for items in matrix[row:row + height]]


def index(array, row, column=None, *, keep_vector=False, metrics=None, path=None):
    value = force(array)
    row_number = reference_value(force(row))
    column_number = () if column is None else (reference_value(force(column)),)
    if isinstance(value, ExcelError):
        return value
    worksheet = isinstance(value, LogicalReference) and value.read_cell is not None
    if worksheet:
        shape = value.source_shape
    elif isinstance(value, ColumnOverlayTable):
        shape = (value.row_count, value.column_count)
    else:
        matrix = _array_matrix(value)
        if matrix is None:
            matrix = [[reference_value(value)]]
        shape = (len(matrix), len(matrix[0]) if matrix else 0)
    selection = index_window(shape, row_number, column_number)
    if isinstance(selection, ExcelError):
        return selection
    start, size, whole_axis = selection
    if path is not None:
        path.append(["INDEX", *start, *size, _lookup_origin(value)])
    if worksheet:
        anchor = (value.start[0] + start[0], value.start[1] + start[1])
        scalar = size == (1, 1)
        read, read_column = value.read_cell, value.read_column
        if value.read_index_cell is not None:
            if scalar:
                read = value.read_index_cell
            else:
                # Count the selected cells lazily, keeping range reads outside the scalar cache.
                read = partial(value.read_index_cell, reuse=False)
                read_column = value.read_index_column
        reference = _worksheet_reference(
            value.sheet,
            anchor,
            size,
            read,
            scalar=scalar,
            read_column=read_column,
            criteria_range=value.criteria_range,
            indexed=True,
            read_index_cell=value.read_index_cell,
            read_index_column=value.read_index_column,
        )
        return _track_selection_reads(reference, path, "INDEX") if path is not None else reference
    if isinstance(value, ColumnOverlayTable):
        def read_named_cell(row, column):
            if metrics is not None:
                metrics.index_reads += 1
            return value.cell(column, row - 1)

        reference = _worksheet_reference(
            None,
            (start[0] + 1, start[1] + 1),
            size,
            read_named_cell,
            scalar=size == (1, 1),
            indexed=True,
        )
        return _track_selection_reads(reference, path, "INDEX") if path is not None else reference
    if isinstance(value, (LogicalReference, TableView)):
        return _worksheet_reference(None, (start[0] + 1, start[1] + 1), size,
                                    lambda r, c: matrix[r - 1][c - 1], scalar=size == (1, 1), indexed=True)
    return index_selected(matrix, start, size, keep_vector=keep_vector and whole_axis)


def formula_result(value, *, array_formula=False):
    if isinstance(value, IndexedReference):
        if value.shape:
            return [[0 if item is None else item for item in row] for row in _array_matrix(value)]
        scalar = reference_value(value)
        return 0 if scalar is None else scalar
    if (not array_formula and isinstance(value, LogicalReference)
            and value.shape and value.source_shape == (1, 1)):
        scalar = _reference_values(value)[0]
        return 0 if scalar is None else scalar
    return reference_value(value)


def pv(rate, periods, payment):
    """Present value of level payments in arrears with zero terminal balance."""
    try:
        numbers = []
        error = None
        for arg in (rate, periods, payment):
            try:
                value = force(arg)
                if type(value) is not float:
                    value = _error_handler_value(value)
                    value = _number(_numeric_text_value(value) if isinstance(value, str) else value)
                numbers.append(value)
            except ExcelError as exc:
                # Resolve the remaining active inputs before publishing the first error.
                error = error or exc
        if error is not None:
            return error
        r, n, p = numbers
        if r == -1 and n:
            return ExcelError("#DIV/0!")
        if r <= -1:
            return ExcelError("#NUM!")
        return -p * n if not r else p * math.expm1(-n * math.log1p(r)) / r
    except (OverflowError, ValueError):
        return ExcelError("#NUM!")


def if_condition(value, error_type=ExcelError):
    if isinstance(value, str):
        return CONDITION_TEXT.get(value.casefold(), error_type("#VALUE!"))
    number = operator_number(value, error_type)
    return number if isinstance(number, error_type) else number != 0


def if_result(value):
    if isinstance(value, LogicalReference) and not value.shape:
        value = reference_value(value)
    return 0 if value is None else value


def array_if(
    conditions,
    branch,
    record,
    error_type=ExcelError,
    *,
    arm_shape=(1, 1),
    observe=None,
    witness=None,
):
    tests = [[if_condition(item, error_type) for item in row] for row in conditions]
    selected = {test for row in tests for test in row if isinstance(test, bool)}
    record((1 if True in selected else 0) | (2 if False in selected else 0))
    choices = [] if observe is not None else None
    if observe is not None:
        observe(choices)

    # Keep worksheet arms lazy until the corresponding condition chooses a coordinate.
    def arm(selected):
        value = branch(selected)
        if isinstance(value, LogicalReference) and value.read_cell is not None:
            return value.source_shape, lambda r, c: value.read_cell(value.start[0] + r, value.start[1] + c)
        matrix = _array_matrix(value)
        if matrix is None:
            matrix = [[reference_value(value)]]
        height, width = len(matrix), len(matrix[0])
        if witness is not None and (height, width) != (1, 1):
            number = "1" if selected else "2"
            if witness["arms"][number]:
                witness.setdefault("unverified_arms", []).append(number)
        return (height, width), lambda r, c: matrix[r][c]

    arms = {key: arm(key) for key in (True, False) if key in selected}
    shapes = [(len(tests), len(tests[0])), arm_shape, *(shape for shape, _ in arms.values())]

    def choose(row, col):
        try:
            test = _broadcast_at(tests, row, col)
        except IndexError:
            test = error_type("#N/A")
        if choices is not None:
            choices[row].append(1 if test is True else 2 if test is False else 0)
        if isinstance(test, error_type):
            return test
        (height, width), read = arms[test]
        source_row, source_col = 0 if height == 1 else row, 0 if width == 1 else col
        if source_row >= height or source_col >= width:
            return error_type("#N/A")
        if witness is None:
            item = read(source_row, source_col)
        else:
            reads = witness["arms"]["1" if test else "2"]
            first = len(reads)
            item = read(source_row, source_col)
            coordinates = reads[first:]
            if not coordinates and (height, width) == (1, 1):
                # A materialized scalar also feeds every output that broadcasts it.
                coordinates = reads[:first]
            if coordinates:
                witness["elements"].append([row + 1, col + 1, coordinates])
        return 0 if item is None else item

    height, width = map(max, zip(*shapes))
    if choices is not None:
        choices.extend([] for _ in range(height))
    return [[choose(row, col) for col in range(width)] for row in range(height)]


def _conditional_arm_value(witness, number, read, *args, **kwargs):
    if witness is None:
        return read(*args, **kwargs)
    reads = witness["arms"].setdefault(str(number), [])
    return _track_reference_reads(_read_with_observer(reads, read, *args, **kwargs), reads)


def excel_if(
    test: Callable[[], Any],
    yes: Callable[[], Any],
    no: Callable[[], Any],
    *,
    hits=None,
    site=None,
    arm_shape=(1, 1),
    path=None,
) -> Any:
    def record(mask):
        record_branch_hit(hits, site, mask)

    witness = {"predicate": [], "arms": {}, "elements": []} if path is not None else None

    def branch(selected):
        operand = yes if selected else no
        return _conditional_arm_value(witness, 1 if selected else 2, force, operand)

    predicate = begin_source_reads() if witness is not None else None
    try:
        try:
            condition = force(test)
            if isinstance(condition, LogicalReference) and condition.source_shape == (1, 1):
                condition = _error_handler_value(condition)
            matrix = _array_matrix(condition)
            if matrix is None:
                selected = if_condition(reference_value(condition))
        finally:
            if predicate is not None:
                witness["predicate"] = _finish_source_reads(predicate)
    except ExcelError as exc:
        if path is not None:
            path.append(["IF", 0, witness])
        return exc
    try:
        if matrix is not None:
            observe = None if path is None else lambda arms: path.append(["IF", arms, witness])
            return array_if(
                matrix, branch, record, arm_shape=arm_shape, observe=observe, witness=witness
            )
        if path is not None:
            path.append(
                ["IF", 0 if isinstance(selected, ExcelError) else 1 if selected else 2, witness]
            )
        if isinstance(selected, ExcelError):
            return selected
        record(1 if selected else 2)
        return branch(selected) if witness is not None else force(yes if selected else no)
    except ExcelError as exc:
        return exc


def _error_handler_value(value: Any) -> Any:
    if isinstance(value, LogicalReference) and value.shape and math.prod(value.shape) == 1:
        return _reference_values(value)[0]
    return reference_value(value)


def is_singleton_matrix(value):
    return (isinstance(value, (tuple, list)) and len(value) == 1
            and isinstance(value[0], (tuple, list)) and len(value[0]) == 1)


def _match_branch_value(value, array):
    if isinstance(value, LogicalReference) and math.prod(value.shape) == 1:
        value = _error_handler_value(value)
    if array and not isinstance(value, (LogicalReference, TableView, ColumnOverlayTable, list, tuple)):
        return [[value]]
    return value


def _excel_error_handler(
    name,
    value: Callable[[], Any],
    fallback: Callable[[], Any],
    *,
    hits=None,
    site=None,
    aggregate_operand=False,
    match_vector=False,
    preserve_blank=False,
    path=None,
    witness=None,
) -> Any:
    array = False
    if path is not None and witness is None:
        witness = {"predicate": [], "arms": {}, "elements": []}
    capture = begin_source_reads() if witness is not None else None
    try:
        result = force(value)
        array = match_vector and is_singleton_matrix(result)
        tested = (result[0][0] if array else
                  _aggregate_branch_value(result, preserve_blank=preserve_blank) if aggregate_operand else
                  _error_handler_value(result))
    except ExcelError as exc:
        result = tested = exc
    finally:
        if capture is not None:
            witness["predicate"].extend(_finish_source_reads(capture))
    failed = caught_error(name, tested)
    if path is not None:
        path.append([name, 2 if failed else 1, witness])
    record_branch_hit(hits, site, 2 if failed else 1)
    if witness is not None:

        def selected(result):
            if aggregate_operand:
                return _aggregate_branch_value(result, preserve_blank=preserve_blank)
            return _match_branch_value(result, array) if match_vector else result

        if not failed and aggregate_operand:
            return tested
        if failed:
            return _conditional_arm_value(witness, 2, lambda: selected(force(fallback)))
        return _conditional_arm_value(witness, 1, selected, result)
    if failed:
        result = force(fallback)
        if aggregate_operand:
            return _aggregate_branch_value(result, preserve_blank=preserve_blank)
    elif aggregate_operand:
        return tested
    return _match_branch_value(result, array) if match_vector else result


excel_iferror = partial(_excel_error_handler, "IFERROR")
excel_ifna = partial(_excel_error_handler, "IFNA")


def _aggregate_branch_value(value: Any, *, preserve_blank=False) -> Any:
    if isinstance(value, LogicalReference) and (not value.shape or math.prod(value.shape) == 1):
        item = _error_handler_value(value)
    elif isinstance(value, ColumnOverlayTable) and value.row_count == value.column_count == 1:
        item = value.cell(1, 0)
    else:
        rows = value.rows if isinstance(value, TableView) else value
        if not (isinstance(rows, (tuple, list)) and len(rows) == 1
                and isinstance(rows[0], (tuple, list)) and len(rows[0]) == 1):
            return value
        item = rows[0][0]
    return 0 if item is None and not preserve_blank else item


def record_array_reads(witness, rows, reads):
    # The range readers return cells in worksheet order. Reads from operand setup
    # or an opaque materializer cannot supply a coordinate for each result element.
    if len(reads) == sum(map(len, rows)):
        addresses = iter(reads)
        witness["elements"].extend(
            [r, c, [next(addresses)]]
            for r, row in enumerate(rows, 1)
            for c in range(1, len(row) + 1)
        )


def array_error_values(
    name, rows, fallback, error_type=ExcelError, *, consumer, path=None, witness=None
):
    def catches(item):
        return caught_error(name, item, error_type)

    caught = next((item for row in rows for item in row if catches(item)), None)
    choices = [] if path is not None else None
    if path is not None:
        path.append([name, choices, witness])
    replacement = fallback() if caught is not None else None
    if isinstance(replacement, (LogicalReference, TableView, ColumnOverlayTable, CriteriaRange, list, tuple)):
        raise CalculationBlocked(f"{consumer} error replacement must be a scalar")
    if choices is None:
        return [
            [replacement if catches(item) else 0 if item is None else item for item in row]
            for row in rows
        ], caught

    result = []
    for row in rows:
        arms, values = [], []
        for item in row:
            replace = catches(item)
            arms.append(2 if replace else 1)
            values.append(replacement if replace else 0 if item is None else item)
        choices.append(arms)
        result.append(values)
    return result, caught


def _array_error_range(name, value, fallback, *, consumer, hits, site, path):
    witness = {"predicate": [], "arms": {}, "elements": []} if path is not None else None
    try:
        result = (
            force(value)
            if witness is None
            else _read_with_observer(witness["predicate"], force, value)
        )
    except ExcelError as error:
        if consumer == "COUNT":
            raise
        result = error
    if witness is None:
        rows = _array_matrix(result)
    else:
        addresses = []
        rows = _read_with_observer(addresses, _array_matrix, result)
        witness["predicate"].extend(addresses)
        if rows is not None:
            record_array_reads(witness, rows, addresses)
    if consumer != "COUNT" and (rows is None or is_singleton_matrix(rows)):
        return _excel_error_handler(
            name,
            result,
            fallback,
            hits=hits,
            site=site,
            aggregate_operand=True,
            path=path,
            witness=witness,
        )

    def replace_error():
        return _aggregate_branch_value(force(fallback))

    result, caught = array_error_values(
        name,
        rows,
        lambda: _conditional_arm_value(witness, 2, replace_error),
        consumer=consumer,
        path=path,
        witness=witness,
    )
    record_branch_hit(hits, site, 2 if caught is not None else 1)
    return result


def array_error_range(name, value, fallback, *, hits=None, site=None, path=None):
    return _array_error_range(
        name, value, fallback, consumer="CSE OFFSET", hits=hits, site=site, path=path
    )


def count_error_range(name, value, fallback, *, hits=None, site=None, path=None):
    return _array_error_range(
        name, value, fallback, consumer="COUNT", hits=hits, site=site, path=path
    )


def _aggregate_items(value: Any) -> list[Any]:
    if isinstance(value, ColumnOverlayTable):
        return [item for row in _overlay_rows(value) for item in row]
    return _flatten(value)


def _overlay_rows(value: ColumnOverlayTable):
    return zip(*(value.column(i) for i in range(1, value.column_count + 1)))


def _aggregate(reducer, values: Iterable[Callable[[], Any]], *, empty=0) -> Any:
    numbers = []
    direct_error = None
    reference_error = None
    for value in map(force, values):
        if type(value) in (int, float):
            numbers.append(float(value))
            continue
        direct = not isinstance(value, (LogicalReference, TableView, ColumnOverlayTable, list, tuple))
        if isinstance(value, LogicalReference) and not value.shape:
            items = (reference_value(value),)
        else:
            items = _aggregate_items(value)
        # Read each active argument even when an earlier operand already has an Excel error.
        if direct_error is not None:
            continue
        for item in items:
            if type(item) in (int, float):
                numbers.append(float(item))
            elif isinstance(item, ExcelError):
                if direct:
                    direct_error = item
                else:
                    reference_error = reference_error or item
                break
            elif direct and isinstance(item, str):
                try:
                    numbers.append(_aggregate_text_number(item))
                except ValueError:
                    direct_error = ExcelError("#VALUE!")
            elif direct and isinstance(item, bool):
                numbers.append(float(item))
    return direct_error or reference_error or (reducer(numbers) if numbers else empty)


def sum_values(arguments, error_type=ExcelError):
    total = 0.0
    errors = {}
    for reference, items in arguments:
        if False in errors:
            continue
        for item in items:
            if type(item) in (int, float):
                total += item
                continue
            action = SUM_ACTIONS[reference].get(value_kind(item, error_type))
            if action == "ignore":
                continue
            value = operator_number(item, error_type)
            if isinstance(value, error_type):
                errors.setdefault(reference, value)
                break
            total += value
    for origin in SUM_ERROR_ORDER:
        if origin in errors:
            return errors[origin]
    return total if math.isfinite(total) else error_type("#NUM!")


def minimum(*values: Callable[[], Any]) -> Any:
    return _aggregate(min, values)


def maximum(*values: Callable[[], Any]) -> Any:
    return _aggregate(max, values)


def excel_sum(*values: Callable[[], Any], legacy=False) -> Any:
    if legacy:
        return _aggregate(sum, values)

    def arguments():
        for value in map(force, values):
            if type(value) in (float, int):
                yield False, (value,)
            elif isinstance(value, LogicalReference) and not value.shape:
                yield True, (reference_value(value),)
            else:
                reference = isinstance(value, (LogicalReference, TableView, ColumnOverlayTable, list, tuple))
                yield reference, _aggregate_items(value) if reference else (value,)

    return sum_values(arguments())


def average(*values):
    return _aggregate(lambda numbers: sum(numbers) / len(numbers), values, empty=ExcelError("#DIV/0!"))


def _vector(value: Any) -> list[Any]:
    if isinstance(value, _IndexedKeys):
        return value
    return _flatten(value)


def _aggregate_shape(value: Any, size: int) -> tuple[int, int]:
    if isinstance(value, LogicalReference):
        return value.source_shape or (value.shape if len(value.shape) == 2 else (size, 1))
    if isinstance(value, ColumnOverlayTable):
        return value.row_count, value.column_count
    rows = value.rows if isinstance(value, TableView) else value
    if isinstance(rows, (list, tuple)) and rows and isinstance(rows[0], (list, tuple)):
        return len(rows), len(rows[0])
    return size, 1


def sumproduct(*values: Callable[[], Any], legacy=False) -> Any:
    vectors, shapes = [], []
    direct_error = None
    blank_single = False
    for value in map(force, values):
        vector = _aggregate_items(value)
        vectors.append(vector)
        shapes.append(_aggregate_shape(value, len(vector)))
        if len(vector) == 1 and vector[0] is None:
            blank_single = True
        if isinstance(value, ExcelError):
            direct_error = direct_error or value
    if not vectors:
        return 0
    matching = all(shape == shapes[0] and math.prod(shape) == len(vector)
                   for shape, vector in zip(shapes, vectors, strict=True))
    if not legacy:
        return reference_sumproduct_values(math.prod(shapes[0]) if matching else None, vectors)
    if direct_error is not None:
        return direct_error
    return _sumproduct_vectors(vectors, matching, blank_single)


def reference_sumproduct(pairs, *values):
    return reference_sumproduct_values(pairs, [_aggregate_items(force(value)) for value in values])


def reference_sumproduct_values(pairs, vectors, error_type=ExcelError):
    for scan in PRODUCT_ERROR_ORDER:
        if scan == "singleton":
            for vector in vectors:
                if len(vector) == 1:
                    item = vector[0]
                    if item is None:
                        return error_type("#VALUE!")
                    if isinstance(item, error_type):
                        return item
        elif scan == "reference":
            for vector in vectors:
                for item in vector:
                    if isinstance(item, error_type):
                        return item
        elif pairs is None or any(len(vector) != pairs for vector in vectors):
            return error_type("#VALUE!")
    result = _sumproduct_vectors(vectors, True, False)
    return result if math.isfinite(result) else error_type("#NUM!")


def _sumproduct_vectors(vectors, matching, blank_single):
    if not matching:
        return _first_error(item for vector in vectors for item in vector) or ExcelError("#VALUE!")
    total = 0.0
    for row in zip(*vectors, strict=True):
        product = 1.0
        for item in row:
            if type(item) in (int, float):
                product *= item
            elif isinstance(item, ExcelError):
                return item
            else:
                product *= 0.0
        total += product
    return ExcelError("#VALUE!") if blank_single else total


def logical_reference_operand(value: Any) -> Any:
    if isinstance(value, (LogicalReference, TableView, ColumnOverlayTable, list, tuple)):
        return value
    return (value,)


def _logical(aggregate, values: Iterable[Callable[[], Any]]) -> Any:
    truth = []
    saw_error: ExcelError | None = None
    for expression in values:
        try:
            value = force(expression)
            if isinstance(value, ColumnOverlayTable):
                columns = [value.column(index) for index in range(1, value.column_count + 1)]
                value = list(zip(*columns, strict=True))
            if isinstance(value, str) and value.casefold() in {"true", "false"}:
                value = value.casefold() == "true"
            items = _flatten(value) if isinstance(value, (LogicalReference, TableView, list, tuple)) else (value,)
            for item in items:
                if isinstance(item, (int, float, ExcelError)) or isinstance(item, dict) and "excel_datetime" in item:
                    truth.append(_truth(item))
        except ExcelError as exc:
            saw_error = saw_error or exc
    return saw_error or (aggregate(truth) if truth else ExcelError("#VALUE!"))


def excel_and(*values: Callable[[], Any]) -> Any:
    return _logical(all, values)


def excel_or(*values: Callable[[], Any]) -> Any:
    return _logical(any, values)


def _utf16_units(text):
    if text.isascii():
        return text
    code = text.encode("utf-16-le", "surrogatepass")
    if len(code) == 2 * len(text):
        return text
    return "".join(chr(a | b << 8) for a, b in zip(code[::2], code[1::2]))


def _lookup_units(text):
    return _utf16_units(_narrow_text(text))


def _excel_text(value):
    if value is None:
        return FORMAT_BLANK
    if isinstance(value, bool):
        return FORMAT_LOGICAL[value]
    if type(value) in (int, float):
        text = format(value, f".{TEXT_PRECISION}g").upper()
        if "E" in text:
            fixed = format(Decimal(text), "f")
            return fixed if len(fixed.removeprefix("-")) <= TEXT_FIXED_LIMIT else text
        return "0" if text == "-0" else text
    return str(value)


def _excel_case(name, text):
    upper = name == "UPPER"
    convert, reverse = (str.upper, str.lower) if upper else (str.lower, str.upper)
    if text.isascii():
        return convert(text)
    output = []
    for char in text:
        code = ord(char)
        mapped = convert(char)
        if code > 0xFFFF or 0x2160 <= code <= 0x217F or char in "ẞΩKÅ":
            output.append(char)
        elif (char == "İ" and not upper) or (char == "ı" and upper):
            output.append("I" if upper else "i")
        elif code <= 0x017F or 0xFF21 <= code <= 0xFF5A:
            # Excel's measured Latin pairs preserve width and do not expand ligatures.
            output.append(mapped if len(mapped) == 1 and reverse(mapped) == char else char)
        elif mapped != char:
            raise CalculationBlocked(f"{name} has no verified portable casing for U+{code:04X}")
        else:
            output.append(char)
    return "".join(output)


def text_function_values(name, values, version, error_type=ExcelError):
    if error := next((value for value in values if isinstance(value, error_type)), None):
        return error
    if any(isinstance(value, (list, tuple)) for value in values):
        raise CalculationBlocked(f"{name} requires scalar operands")
    first = _excel_text(values[0])
    if name == "EXACT":
        return first == _excel_text(values[1])
    if name in {"UPPER", "LOWER"}:
        return _excel_case(name, first)
    if not name.endswith("B") and version not in (1, 2):
        raise CalculationBlocked(f"{name} does not support workbook compatibility version {version!r}")
    units = _utf16_units if version == 1 or name.endswith("B") else str
    if name in {"LEN", "LENB"}:
        return len(units(first))
    text = _excel_text(values[1])
    start_number = _argument_number(values[2]) if len(values) == 3 else 1
    if start_number is None or start_number < 1:
        return error_type("#VALUE!")
    start = int(start_number) - 1
    if name in {"FIND", "FINDB"}:
        text = units(text)
        position = text.find(units(first), start) if 0 <= start <= len(text) else -1
    else:
        folded = _narrow_text(text)
        text = _utf16_units(folded)
        code_points = name == "SEARCH" and version == 2 and len(text) != len(folded)
        if not 0 <= start < (len(folded) if code_points else len(text)):
            return error_type("#VALUE!")
        if code_points and start:
            start = len(folded[:start].encode("utf-16-le", "surrogatepass")) // 2
        query = _lookup_units(first)
        if any(mark in query for mark in "*?~"):
            found = _wildcard_pattern(query, character_starts=code_points).search(text, start)
            position = found.start() if found else -1
        else:
            position = text.find(query, start)
        if code_points and position > 0:
            position -= sum("\udc00" <= char <= "\udfff" for char in text[:position])
    return position + 1 if position >= 0 else error_type("#VALUE!")


def text_function(name, *operands, version=1, owner=None):
    values = [reference_value(force(operand)) for operand in operands]
    try:
        return text_function_values(name, values, version)
    except CalculationBlocked as exc:
        if owner is None:
            raise
        if isinstance(owner, tuple):
            sheet, row, column = owner
            letters = ""
            while column > 0:
                column, digit = divmod(column - 1, 26)
                letters = chr(65 + digit) + letters
            owner = f"{sheet}!{letters}{row}"
        raise CalculationBlocked(f"{exc} at {owner}") from exc


def exact_match(key, source, error_type=ExcelError, *, epoch=None):
    if isinstance(key, (list, tuple)):
        calendar = datetime.fromisoformat(epoch) if isinstance(epoch, str) else epoch
        if calendar is not None and not isinstance(source, _IndexedKeys):
            source = [excel_serial(item, calendar) for item in source]
        return [[exact_match(excel_serial(item, calendar), source, error_type) for item in row]
                for row in key]
    if isinstance(key, error_type):
        return key
    if key is None:
        key = 0
    wildcard = isinstance(key, str) and any(mark in key for mark in "*?~")
    if isinstance(source, _IndexedKeys) and not wildcard and type(key) in (int, float, str):
        index = source.first.get(source.normalize(key))
        return index + 1 if index is not None else error_type("#N/A")
    if isinstance(key, str):
        folded = _narrow_text(key)
        pattern = _wildcard_pattern(_utf16_units(folded)) if wildcard else None

        def matches(value):
            return isinstance(value, str) and (pattern.fullmatch(_lookup_units(value)) is not None if pattern
                                               else _narrow_text(value) == folded)
    elif type(key) in (int, float):
        def matches(value):
            return type(value) in (int, float) and value == key
    else:
        def matches(value):
            return type(value) is type(key) and value == key

    return next((i for i, value in enumerate(source, 1) if matches(value)), error_type("#N/A"))


def match_error_result(keys, error, error_type=ExcelError):
    if keys is None:
        return error
    return [[item if isinstance(item, error_type) else error for item in row] for row in keys]


def match(
    lookup: Callable[[], Any],
    values: Callable[[], Any],
    mode: Callable[[], Any] | None = None,
    *,
    epoch=None,
    path=None,
) -> Any:
    def selected(result):
        if path is not None:

            def encode(item):
                if isinstance(item, list):
                    return [encode(member) for member in item]
                return {"excel_error": item.code} if isinstance(item, ExcelError) else item

            path.append(["MATCH", encode(result), origin])
        return result

    lookup_value, candidates = force(lookup), force(values)
    origin = _lookup_origin(candidates) if path is not None else None
    keys = _array_matrix(lookup_value)
    key = reference_value(lookup_value) if keys is None else None
    if isinstance(key, ExcelError):
        return key
    if isinstance(candidates, ExcelError):
        return match_error_result(keys, candidates)
    try:
        mode_value = reference_value(force(mode)) if mode is not None else 1
        if isinstance(mode_value, str) and mode_value:
            mode_value = float(mode_value)
        match_mode = int(_number(mode_value))
    except ExcelError as exc:
        return match_error_result(keys, exc)
    except (ValueError, OverflowError):
        return match_error_result(keys, ExcelError("#VALUE!"))
    if match_mode not in (-1, 0, 1):
        return match_error_result(keys, ExcelError("#N/A"))
    if isinstance(candidates, ColumnOverlayTable):
        if candidates.row_count != 1 and candidates.column_count != 1:
            return match_error_result(keys, ExcelError("#N/A"))
        source = (candidates.column(1) if candidates.column_count == 1 else
                  [candidates.cell(col, 0) for col in range(1, candidates.column_count + 1)])
    elif isinstance(candidates, (LogicalReference, TableView, list, tuple)):
        source = _vector(candidates)
        if 1 not in _aggregate_shape(candidates, len(source)):
            return match_error_result(keys, ExcelError("#N/A"))
    else:
        return match_error_result(keys, ExcelError("#N/A"))
    if match_mode == 0 and keys is not None:
        return selected(exact_match(keys, source, epoch=epoch))
    if keys is not None:
        raise CalculationBlocked("array MATCH requires exact mode")
    if match_mode == 0:
        return selected(exact_match(key, source))
    error = _first_error([key, *source])
    if error:
        return error
    candidates = [(index, value) for index, value in enumerate(source, 1)
                  if isinstance(value, (int, float)) and not isinstance(value, bool)]
    if isinstance(key, (int, float)) and not isinstance(key, bool):
        choices = [(index, value) for index, value in candidates if value <= key] if match_mode == 1 else [
            (index, value) for index, value in candidates if value >= key]
        if not choices:
            return selected(ExcelError("#N/A"))
        return selected((max if match_mode == 1 else min)(choices, key=lambda pair: pair[1])[0])
    return selected(ExcelError("#N/A"))


def _table_rows(table: Any) -> tuple[tuple[Any, ...], ...]:
    table = literal(table)
    if _error(table):
        raise table
    if isinstance(table, TableView):
        return table.rows
    if isinstance(table, (list, tuple)) and table and isinstance(table[0], (list, tuple)):
        return tuple(tuple(row) for row in table)


def _lookup_row(keys: Iterable[Any], key: Any, approximate: bool) -> int | ExcelError:
    if not approximate:
        result = exact_match(key, keys)
        return result - 1 if isinstance(result, int) else result
    if not keys:
        return ExcelError("#N/A")
    if isinstance(keys, _IndexedKeys) and type(key) in (int, float, str, type(None)):
        if type(key) not in (int, float):
            return ExcelError("#N/A")
        index = keys.first.get(keys.normalize(key))
        if index is not None and keys[index] == key:
            return index
    if isinstance(key, (int, float)) and not isinstance(key, bool):
        numeric = [(index, candidate) for index, candidate in enumerate(keys)
                   if isinstance(candidate, (int, float)) and not isinstance(candidate, bool)]
        choices = [(index, candidate) for index, candidate in numeric if candidate <= key]
        if not choices:
            return ExcelError("#N/A")
        return max(choices, key=lambda pair: pair[1])[0]
    return ExcelError("#N/A")


def vlookup_mode(key, table, column, mode, error_type=ExcelError):
    """Coerce the VLOOKUP flag after checking typed errors in operand order."""
    if error := next((value for value in (key, table, column, mode) if isinstance(value, error_type)), None):
        return error
    if mode is None or type(mode) in (int, float, bool):
        return bool(mode)
    if isinstance(mode, str) and mode.isascii() and (flag := mode.upper()) in {"TRUE", "FALSE"}:
        return flag == "TRUE"
    return error_type("#VALUE!")


def exact_vlookup_column(value, error_type=ExcelError, *, reference=False):
    if value is None:
        return 0
    if reference and value == "":
        return None  # A referenced empty string has no return column after a successful match.
    column = _argument_number(value)
    return int(column) if column is not None else error_type("#VALUE!")


def lookup_column_reference(value):
    return value if isinstance(value, LogicalReference) else logical_reference(value, (), ())


def exact_vlookup_scalar_error(value, error_type=ExcelError):
    if value is None or _argument_number(value) is not None:
        return error_type("#N/A")
    return error_type("#VALUE!") if isinstance(value, str) else None


def vlookup_column_error(column, width, error_type=ExcelError):
    if column is None or column > width:
        return error_type("#REF!")
    if column < 1:
        return error_type("#VALUE!")
    return None


def vlookup(
    lookup: Callable[[], Any],
    table: Callable[[], Any],
    column: Callable[[], Any],
    approximate: Callable[[], Any] | None = None,
    *,
    sparse_table=False,
    path=None,
) -> Any:
    key = reference_value(force(lookup))
    if _SOURCE_READS.get() is None:
        table_value = literal(force(table))
    else:
        # Materializing a table can load values that the lookup never consumes.
        token = _SOURCE_READS.set(None)
        try:
            table_value = literal(force(table))
        finally:
            _SOURCE_READS.reset(token)
    column_operand = force(column)
    column_value = reference_value(column_operand)
    mode_value = reference_value(force(approximate)) if approximate is not None else True
    approx = vlookup_mode(key, table_value, column_value, mode_value)
    if isinstance(approx, ExcelError):
        return approx
    if approx:
        if sparse_table:
            raise CalculationBlocked("a partially bound worksheet lookup table requires exact VLOOKUP mode")
        try:
            col = int(_number(column_value))
        except ExcelError as exc:
            return exc
    else:
        column_reference = isinstance(column_operand, LogicalReference) and not column_operand.shape
        col = exact_vlookup_column(column_value, reference=column_reference)
        if isinstance(col, ExcelError):
            return col
        if (error := exact_vlookup_scalar_error(table_value)) is not None:
            return error
    if (isinstance(table_value, LogicalReference)
            and (len(table_value.shape) == 2
                 or (len(table_value.shape) == 1 and table_value.source_shape is not None))):
        if isinstance(key, ExcelError):
            return key
        data, start, shape = table_value.data, table_value.start, table_value.shape
        if len(shape) == 2:
            height, width = shape
        else:
            height, width = table_value.source_shape
            if height < 1 or width < 1 or height * width != shape[0]:
                raise CalculationBlocked("logical reference source orientation does not match its values")

        def cell(row: int, column_index: int) -> Any:
            if table_value.read_cell is not None:
                return table_value.read_cell(start[0] + row, start[1] + column_index)
            if table_value.source_slot is not None:
                indices = (
                    (start[0] + row, start[1] + column_index)
                    if len(shape) == 2
                    else (start[0] + row * width + column_index,)
                )
                return _logical_read(table_value, indices)
            if len(shape) == 2:
                return data[start[0] + row][start[1] + column_index]
            return data[start[0] + row * width + column_index]

        if approx and (error := vlookup_column_error(col, width)) is not None:
            return error
        keys = (literal(cell(row, 0)) for row in range(height))
        if approx:
            keys = list(keys)
        selected = _lookup_row(keys, key, approx)
        if isinstance(selected, ExcelError):
            if path is not None:
                path.append(["VLOOKUP", None, col, _lookup_origin(table_value)])
            return selected
        if not approx and (error := vlookup_column_error(col, width)) is not None:
            return error
        if path is not None:
            path.append(["VLOOKUP", selected, col, _lookup_origin(table_value)])
        if path is not None:
            result = observe_source_reads(
                path, "VLOOKUP_READ", lambda: reference_value(cell(selected, col - 1))
            )
        else:
            result = reference_value(cell(selected, col - 1))
        return 0 if result is None or approx and result == "" else result
    error = _first_error([key, table_value])
    if error:
        return error
    if isinstance(table_value, ColumnOverlayTable):
        try:
            if table_value.index_keys:
                keys = table_value.indexed_keys
            elif approx:
                keys = table_value.column(1)
            else:
                keys = (table_value.cell(1, row) for row in range(table_value.row_count))
            selected = _lookup_row(keys, key, approx)
            if isinstance(selected, ExcelError):
                if path is not None:
                    path.append(["VLOOKUP", None, col, _lookup_origin(table_value)])
                return selected
            if not approx and (error := vlookup_column_error(col, table_value.column_count)) is not None:
                return error
            if path is not None:
                path.append(["VLOOKUP", selected, col, _lookup_origin(table_value)])
            if path is not None:
                result = observe_source_reads(
                    path, "VLOOKUP_READ", lambda: reference_value(table_value.cell(col, selected))
                )
            else:
                result = reference_value(table_value.cell(col, selected))
            return 0 if result is None or approx and result == "" else result
        except ExcelError as exc:
            return exc
    try:
        rows = _table_rows(table_value)
    except ExcelError as exc:
        return exc
    if not rows or approx and (col < 1 or col > len(rows[0])):
        return ExcelError("#VALUE!" if not approx and col is not None and col < 1 else "#REF!")
    keys = [row[0] for row in rows]
    selected = _lookup_row(keys, key, approx)
    if isinstance(selected, ExcelError):
        if path is not None:
            path.append(["VLOOKUP", None, col, _lookup_origin(table_value)])
        return selected
    if not approx and (error := vlookup_column_error(col, len(rows[0]))) is not None:
        return error
    if path is not None:
        path.append(["VLOOKUP", selected, col, _lookup_origin(table_value)])
    if path is not None:
        result = observe_source_reads(
            path, "VLOOKUP_READ", lambda: reference_value(rows[selected][col - 1])
        )
    else:
        result = reference_value(rows[selected][col - 1])
    return 0 if result is None or approx and result == "" else result


def transpose(value: Callable[[], Any], *, aggregate_operand=False) -> Any:
    rows = force(value)
    if isinstance(rows, ExcelError):
        return rows
    if isinstance(rows, LogicalReference):
        # Excel returns zero when TRANSPOSE materializes a truly blank cell
        # reference. Keep source_values unchanged; this coercion belongs only
        # at the reference-to-array formula boundary.
        flat = [0 if item is None else item for item in _reference_values(rows)]
        if not rows.shape:
            normalized = [[flat[0]]]
        else:
            source_shape = rows.source_shape
            if source_shape is None:
                source_shape = ((len(flat), 1) if len(rows.shape) == 1 else
                                (rows.shape[0], rows.shape[1]))
            source_rows, source_columns = source_shape
            if (source_rows < 1 or source_columns < 1
                    or source_rows * source_columns != len(flat)):
                raise CalculationBlocked("logical reference source orientation does not match its values")
            normalized = [flat[row * source_columns:(row + 1) * source_columns]
                          for row in range(source_rows)]
    elif isinstance(rows, TableView):
        # A TableView contains worksheet references, just like a logical
        # reference. Excel materializes blank references as zero in TRANSPOSE.
        normalized = [[0 if item is None else item for item in row] for row in rows.rows]
    elif isinstance(rows, ColumnOverlayTable):
        if not aggregate_operand:
            raise CalculationBlocked("TRANSPOSE cannot materialize an unresolved lazy table overlay")
        normalized = [[0 if item is None else item for item in row] for row in _overlay_rows(rows)]
    elif isinstance(rows, tuple):
        normalized = [list(row) if isinstance(row, (tuple, list)) else [row] for row in rows]
    elif not isinstance(rows, list):
        # A scalar metadata reference arrives as its value, including None for a blank.
        normalized = [[0 if rows is None else rows]]
    else:
        normalized = [list(row) if isinstance(row, (list, tuple)) else [row] for row in rows]
    if not normalized:
        return []
    if any(len(row) != len(normalized[0]) for row in normalized):
        return ExcelError("#VALUE!")
    result = [list(column) for column in zip(*normalized)]
    return _aggregate_branch_value(result) if aggregate_operand else result


def indirect(value: Callable[[], Any], resolve: Callable[[str], Any], *, path=None) -> Any:
    name = reference_value(force(value))
    if _error(name):
        return name
    if not isinstance(name, str):
        return ExcelError("#REF!")
    try:
        return observe_reference(resolve(name), path, "INDIRECT")
    except (CalculationBlocked, FormulaRequired):
        raise
    except Exception:
        return ExcelError("#REF!")


def array(value: Any) -> list[Any]:
    return [force(item) for item in value]


def unsupported_reference(reference: str) -> Any:
    raise CalculationBlocked(f"active formula reference is not mapped: {reference}")


def unsupported_name(name: str) -> Any:
    raise CalculationBlocked(f"active formula name is not mapped: {name}")


def unsupported_range() -> Any:
    raise CalculationBlocked("active dynamic range was not lowered by the approved semantic plan")


_SCALAR_HELPERS = {
    "reference_value", "logical_reference", "literal", "binary", "unary", "minimum", "maximum",
    "excel_sum", "pv", "excel_if", "excel_iferror", "excel_ifna", "excel_and", "excel_or",
    "logical_reference_operand", "lookup_name", "reference_argument", "aggregate_binary", "aggregate_unary",
    "date_function", "text_function", "if_result", "excel_round",
}


def _bound_name(values, name):
    binding = values["__names__"][name.casefold()]
    if binding["kind"] != "variable":
        raise KeyError(name)
    variable_id = binding["variable_id"]
    return variable_id, values[variable_id]


def _rounding_context():
    return repr(getcontext())


def _precedents(expression):
    """Accept only scalar reads and branch writes. Reject unknown and dynamic dependencies."""
    reads, covered = [], set()
    nodes = list(ast.walk(expression))
    for node in nodes:
        if not isinstance(node, ast.Call):
            continue
        if node in covered:
            continue
        func = node.func
        if (not isinstance(func, ast.Attribute) or not isinstance(func.value, ast.Name)
                or func.value.id != "runtime" or func.attr not in _SCALAR_HELPERS):
            return None
        for keyword in node.keywords:
            if (keyword.arg == "metrics" and func.attr == "excel_round"
                    and ast.unparse(keyword.value) == "values.get('__operator_counts__')"):
                covered.update((keyword.value, keyword.value.func.value))
            elif (keyword.arg == "hits" and func.attr in {"excel_if", "excel_iferror", "excel_ifna"}
                    and ast.unparse(keyword.value) == "values.get('__branches__')"):
                covered.update((keyword.value, keyword.value.func.value))
            elif (keyword.arg == "epoch" and func.attr in {"binary", "aggregate_binary", "date_function"}
                    and ast.unparse(keyword.value) == "values.get('__criteria_epoch__')"):
                covered.update((keyword.value, keyword.value.func.value))
                reads.append("values.get('__criteria_epoch__')")
            elif (keyword.arg == "version" and func.attr == "text_function"
                    and ast.unparse(keyword.value) == "values.get('__text_compatibility_version__', 1)"):
                covered.update((keyword.value, keyword.value.func.value))
                reads.append("values.get('__text_compatibility_version__', 1)")
        if func.attr == "excel_round":
            reads.append("runtime._rounding_context()")
        if func.attr == "lookup_name":
            if (len(node.args) != 2 or node.keywords
                    or not isinstance(node.args[0], ast.Name) or node.args[0].id != "values"
                    or not isinstance(node.args[1], ast.Constant) or not isinstance(node.args[1].value, str)):
                return None
            covered.add(node.args[0])
            reads.append(f"*runtime._bound_name(values, {node.args[1].value!r})")
        elif func.attr == "logical_reference":
            if len(node.args) != 3 or node.keywords:
                return None
            target, position, shape = node.args
            if (not isinstance(shape, ast.Tuple) or shape.elts or not isinstance(position, ast.Tuple)
                    or not isinstance(target, ast.Subscript)
                    or not re.fullmatch(r"values\[refs\[\d+\]\]", ast.unparse(target))):
                return None
            covered.add(target.value)
            reads.append(ast.unparse(target) + "".join(f"[{ast.unparse(i)}]" for i in position.elts))
    if any(isinstance(node, ast.Name) and node.id == "values" and node not in covered for node in nodes):
        return None
    return tuple(dict.fromkeys(reads))


def _family_reader(body, name):
    statement = ast.parse("def formula(_shift, " + body).body[0].body[-1]
    expression = statement.body[0].value if isinstance(statement, ast.Try) else statement.value
    for call in ast.walk(expression):
        if (
            isinstance(call, ast.Call)
            and isinstance(call.func, ast.Name)
            and call.func.id == "bound_reference"
        ):
            values, key = call.args[:2]
            call.func = ast.Attribute(
                value=ast.Name(id="runtime", ctx=ast.Load()),
                attr="logical_reference",
                ctx=ast.Load(),
            )
            call.args[:2] = [ast.Subscript(value=values, slice=key, ctx=ast.Load())]
    reads = _precedents(expression)
    if not reads:
        return ""
    signature = body.partition("\n")[0]
    return f"def {name}(_shift, {signature}\n    return (" + ", ".join(reads) + ",)\n"


@lru_cache(maxsize=4096)
def _compile_family(body):
    source = "def formula(_shift, " + body + "\n" + _family_reader(body, "read")
    namespace = {"runtime": sys.modules[__name__]}
    exec(compile(source, "<checked formula family>", "exec"), namespace)
    return namespace["formula"], namespace.get("read")


_INDEX = re.compile(
    r"'[^']*'|\(i[01] [-+] (\d+)\)"
    r"|runtime\.adapter_metadata\(values, 'source\.verified_empty', \((\d+),\)\)"
)


def _family_parameters(body, *, metadata=False):
    # The emitter uses repr for text. Leave escaped and double-quoted literals untouched.
    if "\\" in body or '"' in body:
        return body, ()
    shifts = []

    def parameter(match):
        if match.lastindex is None or (match.lastindex == 2 and not metadata):
            return match[0]
        number = match[match.lastindex]
        shifts.append(int(number))
        start = match.start(match.lastindex) - match.start()
        return match[0][:start] + f"_shift[{len(shifts) - 1}]" + match[0][start + len(number):]

    return _INDEX.sub(parameter, body), tuple(shifts)


@lru_cache(maxsize=32768)
def _bind_family(body):
    body, shifts = _family_parameters(body)
    formula, read = _compile_family(body)
    return partial(formula, shifts), partial(read, shifts) if read else None


class FormulaReuse:
    """Retain successful scalar results within one worker's batch budget."""

    def __init__(self, max_bytes):
        self.entries = OrderedDict()
        self.max_bytes = max_bytes
        self.bytes = self.peak_bytes = 0
        self.rounds = self.index_reads = self.lookup_reuses = self.interval_updates = 0

    def get(self, key):
        entry = self.entries.get(key)
        if entry is not None:
            self.entries.move_to_end(key)
            return entry[0]
        return None

    def __setitem__(self, key, result):
        # Charge shared scalars too, plus both entry tuples and dictionary storage.
        def size(value):
            own = sys.getsizeof(value)
            if isinstance(value, tuple):
                return own + sum(size(item) for item in value)
            if isinstance(value, dict):
                return own + sum(size(k) + size(v) for k, v in value.items())
            return own

        charge = 256 + size(key) + size(result)
        if charge > self.max_bytes:
            return
        while self.bytes + charge > self.max_bytes:
            _, (_, removed) = self.entries.popitem(last=False)
            self.bytes -= removed
        self.entries[key] = result, charge
        self.bytes += charge
        self.peak_bytes = max(self.peak_bytes, self.bytes)


def family_bindings(formula, read=None, axis=None, identity=None, family=None, rounding=False):
    """Bind a generated family's positional indices without evaluating any Excel operands."""
    def bind(*shifts):
        bound = partial(formula, shifts)
        if read is None:
            return bound
        return _share_formula(bound, partial(read, shifts), axis, (identity, shifts), family, rounding)
    return bind


def _share_formula(formula, read, axis, identity=None, family=None, rounding=False):
    def evaluate(values, refs, *indices):
        if "__reuse__" not in values:
            return formula(values, refs, *indices)
        cache, counts = values["__reuse__"]
        proof = values.get("__reuse_groups__")
        bounded = isinstance(cache, FormulaReuse)
        if (axis in {"PS", "PST", "review"} or proof is not None and family not in proof
                or rounding and not bounded):
            return formula(values, refs, *indices)
        try:
            operands = read(values, refs, *indices)
        except (IndexError, KeyError, TypeError):
            # An inactive branch need not have an initialized reference.
            return formula(values, refs, *indices)
        typed = []
        for item in operands:
            if type(item) is float:
                if not math.isfinite(item):
                    return formula(values, refs, *indices)
                typed.append((float, item.hex()))
            elif type(item) in (int, str, bool, type(None)):
                typed.append((type(item), item))
            else:
                return formula(values, refs, *indices)
        hits = values.get("__branches__")
        slot = (identity or formula, tuple(refs), indices)
        key = (*slot, tuple(typed), proof[family] if proof is not None else None, hits is not None) if bounded else slot
        previous = cache.get(key)
        context = getcontext() if rounding else None
        if previous is not None and (bounded or previous[0] == typed):
            if bounded:
                result, branches, flags = previous
                if context is not None:
                    for signal in flags:
                        context.flags[signal] = True
            else:
                _, result, branches = previous
            counts[axis] = counts.get(axis, 0) + 1
        else:
            branches = {}
            if hits is not None:
                values["__branches__"] = branches
            try:
                result = formula(values, refs, *indices)
            finally:
                if hits is not None:
                    values["__branches__"] = hits
            if type(result) in (int, float, str, bool, type(None)):
                if bounded:
                    flags = tuple(signal for signal, raised in context.flags.items() if raised) if context else ()
                    cache[key] = result, branches, flags
                else:
                    cache[key] = typed, result, branches
        if hits is not None:
            for site, bits in branches.items():
                hits[site] = hits.get(site, 0) | bits
        return result
    return evaluate


def checked_families(source, axes, *, bounded=False):
    """Reuse code for the exact generated format. Leave other modules to normal execution."""
    definitions, _, mapping = source.decode("utf-8").replace("\r\n", "\n").partition("\n\nFAMILY_FUNCTIONS = {\n")
    header, *chunks = definitions.split("\n\ndef ")
    if header != "import modular_runtime as runtime" or not chunks:
        return None
    families = {}
    result = r"(?:reference_value|formula_result|fit_array)" if bounded else "reference_value"
    path_setup = (
        r"(?:    observed = values.get\('__execution_paths__'\)\n"
        r"    path = \{\} if observed is None else \{'path': observed.setdefault\(.+, \[\]\)\}\n)?"
    )
    binding_hook = (
        r"(?:    bound_reference = getattr\(runtime, 'bound_reference', None\) or "
        r"\(lambda values, key, \*args, \*\*options: runtime\.logical_reference"
        r"\(values\[key\], \*args, \*\*options\)\)\n)?"
    )
    read_scope = r"    capture = runtime\.begin_source_reads\(\) if path else None\n    try:\n    "
    read_finish = (
        r"\n    finally:\n        if capture is not None:\n"
        r"            runtime\.finish_source_reads\(path\['path'\], 'SOURCE_READS', capture\)"
    )
    for chunk in chunks:
        name, _, body = chunk.rstrip("\n").partition("(")
        if (
            not name.isidentifier()
            or name in families
            or not re.fullmatch(
                rf"values, refs(?:, i0(?:, i1)?)?\):\n{path_setup}{binding_hook}(?P<scope>{read_scope})?    return runtime\.{result}\(.+\)(?:\[0\]\[0\])?(?(scope){read_finish})",
                body,
            )
        ):
            return None
        formula, read = _bind_family(body)
        family = re.sub(r"_variant_\d+$", "", name)
        axis = "exact" if axes is None else axes.get(family)
        if read and axis:
            formula = _share_formula(formula, read, axis, family=family,
                                     rounding="_rounding_context" in read.func.__code__.co_names)
        families[name] = formula
    if mapping != "".join(f"    {name!r}: {name},\n" for name in families) + "}\n":
        return None
    return families
