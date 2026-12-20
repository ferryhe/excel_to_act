"""Small standalone Excel-value helpers for source-bound family output."""

from __future__ import annotations

from dataclasses import dataclass
from functools import cached_property
import math
import operator as op
from typing import Any, Callable, Iterable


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
            return key.casefold()
        return float(key) if type(key) is int else key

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


def table_view(rows: list[list[Any]]) -> TableView:
    """Materialize a small cross-variable table from already mapped scalar cells."""
    return TableView(tuple(tuple(reference_value(item) for item in row) for row in rows))


def _nested_at(value: Any, indices: tuple[int, ...]) -> Any:
    for index in indices:
        value = value[index]
    return value


def _reference_values(reference: LogicalReference) -> list[Any]:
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
        return literal(_nested_at(value.data, value.start))
    return _reference_values(value)


def range_values(values: Iterable[Any]) -> list[Any]:
    return [reference_value(value) for value in values]


def range_between(start: Callable[[], Any], end: Callable[[], Any]) -> Any:
    left, right = force(start), force(end)
    if not isinstance(left, LogicalReference) or not isinstance(right, LogicalReference):
        return ExcelError("#VALUE!")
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


def range_to_row_offset(column: Callable[[], list[Any]], rows: Callable[[], Any]) -> Any:
    """Return the source column from its first cell through a dynamic row offset."""
    try:
        end = int(_number(force(rows)))
    except ExcelError as exc:
        return exc
    except (ValueError, OverflowError):
        return ExcelError("#VALUE!")
    data = force(column)
    if not 0 <= end < len(data):
        return ExcelError("#REF!")
    size = end + 1
    return logical_reference(data, (0,), (size,), (size, 1))


def offset(reference: Callable[[], Any], rows: Callable[[], Any], columns: Callable[[], Any],
           height: Callable[[], Any] | None = None, width: Callable[[], Any] | None = None) -> Any:
    base = force(reference)
    if not isinstance(base, LogicalReference):
        return ExcelError("#VALUE!")
    try:
        row_delta = int(_number(force(rows)))
        col_delta = int(_number(force(columns)))
        if len(base.start) == 1:
            if col_delta:
                return ExcelError("#REF!")
            start = (base.start[0] + row_delta,)
            shape = (int(_number(force(height))) if height is not None else
                     base.shape[0] if base.shape else 1,)
        else:
            start = (base.start[0] + row_delta, base.start[1] + col_delta)
            shape = (int(_number(force(height))) if height is not None else base.shape[0],
                     int(_number(force(width))) if width is not None else base.shape[1])
        if any(size < 1 for size in shape):
            return ExcelError("#VALUE!")
        if len(shape) == 1 and base.source_shape is not None and base.source_shape[0] == 1:
            source_shape = (1, shape[0])
        else:
            source_shape = ((shape[0], 1) if len(shape) == 1 else (shape[0], shape[1]))
        result = LogicalReference(base.data, start, shape, source_shape)
        _reference_values(result)
        return result
    except (ExcelError, CalculationBlocked, IndexError, TypeError):
        return ExcelError("#REF!")


def lookup_name(values: dict[str, Any], name: str) -> Any:
    names = values.get("__names__", {})
    if not isinstance(name, str) or not isinstance(names, dict):
        raise CalculationBlocked(f"dynamic source name is not mapped: {name!r}")
    key = name.casefold()
    cache = values.get("__lookup_cache__")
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
        source_values = values.get("__source_values__", {})
        return literal(source_values.get(address, MissingSourceValue(address)))
    if kind == "vector":
        result = [_binding_item(values, item) for item in binding.get("items", [])]
        if cache is not None:
            result = _IndexedKeys.prepare(result)
    elif kind == "table":
        columns = binding.get("columns", {})
        if not isinstance(columns, dict):
            raise CalculationBlocked(f"dynamic source table has invalid columns: {name!r}")
        result = ColumnOverlayTable(
            row_count=binding.get("row_count", 0),
            column_count=binding.get("column_count", 0),
            columns={int(column): items for column, items in columns.items()},
            resolve_item=lambda item: _binding_item(values, item),
            index_keys=cache is not None,
        )
    else:
        raise CalculationBlocked(f"dynamic source name is unsupported in the saved scope: {name!r}")
    if cache is not None:
        cache[key] = result
    return result


def source_literal(values: dict[str, Any], address: str) -> Any:
    """Read one source-declared metadata literal without adding a model variable."""
    source_values = values.get("__source_values__", {})
    if not isinstance(address, str) or not isinstance(source_values, dict):
        raise CalculationBlocked("source metadata literal has an invalid address ledger")
    return literal(source_values.get(address, MissingSourceValue(address)))


def adapter_metadata(values: dict[str, Any], group_id: str, indices: tuple[int, ...]) -> Any:
    """Read a source-bound metadata slot by logical group/index, never by cell address."""
    groups = values.get("__adapter_metadata__", {})
    if not isinstance(group_id, str) or not isinstance(groups, dict) or group_id not in groups:
        raise CalculationBlocked(f"adapter metadata group is missing: {group_id!r}")
    value = groups[group_id]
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


def _binding_item(values: dict[str, Any], item: dict[str, Any]) -> Any:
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
    source_values = values.get("__source_values__", {})
    return literal(source_values.get(address, MissingSourceValue(address)))


def at(values: dict[str, Any], variable_id: str, indices: Iterable[int]) -> Any:
    if variable_id not in values:
        raise CalculationBlocked(f"logical variable is missing: {variable_id}")
    value = values[variable_id]
    for index in indices:
        if not isinstance(index, int) or isinstance(index, bool):
            raise CalculationBlocked(f"logical index is invalid for {variable_id}: {index!r}")
        try:
            value = value[index]
        except (IndexError, KeyError, TypeError) as exc:
            raise CalculationBlocked(f"logical index is outside {variable_id}: {index}") from exc
    return literal(value)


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


_COMPARISONS = {"=": op.eq, "<>": op.ne, "<": op.lt, ">": op.gt, "<=": op.le, ">=": op.ge}


def binary(operator: str, left: Callable[[], Any], right: Callable[[], Any]) -> Any:
    # Both operands are precedents, even when IFERROR will handle the left error.
    return binary_values(operator, reference_value(force(left)), reference_value(force(right)))


def binary_values(operator: str, a: Any, b: Any) -> Any:
    if isinstance(a, ExcelError):
        return a
    if isinstance(b, ExcelError):
        return b
    if operator == "&":
        return ("" if a is None else str(a)) + ("" if b is None else str(b))
    try:
        if operator in _COMPARISONS:
            # A referenced blank cell compares as zero in numeric formulas.
            if a is None and b is None:
                a, b = 0, 0
            elif a is None and isinstance(b, (int, float, bool)):
                a = 0
            elif b is None and isinstance(a, (int, float, bool)):
                b = 0
            if isinstance(a, (int, float, bool)) and isinstance(b, (int, float, bool)):
                a, b = float(a), float(b)
            elif isinstance(a, str) and isinstance(b, str):
                a, b = a.casefold(), b.casefold()
            return _COMPARISONS[operator](a, b)
        x, y = _number(a), _number(b)
        if operator == "+":
            return x + y
        if operator == "-":
            return x - y
        if operator == "*":
            return x * y
        if operator == "/":
            return ExcelError("#DIV/0!") if y == 0 else x / y
        if operator == "^":
            try:
                return x ** y
            except (OverflowError, ValueError):
                return ExcelError("#NUM!")
    except ExcelError as exc:
        return exc
    return ExcelError("#VALUE!")


def once(cache, key, compute):
    if key not in cache:
        value = compute()
        # A selected name can still be pending until its caller forces it.
        if not isinstance(value, (float, int, str, type(None))):
            return value
        cache[key] = value
    return cache[key]


def unary(operator: str, value: Callable[[], Any]) -> Any:
    value = reference_value(force(value))
    if _error(value):
        return value
    try:
        number = _number(value)
        if operator == "+":
            return number
        if operator == "-":
            return -number
        if operator == "%":
            return number / 100
    except ExcelError as exc:
        return exc
    return ExcelError("#VALUE!")


def pv(rate, periods, payment):
    """Present value of level payments in arrears with zero terminal balance."""
    try:
        r, n, p = (_number(force(arg)) for arg in (rate, periods, payment))
        if r <= -1:
            return ExcelError("#NUM!")
        return -p * n if not r else p * math.expm1(-n * math.log1p(r)) / r
    except ExcelError as exc:
        return exc
    except (OverflowError, ValueError):
        return ExcelError("#NUM!")


def excel_if(test: Callable[[], Any], yes: Callable[[], Any], no: Callable[[], Any],
             *, hits=None, site=None) -> Any:
    try:
        selected = _truth(force(test))
        if hits is not None:
            hits[site] = hits.get(site, 0) | (1 if selected else 2)
        return force(yes) if selected else force(no)
    except ExcelError as exc:
        return exc


def _error_handler_value(value: Any) -> Any:
    if isinstance(value, LogicalReference) and value.shape and math.prod(value.shape) == 1:
        return _reference_values(value)[0]
    return reference_value(value)


def excel_iferror(value: Callable[[], Any], fallback: Callable[[], Any], *, hits=None, site=None) -> Any:
    try:
        result = force(value)
        failed = isinstance(_error_handler_value(result), ExcelError)
    except ExcelError:
        failed = True
    if hits is not None:
        hits[site] = hits.get(site, 0) | (2 if failed else 1)
    return force(fallback) if failed else result


def excel_ifna(value: Callable[[], Any], fallback: Callable[[], Any], *, hits=None, site=None) -> Any:
    try:
        result = force(value)
        tested = _error_handler_value(result)
    except ExcelError as exc:
        result = tested = exc
    failed = isinstance(tested, ExcelError) and tested.code == "#N/A"
    if hits is not None:
        hits[site] = hits.get(site, 0) | (2 if failed else 1)
    return force(fallback) if failed else result


def minimum(*values: Callable[[], Any]) -> Any:
    flattened = [item for value in values for item in _flatten(value)]
    error = _first_error(flattened)
    if error:
        return error
    numbers = [_number(item) for item in flattened if isinstance(item, (int, float, bool))]
    return min(numbers) if numbers else 0


def maximum(*values: Callable[[], Any]) -> Any:
    flattened = [item for value in values for item in _flatten(value)]
    error = _first_error(flattened)
    if error:
        return error
    numbers = [_number(item) for item in flattened if isinstance(item, (int, float, bool))]
    return max(numbers) if numbers else 0


def excel_sum(*values: Callable[[], Any]) -> Any:
    flattened = [item for value in values for item in _flatten(value)]
    error = _first_error(flattened)
    if error:
        return error
    try:
        return sum(_number(item) for item in flattened if isinstance(item, (int, float, bool)))
    except ExcelError as exc:
        return exc


def _vector(value: Any) -> list[Any]:
    if isinstance(value, _IndexedKeys):
        return value
    return _flatten(value)


def sumproduct(*values: Callable[[], Any]) -> Any:
    vectors = [_vector(force(value)) for value in values]
    if not vectors:
        return 0
    if any(len(vector) != len(vectors[0]) for vector in vectors):
        return ExcelError("#VALUE!")
    total = 0.0
    for row in zip(*vectors):
        error = _first_error(row)
        if error:
            return error
        try:
            product = math.prod(_number(value) for value in row)
        except ExcelError as exc:
            return exc
        total += product
    return total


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


def _equal(left: Any, right: Any) -> bool:
    left, right = reference_value(left), reference_value(right)
    if isinstance(left, str) and isinstance(right, str):
        return left.casefold() == right.casefold()
    if isinstance(left, (int, float)) and not isinstance(left, bool) and isinstance(right, (int, float)) and not isinstance(right, bool):
        return float(left) == float(right)
    return left == right


def match(lookup: Callable[[], Any], values: Callable[[], Any], mode: Callable[[], Any] | None = None) -> Any:
    key = reference_value(force(lookup))
    source = _vector(force(values))
    try:
        match_mode = int(_number(force(mode))) if mode is not None else 1
    except ExcelError as exc:
        return exc
    if match_mode == 0 and isinstance(source, _IndexedKeys) and type(key) in (int, float, str, type(None)):
        index = source.first.get(source.normalize(key))
        return index + 1 if index is not None else ExcelError("#N/A")
    error = _first_error([key, *source])
    if error:
        return error
    if match_mode == 0:
        for index, value in enumerate(source, 1):
            if _equal(value, key):
                return index
        return ExcelError("#N/A")
    candidates = [(index, value) for index, value in enumerate(source, 1)
                  if isinstance(value, (int, float)) and not isinstance(value, bool)]
    if isinstance(key, (int, float)) and not isinstance(key, bool):
        choices = [(index, value) for index, value in candidates if value <= key] if match_mode == 1 else [
            (index, value) for index, value in candidates if value >= key]
        if not choices:
            return ExcelError("#N/A")
        return (max if match_mode == 1 else min)(choices, key=lambda pair: pair[1])[0]
    return ExcelError("#N/A")


def _table_rows(table: Any) -> tuple[tuple[Any, ...], ...]:
    table = literal(table)
    if _error(table):
        raise table
    if isinstance(table, TableView):
        return table.rows
    if isinstance(table, (list, tuple)) and table and isinstance(table[0], (list, tuple)):
        return tuple(tuple(row) for row in table)


def _lookup_row(keys: list[Any], key: Any, approximate: bool) -> int | ExcelError:
    if not keys:
        return ExcelError("#N/A")
    if isinstance(keys, _IndexedKeys) and type(key) in (int, float, str, type(None)):
        if approximate and type(key) not in (int, float):
            return ExcelError("#N/A")
        index = keys.first.get(keys.normalize(key))
        if index is not None and (not approximate or keys[index] == key):
            return index
        if not approximate:
            return ExcelError("#N/A")
    if not approximate:
        selected = next((index for index, candidate in enumerate(keys) if _equal(candidate, key)), -1)
        return selected if selected >= 0 else ExcelError("#N/A")
    if isinstance(key, (int, float)) and not isinstance(key, bool):
        numeric = [(index, candidate) for index, candidate in enumerate(keys)
                   if isinstance(candidate, (int, float)) and not isinstance(candidate, bool)]
        choices = [(index, candidate) for index, candidate in numeric if candidate <= key]
        if not choices:
            return ExcelError("#N/A")
        return max(choices, key=lambda pair: pair[1])[0]
    return ExcelError("#N/A")


def vlookup(lookup: Callable[[], Any], table: Callable[[], Any], column: Callable[[], Any],
            approximate: Callable[[], Any] | None = None) -> Any:
    key = reference_value(force(lookup))
    table_value = literal(force(table))
    try:
        col = int(_number(force(column)))
        approx = _truth(force(approximate)) if approximate is not None else True
    except ExcelError as exc:
        return exc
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
            if len(shape) == 2:
                return data[start[0] + row][start[1] + column_index]
            return data[start[0] + row * width + column_index]

        if col < 1 or col > width:
            return ExcelError("#VALUE!" if col < 1 else "#REF!")
        keys = [literal(cell(row, 0)) for row in range(height)]
        selected = _lookup_row(keys, key, approx)
        if isinstance(selected, ExcelError):
            return selected
        result = reference_value(cell(selected, col - 1))
        return 0 if result is None or result == "" else result
    error = _first_error([key, table_value])
    if error:
        return error
    if isinstance(table_value, ColumnOverlayTable):
        try:
            keys = table_value.indexed_keys if table_value.index_keys else table_value.column(1)
            selected = _lookup_row(keys, key, approx)
            if isinstance(selected, ExcelError):
                return selected
            result = reference_value(table_value.cell(col, selected))
            return 0 if result is None or result == "" else result
        except ExcelError as exc:
            return exc
    try:
        rows = _table_rows(table_value)
    except ExcelError as exc:
        return exc
    if not rows or col < 1 or col > len(rows[0]):
        return ExcelError("#REF!")
    keys = [row[0] for row in rows]
    selected = _lookup_row(keys, key, approx)
    if isinstance(selected, ExcelError):
        return selected
    result = reference_value(rows[selected][col - 1])
    return 0 if result is None or result == "" else result


def transpose(value: Callable[[], Any]) -> Any:
    rows = force(value)
    if isinstance(rows, ExcelError):
        return rows
    if isinstance(rows, ColumnOverlayTable):
        raise CalculationBlocked("TRANSPOSE cannot materialize an unresolved lazy table overlay")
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
    return [list(column) for column in zip(*normalized)]


def indirect(value: Callable[[], Any], resolve: Callable[[str], Any]) -> Any:
    name = force(value)
    if _error(name):
        return name
    if not isinstance(name, str):
        return ExcelError("#REF!")
    try:
        return resolve(name)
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
