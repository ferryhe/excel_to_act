"""Narrow lazy formula evaluation and native Excel comparison for the GP target."""

from __future__ import annotations

from dataclasses import dataclass, field, replace as replace_range
import hashlib
import json
import math
import os
from pathlib import Path
import re
import shutil
import struct
import subprocess
import tempfile
from datetime import date, datetime
from functools import lru_cache, partial
from importlib.resources import files
from typing import Any, Literal

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

from excel_to_act.ingest.shared_formulas import SharedFormulaError, load_formula_workbook
from excel_to_act.references import (
    EMPTY_TABLE_COLUMN, CellRange, a1_columns, a1_reference, a1_rows, geometry_operands, populated_columns,
    if_arm_shape, qualified_range,
    static_name_definition,
    table_column_parts, workbook_table_column, workbook_tables,
)
from excel_to_act.schemas.step3_ontology import TEXT_ARITY
from excel_to_act.steps.native_policy import has_native_macro_policy, require_xlm_free_workbook
from excel_to_act.steps.scalar_arithmetic import NUMERIC_BINARY, _aggregate_text_number, numeric_binary, numeric_unary

_FORMULA_CACHE_POLICY = "Formula cells are evaluated from formula text; data_only formula caches are never loaded."
_ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"}
_CELL = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$", re.IGNORECASE)
_SHEET_PREFIX = re.compile(r"^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$")
_UNCACHED = object()


@dataclass(frozen=True)
class _ObservedRange(CellRange):
    read_paths: tuple[list[str], ...] = field(default=(), compare=False, repr=False)


class IndexedRange(_ObservedRange):
    """An INDEX result remains a reference until it is returned from a worksheet formula."""


class OffsetRange(_ObservedRange):
    """A selected OFFSET range retains blank cells until a worksheet formula publishes its value."""


def offset_reference(base, rows, columns, height=None, width=None):
    if height is None:
        height = base.max_row - base.min_row + 1
    if width is None:
        width = base.max_col - base.min_col + 1
    first_row, first_col = base.min_row + rows, base.min_col + columns
    last_row, last_col = first_row + height - 1, first_col + width - 1
    if height < 1 or width < 1 or first_row < 1 or first_col < 1 or last_row > 1_048_576 or last_col > 16_384:
        return None
    return OffsetRange(
        base.sheet, first_row, first_col, last_row, last_col, getattr(base, "read_paths", ())
    )


def _track_reference_reads(value, reads):
    if isinstance(value, _ObservedRange):
        return replace_range(value, read_paths=(*value.read_paths, reads))
    if isinstance(value, CellRange):
        return _ObservedRange(
            value.sheet, value.min_row, value.min_col, value.max_row, value.max_col, (reads,)
        )
    return value


class CalculationBlocked(ValueError):
    """An unsupported or cyclic active calculation path."""


@dataclass(frozen=True)
class ExcelError:
    code: str


def _parse_reference(text: str, current_sheet: str) -> CellRange | None:
    result = a1_reference(text, current_sheet)
    return result[0] if result else None


OPERATOR_SEMANTICS_VERSION = 4


class UnparenthesizedPower(tuple):
    """An outer power from a chain whose association changed."""

    __slots__ = ()


class _Parser:
    _PRECEDENCE = {"=": 10, "<>": 10, "<": 10, ">": 10, "<=": 10, ">=": 10,
                   "&": 20, "+": 30, "-": 30, "*": 40, "/": 40, "^": 50}
    _PERCENT_PRECEDENCE = 60
    _SIGN_PRECEDENCE = 70

    def __init__(self, formula: str, sheet: str, *, keep_anchors: bool = False, branch_sites=None,
                 offset_sites=None, resolve_table=None):
        try:
            self.tokens = [token for token in Tokenizer(formula).items if token.type not in {"WSPACE", "WHITE-SPACE"}]
        except (TokenizerError, IndexError) as exc:
            raise CalculationBlocked(f"unsupported formula tokenization: {exc}") from exc
        self.position = 0
        self.operator_order_changed = False
        self.has_power_chain = False
        self.sheet = sheet
        self.keep_anchors = keep_anchors
        self.branch_sites = branch_sites
        self.offset_sites = offset_sites
        self.resolve_table = resolve_table

    def _reference_node(self, reference: CellRange, anchors: str) -> tuple:
        if self.keep_anchors:
            return ("reference", reference, anchors)
        return ("reference", reference)

    def parse(self) -> Any:
        if not self.tokens:
            raise CalculationBlocked("empty formula")
        result = self._expression(0)
        if self.position != len(self.tokens):
            token = self.tokens[self.position]
            raise CalculationBlocked(f"unsupported formula token {token.value!r}")
        return result

    def _peek(self) -> Any | None:
        return self.tokens[self.position] if self.position < len(self.tokens) else None

    def _take(self) -> Any:
        token = self._peek()
        if token is None:
            raise CalculationBlocked("unexpected end of formula")
        self.position += 1
        return token

    def _array(self) -> tuple:
        rows, row = [], []
        while True:
            item = self._expression(0)
            if (item[0] == "unary" and item[1] in {"+", "-"} and item[2][0] == "literal"
                    and type(item[2][1]) is float):
                item = ("literal", -item[2][1] if item[1] == "-" else item[2][1])
            if item[0] != "literal":
                raise CalculationBlocked("array constants require scalar literals")
            row.append(item)
            end = self._take()
            if end.type == "SEP" and end.subtype == "ARG":
                continue
            rows.append(tuple(row))
            if end.type == "ARRAY" and end.subtype == "CLOSE":
                break
            if end.type != "SEP" or end.subtype != "ROW":
                raise CalculationBlocked("unsupported array constant separator")
            row = []
        if any(len(row) != len(rows[0]) for row in rows):
            raise CalculationBlocked("array constants require equally sized rows")
        return ("array", tuple(rows))

    def _expression(self, minimum: int) -> Any:
        token = self._take()
        if token.type == "OPERAND" and token.subtype == "RANGE":
            left = token.value
            if left.startswith("#") and left in _ERRORS:
                left_node = ("literal", ExcelError(left))
            elif "[" in left or "]" in left:
                reference = self.resolve_table(left) if self.resolve_table else None
                if reference is None:
                    left_node = ("unsupported_reference", left)
                elif reference is EMPTY_TABLE_COLUMN:
                    left_node = ("literal", None)
                else:
                    col = get_column_letter(reference.min_col)
                    first = "$%s$%s" % (col, reference.min_row)
                    last = "$%s$%s" % (col, reference.max_row)
                    left_node = self._reference_node(reference, first if reference.single else f"{first}:{last}")
            else:
                reference = a1_reference(left, self.sheet)
                if reference:
                    left_node = self._reference_node(*reference)
                elif columns := a1_columns(left, self.sheet):
                    left_node = ("columns", *columns) if self.keep_anchors else ("columns", columns[0])
                elif (":" in left and (rows := a1_rows(left, self.sheet))
                      and self.position - 1 in geometry_operands(None, self.tokens)):
                    left_node = self._reference_node(*rows)
                elif any(character in left for character in "[]!:"):
                    left_node = ("unsupported_reference", left)
                else:
                    left_node = ("name", left)
        elif token.type == "OPERAND" and token.subtype == "NUMBER":
            left_node = ("literal", float(token.value))
        elif token.type == "OPERAND" and token.subtype == "TEXT":
            left_node = ("literal", token.value[1:-1].replace('""', '"'))
        elif token.type == "OPERAND" and token.subtype == "LOGICAL":
            left_node = ("literal", token.value.upper() == "TRUE")
        elif token.type == "OPERAND" and token.subtype == "ERROR":
            left_node = ("literal", ExcelError(token.value.upper()))
        elif token.type == "OPERATOR-PREFIX" and token.value in {"+", "-"}:
            left_node = ("unary", token.value, self._expression(self._SIGN_PRECEDENCE))
            postfix = self._peek()
            if postfix is not None and postfix.type == "OPERATOR-POSTFIX" and postfix.value == "%":
                self.operator_order_changed = True
        elif token.type == "ARRAY" and token.subtype == "OPEN":
            left_node = self._array()
        elif token.type == "PAREN" and token.subtype == "OPEN":
            left_node = self._expression(0)
            close = self._take()
            if close.type != "PAREN" or close.subtype != "CLOSE":
                raise CalculationBlocked("unbalanced formula parentheses")
        elif token.type == "FUNC" and token.subtype == "OPEN":
            raw_name = token.value[:-1]
            range_left, separator, function_name = raw_name.partition(":")
            name = (function_name if separator else raw_name).upper()
            args: list[Any] = []
            site = self.position
            spans = [] if self.offset_sites is not None and raw_name.upper() == "OFFSET" else None
            if self.branch_sites is not None:
                operation = name.lower().removeprefix("_xlfn.")
                if operation in {"if", "iferror", "ifna"}:
                    self.branch_sites[id(args)] = f"{len(self.branch_sites) + 1}:{operation}"
            next_token = self._peek()
            if next_token and (next_token.type != "FUNC" or next_token.subtype != "CLOSE"):
                while True:
                    next_token = self._peek()
                    if next_token is None:
                        raise CalculationBlocked(f"unclosed function {raw_name}")
                    if next_token.type == "SEP" and next_token.subtype == "ARG":
                        args.append(("literal", 0 if name in {"COUNT", "IF"} else None))
                        if spans is not None:
                            spans.append([])
                        self._take()
                        continue
                    if next_token.type == "FUNC" and next_token.subtype == "CLOSE":
                        function = name.lower().removeprefix("_xlfn.")
                        if self.tokens[self.position - 1].type == "SEP" and (
                                function in TEXT_ARITY or function in {"vlookup", "countif"}):
                            args.append(("literal", None))
                        break
                    start = self.position
                    args.append(self._expression(0))
                    if spans is not None:
                        spans.append(self.tokens[start:self.position])
                    next_token = self._peek()
                    if next_token and next_token.type == "SEP" and next_token.subtype == "ARG":
                        self._take()
                        continue
                    if next_token and next_token.type == "FUNC" and next_token.subtype == "CLOSE":
                        break
                    raise CalculationBlocked(f"unsupported argument separator in {raw_name}")
            close = self._take()
            if close.type != "FUNC" or close.subtype != "CLOSE":
                raise CalculationBlocked(f"unclosed function {raw_name}")
            if spans is not None:
                if self.tokens[self.position - 2].type == "SEP":
                    spans.append([])
                self.offset_sites[site] = (args, spans)
            if name in {"COUNT", "INDEX", "DATE", "IF"} and self.tokens[self.position - 2].type == "SEP":
                args.append(("literal", 0 if name in {"COUNT", "IF"} else None))
            left_node = ("call", name, args)
            if separator:
                reference = a1_reference(range_left, self.sheet)
                if reference is None or not reference[0].single:
                    raise CalculationBlocked(f"unsupported range endpoint {range_left!r}")
                left_node = ("range", self._reference_node(*reference), left_node)
        else:
            raise CalculationBlocked(f"unsupported formula token {token.value!r}")

        same_level_power = False
        while (token := self._peek()) is not None:
            if token.type == "OPERATOR-POSTFIX" and token.value == "%":
                if self._PERCENT_PRECEDENCE < minimum:
                    break
                self._take()
                left_node = ("unary", "%", left_node)
                continue
            if token.type != "OPERATOR-INFIX" or token.value not in self._PRECEDENCE:
                break
            precedence = self._PRECEDENCE[token.value]
            if precedence < minimum:
                break
            self._take()
            # Excel evaluates equal-precedence infix operators from left to right.
            right_node = self._expression(precedence + 1)
            left_node = ("binary", token.value, left_node, right_node)
            if token.value == "^":
                if same_level_power:
                    self.has_power_chain = self.operator_order_changed = True
                    left_node = UnparenthesizedPower(left_node)
                same_level_power = True
        return left_node


def _parse_formula(formula: str, sheet: str, track_branch_sites: bool, *, resolve_table=None) -> tuple[Any, dict | None]:
    sites = {} if track_branch_sites else None
    return _Parser(formula, sheet, branch_sites=sites, resolve_table=resolve_table).parse(), sites


_cached_formula = lru_cache(maxsize=16_384)(_parse_formula)


@lru_cache(maxsize=16_384)
def _operator_order_changed(formula: str, *, power_only=False) -> bool:
    if formula.count("^") < 2 and (power_only or "%" not in formula):
        return False
    try:
        parser = _Parser(formula, "")
        parser.parse()
    except CalculationBlocked:
        return False
    return parser.has_power_chain if power_only else parser.operator_order_changed


def stale_operator_formula(version, formulas):
    """Return the first saved source formula affected by a different operator version."""
    if version == OPERATOR_SEMANTICS_VERSION:
        return None
    for address, formula in formulas:
        if isinstance(formula, str) and _operator_order_changed(formula, power_only=version in {2, 3}):
            return address
    return None


def stale_operator_trace(trace):
    address = stale_operator_formula(trace.get("operator_semantics_version"),
                                     ((row.get("address"), row.get("formula")) for row in trace.get("cells", ())))
    return f"{address}: operator semantics changed; refresh the source trace" if address else None


class FormulaEvaluator:
    """Evaluate only cells reached from a requested formula, without loading caches."""

    def __init__(self, workbook_path: Path,
                 external_overrides: dict[str, dict[str, Any]] | None = None, *,
                 track_branch_sites=False, legacy_calculation=False):
        self.workbook_path = workbook_path.resolve()
        try:
            self.workbook = load_formula_workbook(self.workbook_path, date_serials=True, keep_origins=True)
        except SharedFormulaError as exc:
            raise CalculationBlocked(str(exc)) from exc
        self.sheet_names = {sheet.casefold(): sheet for sheet in self.workbook.sheetnames}
        self._worksheets = {sheet: self.workbook[sheet] for sheet in self.workbook.sheetnames}
        self._canonical_edge_prefixes = {sheet for sheet in self.sheet_names.values()
                                         if not sheet.startswith("'") and sheet == sheet.strip()}
        self.cache: dict[tuple[str, int, int], Any] = {}
        self.stack: list[tuple[str, int, int]] = []
        self._active_address: str | None = None
        self.cells: dict[str, dict[str, Any]] = {}
        self.edges: dict[tuple[str, str], dict[str, Any]] = {}
        self.branches: list[dict[str, Any]] = []
        self._branch_sites = {} if track_branch_sites else None
        self.legacy_calculation = legacy_calculation
        self.lookups: list[dict[str, Any]] = []
        self.execution_paths: dict[str, list] = {}
        self._source_reads: dict[str, list[str]] = {}
        self._current_reads = None
        self.names: dict[str, dict[str, Any]] = {}
        self.dynamic_ranges: list[dict[str, Any]] = []
        self.name_stack: list[str] = []
        self.array_cells: dict[tuple[str, int, int], dict[str, Any]] = {}
        self.array_results: dict[tuple[str, int, int], list[list[Any]]] = {}
        self._conditional_columns: dict[str, dict[int, set[int]]] = {}
        self._tables = None
        self._power_sites = {}
        self._power_selections = {}
        self._may_have_power_chain = any(
            isinstance(definition.attr_text, str) and definition.attr_text.count("^") >= 2
            for scope in (self.workbook, *self.workbook.worksheets)
            for definition in scope.defined_names.values()
        )
        self.external_overrides: dict[tuple[str, int, int], dict[str, Any]] = {}
        for address, record in (external_overrides or {}).items():
            reference = _parse_reference(address, "")
            if (reference is None or not reference.single or not reference.sheet
                    or not isinstance(record, dict)):
                raise CalculationBlocked(f"external override must bind a qualified source cell: {address!r}")
            key = self._key(reference.sheet, reference.min_row, reference.min_col)
            if key in self.external_overrides:
                raise CalculationBlocked(f"duplicate external override address: {address}")
            required = ("boundary_variable_id", "source_formula", "source_formula_sha256",
                        "capture_artifact_sha256")
            if (not all(isinstance(record.get(field), str) and record[field] for field in required)
                    or "value" not in record):
                raise CalculationBlocked(f"external override provenance is incomplete: {address}")
            self.external_overrides[key] = dict(record)
        for worksheet in self.workbook.worksheets:
            for cell in worksheet._cells.values():
                value = cell.value
                text = getattr(value, "text", value)
                if isinstance(text, str) and text.count("^") >= 2:
                    self._may_have_power_chain = True
                if not hasattr(value, "text") or not hasattr(value, "ref"):
                    continue
                bounds = range_boundaries(value.ref)
                min_col, min_row, max_col, max_row = bounds
                anchor = self._key(worksheet.title, cell.row, cell.column)
                descriptor = {"anchor": anchor, "text": value.text, "ref": value.ref,
                              "min_row": min_row, "min_col": min_col,
                              "max_row": max_row, "max_col": max_col}
                for row in range(min_row, max_row + 1):
                    for col in range(min_col, max_col + 1):
                        self.array_cells[self._key(worksheet.title, row, col)] = descriptor

    def close(self) -> None:
        self.workbook.close()

    @staticmethod
    def _key(sheet: str, row: int, col: int) -> tuple[str, int, int]:
        return sheet.casefold(), row, col

    @staticmethod
    def _address(sheet: str, row: int, col: int) -> str:
        return f"{sheet}!{get_column_letter(col)}{row}"

    def _record_edge(self, prerequisite: str, relationship: str = "cell_reference") -> None:
        source = self._active_address
        if source is None:
            return
        if (prerequisite.partition("!")[0] not in self._canonical_edge_prefixes
                and (prerequisite_match := _SHEET_PREFIX.fullmatch(prerequisite))):
            sheet = (prerequisite_match.group(1).replace("''", "'")
                     if prerequisite_match.group(1) is not None else prerequisite_match.group(2)).strip()
            canonical_sheet = self.sheet_names.get(sheet.casefold(), sheet)
            prerequisite = f"{canonical_sheet}!{prerequisite_match.group(3)}"
        key = (source, prerequisite)
        edge = self.edges.get(key)
        if edge is None:
            self.edges[key] = {"consumer": source, "prerequisite": prerequisite, "relationship": relationship}
        # A full range read already includes the keys and selected value of any lookup on that range.
        elif relationship != "cell_reference" and edge["relationship"] != "range_read":
            edge["relationship"] = relationship

    def evaluate_cell(self, sheet: str, row: int, col: int, *, dependency: bool = True) -> Any:
        sheet_key = sheet.casefold()
        canonical_sheet = self.sheet_names.get(sheet_key)
        if canonical_sheet is None:
            raise CalculationBlocked(f"worksheet not found in source workbook: {sheet}")
        sheet = canonical_sheet
        key = (sheet_key, row, col)
        if self._current_reads is not None:
            self._current_reads.append(self._address(sheet_key, row, col))
        address = None
        if dependency and self._active_address is not None:
            address = self._address(sheet, row, col)
            self._record_edge(address)
        external = self.external_overrides.get(key) if self.external_overrides else None
        if external is None:
            cached = self.cache.get(key, _UNCACHED)
            if cached is not _UNCACHED:
                return cached
        if address is None:
            address = self._address(sheet, row, col)
        if external is not None:
            if key in self.array_cells:
                raise CalculationBlocked(f"external boundary overlaps a source array formula: {address}")
            cell = self._worksheets[sheet].cell(row=row, column=col)
            formula = cell.value if cell.data_type == "f" else None
            if not isinstance(formula, str):
                raise CalculationBlocked(f"external boundary is not a source formula cell: {address}")
            formula_hash = hashlib.sha256(formula.encode("utf-8")).hexdigest()
            if (formula != external["source_formula"]
                    or formula_hash != external["source_formula_sha256"]):
                raise CalculationBlocked(f"external boundary source formula changed: {address}")
            value = external["value"]
            if isinstance(value, dict) and set(value) == {"excel_error"}:
                value = ExcelError(str(value["excel_error"]).upper())
            elif not (value is None or isinstance(value, (str, int, float, bool))):
                raise CalculationBlocked(f"external boundary value is not a scalar: {address}")
            self.cache[key] = value
            self.cells[address] = {
                "sheet": sheet, "address": address, "role": "external_boundary_input",
                "formula": formula, "formula_sha256": formula_hash,
                "boundary_variable_id": external["boundary_variable_id"],
                "capture_artifact_sha256": external["capture_artifact_sha256"],
                "value": _json_value(value),
            }
            return value
        array = self.array_cells.get(key)
        if array is not None and key != array["anchor"]:
            anchor_key = array["anchor"]
            anchor_address = self._address(self.sheet_names[anchor_key[0]], anchor_key[1], anchor_key[2])
            member_edge = (address, anchor_address)
            self.edges.setdefault(member_edge, {"consumer": address, "prerequisite": anchor_address,
                                                "relationship": "array_formula_anchor"})
            self.evaluate_cell(sheet, anchor_key[1], anchor_key[2], dependency=False)
            matrix = self.array_results.get(anchor_key)
            if matrix is None:
                raise CalculationBlocked(f"array formula at {self._address(*anchor_key)} did not return a matrix")
            value = matrix[row - array["min_row"]][col - array["min_col"]]
            self.cache[key] = value
            self.cells[address] = {"sheet": sheet, "address": address, "role": "calculated_array_formula",
                                   "formula": array["text"], "array_ref": array["ref"], "value": _json_value(value)}
            return value
        if key in self.stack:
            cycle = [self._address(*item) for item in self.stack[self.stack.index(key):]] + [address]
            raise CalculationBlocked(f"active formula cycle: {' -> '.join(cycle)}")
        cell = self._worksheets[sheet].cell(row=row, column=col)
        formula = (array["text"] if array is not None else cell.value) if cell.data_type == "f" else None
        record = {"sheet": sheet, "address": address, "role": "calculated_formula" if formula is not None else "source_value",
                  "formula": formula if isinstance(formula, str) else None}
        self.cells[address] = record
        if formula is None:
            value = self._source_value(cell.value, cell.data_type)
            self.cache[key] = value
            record["value"] = _json_value(value)
            return value
        if not isinstance(formula, str):
            raise CalculationBlocked(f"unsupported formula object at {address}: {type(formula).__name__}")
        shared_origin = (self.workbook.shared_formula_origins or {}).get((sheet, cell.coordinate))
        if shared_origin is not None:
            record["shared_formula_origin"] = shared_origin
        self.stack.append(key)
        previous_address = self._active_address
        self._active_address = address
        try:
            shape = None if array is None else (array["max_row"] - array["min_row"] + 1,
                                                array["max_col"] - array["min_col"] + 1)
            if shape == (1, 1):
                record["single_cell_array"] = True
            result = self.evaluate_formula(formula, sheet, address, worksheet_scalar=array is None,
                                           array_formula=shape is not None)
            if shape is not None:
                from excel_to_act.steps.step4.modular_runtime import fit_array

                result = fit_array(result, *shape, error_type=ExcelError)
                self.array_results[key] = result
                result = result[row - array["min_row"]][col - array["min_col"]]
            self.cache[key] = result
            record["value"] = _json_value(result)
            return result
        finally:
            self._active_address = previous_address
            self.stack.pop()

    def _source_value(self, value: Any, data_type: str) -> Any:
        if data_type == "e" and isinstance(value, str):
            return ExcelError(value.upper())
        if data_type == "d":
            from excel_to_act.steps.step4.modular_runtime import excel_serial

            return excel_serial(value, self.workbook.epoch)
        return value

    def _resolve_table_column(self, owner: str, operand: str):
        if table_column_parts(operand) is None:
            return None
        if self._tables is None:
            self._tables = workbook_tables(self.workbook)
        reference = workbook_table_column(operand, self._tables)
        if reference is not None and owner in self.cells:
            self.cells[owner].setdefault("table_columns", {})[operand.casefold()] = (
                None if reference is EMPTY_TABLE_COLUMN else qualified_range(reference))
        return reference

    def evaluate_formula(self, formula: str, sheet: str, owner: str, *, worksheet_scalar=False,
                         array_formula=False) -> Any:
        previous = self._branch_sites
        previous_power_check = self._may_have_power_chain
        previous_power_sites = self._power_sites
        has_table_syntax = "[" in formula
        try:
            # Keep large trees out of the cache and resolve structured references for each owner.
            if not has_table_syntax and len(formula) <= 512:
                tree, sites = _cached_formula(formula, sheet, previous is not None)
            else:
                resolve = partial(self._resolve_table_column, owner) if has_table_syntax else None
                tree, sites = _parse_formula(formula, sheet, previous is not None, resolve_table=resolve)
        except CalculationBlocked as exc:
            raise CalculationBlocked(f"{owner} {formula}: {exc}") from exc
        self._branch_sites = sites
        self._may_have_power_chain = previous_power_check or formula.count("^") >= 2
        upper = formula.upper() if self._may_have_power_chain else ""
        if upper and any(op in upper for op in ("OFFSET", "INDIRECT", "INDEX")):
            from excel_to_act.steps.step3.power_consumers import dynamic_sites

            self._power_sites = dynamic_sites(tree)
            self._power_selections[owner.casefold()] = {}
        else:
            self._power_sites = {}
        previous_reads = self._current_reads
        upper = formula.upper()
        self._current_reads = (
            self._source_reads.setdefault(owner, [])
            if any(name in upper for name in ("IF(", "IFERROR(", "IFNA("))
            else None
        )
        try:
            value = self._evaluate(tree, sheet, owner, array_formula=array_formula)
            if array_formula and isinstance(value, CellRange) and not value.single:
                return [[0 if item is None else item for item in row] for row in self._range_values(value)]
            if isinstance(value, IndexedRange):
                if not value.single:
                    return [[0 if item is None else item for item in row] for row in self._range_values(value)]
                scalar = self._scalar(value)
                return 0 if scalar is None else scalar
            result = self._scalar(value) if isinstance(value, CellRange) else value
            if result is None:
                if isinstance(value, OffsetRange) or tree[:2] == ("call", "IF"):
                    return 0
                if worksheet_scalar and not self.legacy_calculation:
                    from excel_to_act.steps.step3.operators import materializes_scalar_formula

                    if materializes_scalar_formula(tree, lambda _: isinstance(value, CellRange) and value.single):
                        return 0
            return result
        finally:
            self._current_reads = previous_reads
            self._branch_sites = previous
            self._may_have_power_chain = previous_power_check
            self._power_sites = previous_power_sites

    def _power_formula_references(self, area):
        sheet_key = area.sheet.casefold()
        sheet = self.sheet_names.get(sheet_key)
        if sheet is None:
            return
        worksheet = self._worksheets[sheet]
        coordinates = ((area.min_row, area.min_col),) if area.single else (
            (row, col) for row, col in worksheet._cells
            if area.min_row <= row <= area.max_row and area.min_col <= col <= area.max_col
        )
        for row, col in coordinates:
            key = sheet_key, row, col
            if key in self.external_overrides:
                continue
            cell = worksheet._cells.get((row, col))
            array = self.array_cells.get(key)
            if array is None and (cell is None or cell.data_type != "f"):
                continue
            formula = array["text"] if array else cell.value
            if not isinstance(formula, str):
                continue
            resolve = None
            if "[" in formula:
                if self._tables is None:
                    self._tables = workbook_tables(self.workbook)
                resolve = partial(workbook_table_column, tables=self._tables)
            try:
                tree = _cached_formula(formula, sheet, False)[0] if resolve is None and len(formula) <= 512 else (
                    _parse_formula(formula, sheet, False, resolve_table=resolve)[0])
            except CalculationBlocked:
                continue  # The active evaluation reports unsupported formula syntax.
            yield key, tree

    def _check_power_consumer(self, operands, sheet, owner):
        from excel_to_act.steps.step3.power_consumers import (
            POWER_CONSUMER_ERROR, power_chain_operand, worksheet_name_tree,
        )

        def names(scope, name):
            return worksheet_name_tree(self.workbook, self.sheet_names.get(scope.casefold(), scope), name)

        def selected(address, _sheet, _op, site, _args):
            return self._power_selections.get(address, {}).get(site, ())

        if power_chain_operand(operands, sheet, self._power_formula_references, names,
                               owner=owner.casefold(), sites=self._power_sites, resolved=selected):
            raise CalculationBlocked(f"{owner}: {POWER_CONSUMER_ERROR}")

    def _record_power_selection(self, args, owner, value=None, name=None):
        site = self._power_sites.get(id(args))
        if site is not None:
            if isinstance(value, CellRange):
                selected = (("reference", value),)
            elif name is not None:
                selected = (("name", name),)
            else:
                selected = ()
            self._power_selections[owner.casefold()][site] = selected
        return site

    def _reference_cell(self, reference, row, col, *, dependency=True):
        for reads in getattr(reference, "read_paths", ()):
            reads.append(self._address(reference.sheet.casefold(), row, col))
        return self.evaluate_cell(reference.sheet, row, col, dependency=dependency)

    def _scalar(self, value: Any) -> Any:
        if isinstance(value, CellRange):
            if not value.single:
                raise CalculationBlocked(f"multi-cell reference used as a scalar: {value.address}")
            return self._reference_cell(value, value.min_row, value.min_col)
        return value

    def _range_values(self, reference: CellRange) -> list[list[Any]]:
        self._record_edge(reference.address, "range_read")
        # External boundaries verify source provenance on every read, including cache hits.
        cached = self.cache
        external = self.external_overrides
        sheet_key = reference.sheet.casefold()
        columns = range(reference.min_col, reference.max_col + 1)
        read_paths = getattr(reference, "read_paths", ())
        matrix = []
        for row in range(reference.min_row, reference.max_row + 1):
            values = []
            for col in columns:
                key = (sheet_key, row, col)
                value = cached.get(key, _UNCACHED)
                if value is _UNCACHED or (external and key in external):
                    value = self.evaluate_cell(reference.sheet, row, col, dependency=False)
                elif self._current_reads is not None:
                    self._current_reads.append(self._address(sheet_key, row, col))
                for reads in read_paths:
                    reads.append(self._address(sheet_key, row, col))
                values.append(value)
            matrix.append(values)
        return matrix

    def _flatten(self, value: Any) -> list[Any]:
        if isinstance(value, CellRange):
            return [item for row in self._range_values(value) for item in row]
        if isinstance(value, list):
            return [item for row in value for item in (row if isinstance(row, list) else [row])]
        return [value]

    def _name(self, name: str, current_sheet: str, *, criteria_operand: bool | Literal["COUNT"] = False) -> Any:
        if criteria_operand:
            sheet = self.sheet_names.get(current_sheet.casefold(), current_sheet)
            definition, scope = static_name_definition(self.workbook, sheet, name)
        else:
            qualified_local = None
            if current_sheet in self._worksheets:
                qualified_local = self._worksheets[current_sheet].defined_names.get(name)
            definition = qualified_local or self.workbook.defined_names.get(name)
            scope = current_sheet if qualified_local else "workbook"
        if definition is None:
            return ExcelError("#NAME?")
        marker = f"{scope}!{name}" if scope != "workbook" else name
        if marker.casefold() in {item.casefold() for item in self.name_stack}:
            raise CalculationBlocked(f"defined-name cycle: {' -> '.join(self.name_stack + [marker])}")
        text = definition.attr_text
        if not isinstance(text, str) or not text:
            raise CalculationBlocked(f"defined name {marker} has no supported definition")
        if "[" in text or "]" in text:
            raise CalculationBlocked(f"defined name {marker} refers to an external workbook")
        definition_text = text[1:] if text.startswith("=") else text
        reference = _parse_reference(definition_text, current_sheet)
        if reference is None and criteria_operand and (columns := a1_columns(definition_text, current_sheet)):
            reference = columns[0]
        self.names.setdefault(marker, {"name": name, "scope": scope, "definition": text,
                                       "destination": reference.address if reference else None})
        if reference is not None:
            return reference
        self.name_stack.append(marker)
        try:
            return self.evaluate_formula("=" + definition_text, current_sheet, f"defined name {marker}")
        finally:
            self.name_stack.pop()

    def _evaluate(self, node: Any, sheet: str, owner: str, *, aggregate_operand: str | None = None,
                  criteria_operand: bool | Literal["COUNT"] = False, match_vector: bool = False,
                  array_formula: bool = False, lookup_column: bool = False) -> Any:
        kind = node[0]
        if kind == "literal":
            return node[1]
        if kind == "array":
            return [[item[1] for item in row] for row in node[1]]
        if kind == "reference" or kind == "columns" and criteria_operand:
            return node[1]
        if kind == "name":
            return self._name(node[1], sheet, criteria_operand=criteria_operand)
        if kind in {"unsupported_reference", "columns"}:
            raise CalculationBlocked(f"{owner}: unsupported or external reference syntax {node[1]!r}")
        if kind == "range":
            left = self._evaluate(node[1], sheet, owner)
            right = self._evaluate(node[2], sheet, owner)
            if isinstance(left, ExcelError):
                return left
            if isinstance(right, ExcelError):
                return right
            if not isinstance(left, CellRange) or not left.single or not isinstance(right, CellRange):
                raise CalculationBlocked(f"unsupported range expression in {owner}")
            if left.sheet.casefold() != right.sheet.casefold():
                raise CalculationBlocked(f"cross-sheet range operator is unsupported in {owner}")
            result = CellRange(left.sheet, min(left.min_row, right.min_row), min(left.min_col, right.min_col),
                               max(left.max_row, right.max_row), max(left.max_col, right.max_col))
            self.dynamic_ranges.append({"formula_cell": owner, "left": left.address, "right": right.address,
                                        "selected_range": result.address})
            return result
        if kind == "call":
            value = self._call(node[1], node[2], sheet, owner, aggregate_operand=aggregate_operand,
                               criteria_operand=criteria_operand, match_vector=match_vector, array_formula=array_formula,
                               lookup_column=lookup_column)
            if self._may_have_power_chain and node[1] in {"AND", "OR"} and not isinstance(value, ExcelError):
                self._check_power_consumer(node[2], sheet, owner)
            return value
        if kind == "unary":
            value = self._evaluate(node[2], sheet, owner, aggregate_operand=aggregate_operand,
                                   match_vector=match_vector, array_formula=array_formula)
            if isinstance(value, list) or isinstance(value, CellRange) and not value.single:
                return [[_unary(node[1], item, aggregate_operand, self.legacy_calculation) for item in row]
                        for row in self._matrix(value)]
            return _unary(node[1], self._scalar(value), aggregate_operand, self.legacy_calculation)
        if kind == "binary":
            left = self._evaluate(node[2], sheet, owner, aggregate_operand=aggregate_operand,
                                  match_vector=match_vector, array_formula=array_formula)
            right = self._evaluate(node[3], sheet, owner, aggregate_operand=aggregate_operand,
                                   match_vector=match_vector, array_formula=array_formula)
            value = _array_binary(node[1], left, right, self, aggregate_operand=aggregate_operand)
            if (self._may_have_power_chain and node[1] in {"=", "<>", "<", ">", "<=", ">="}
                    and not isinstance(value, ExcelError)):
                self._check_power_consumer(node[2:4], sheet, owner)
            return value
        raise CalculationBlocked(f"unknown parsed expression {kind!r} at {owner}")

    def _aggregate_arguments(self, args: list[Any], sheet: str, owner: str, name: str) -> list[Any]:
        return [self._evaluate(arg, sheet, owner, aggregate_operand=name) for arg in args]

    def _aggregate_branch_value(self, value: Any, *, preserve_blank=False) -> Any:
        if isinstance(value, CellRange) and value.single:
            item = self._scalar(value)
        elif isinstance(value, list) and len(value) == 1 and isinstance(value[0], list) and len(value[0]) == 1:
            item = value[0][0]
        else:
            return value
        return 0 if item is None and not preserve_blank else item

    def execution_path_evidence(self):
        paths = {
            address: [*events, ["SOURCE_READS", sorted(self._source_reads.get(address, ()))]]
            if any(event[0] == "IF" for event in events)
            else events
            for address, events in self.execution_paths.items()
        }
        return {"execution_paths": paths, "execution_path_source": "independent-v4"}

    def _record_path(self, owner, operation, *selection):
        self.execution_paths.setdefault(owner, []).append([operation, *selection])

    @staticmethod
    def _lookup_origin(value):
        if isinstance(value, CellRange):
            return [value.sheet.casefold(), value.min_row, value.min_col]
        return None

    def _record_branch(self, owner, name, args, selected, **detail):
        record = {"formula_cell": owner, "function": name, "selected_argument": selected, **detail}
        if self._branch_sites is not None:
            record["site"] = self._branch_sites[id(args)]
        self.branches.append(record)

    def _criteria_range(self, reference: CellRange, *, sumif_owner=None):
        from excel_to_act.steps.step4.modular_runtime import CriteriaRange, resize_sumif

        sheet = self.sheet_names.get(reference.sheet.casefold())
        if sheet is None:
            raise CalculationBlocked(f"worksheet not found in source workbook: {reference.sheet}")
        worksheet = self._worksheets[sheet]
        height = reference.max_row - reference.min_row + 1
        width = reference.max_col - reference.min_col + 1
        positions = None
        if height == 1_048_576:
            if sheet not in self._conditional_columns:
                self._conditional_columns[sheet] = populated_columns(worksheet)
            columns = self._conditional_columns[sheet]
            positions = {(row - 1) * width + col - reference.min_col
                         for col in range(reference.min_col, reference.max_col + 1)
                         for row in columns.get(col, ())}

        def read(position):
            if positions is not None and position not in positions:
                return None
            row_offset, col_offset = divmod(position, width)
            row, col = reference.min_row + row_offset, reference.min_col + col_offset
            key = self._key(sheet, row, col)
            cell = worksheet._cells.get((row, col))
            if (positions is None and (cell is None or cell.value is None) and key not in self.array_cells
                    and key not in self.external_overrides):
                # Keep the dependency without inventing a raw source input for an unstored blank.
                address = self._address(sheet, row, col)
                self._record_edge(address)
                self.cells.setdefault(address, {"sheet": sheet, "address": address, "role": "structural_blank",
                                                "formula": None, "value": None})
                return None
            return self._reference_cell(reference, row, col)

        def resize(shape):
            bottom = reference.min_row + shape[0] - 1
            right = reference.min_col + shape[1] - 1
            area = CellRange(sheet, reference.min_row, reference.min_col, bottom, right)
            if isinstance(reference, _ObservedRange):
                area = _ObservedRange(
                    sheet, reference.min_row, reference.min_col, bottom, right, reference.read_paths
                )
            self.dynamic_ranges.append({"formula_cell": sumif_owner, "function": "SUMIF",
                                        "base": reference.address, "selected_range": area.address})
            return self._criteria_range(area)

        expand = partial(resize_sumif, (reference.min_row, reference.min_col), resize) if sumif_owner else None
        return CriteriaRange((height, width), read, positions, expand)

    def _call(self, name: str, args: list[Any], sheet: str, owner: str, *, aggregate_operand: str | None,
              criteria_operand: bool | Literal["COUNT"] = False, match_vector: bool = False,
              array_formula: bool = False, lookup_column: bool = False) -> Any:
        if name == "ROW" and not args:
            anchor = _parse_reference(owner, sheet)
            if not anchor:
                raise CalculationBlocked(f"ROW needs an owner coordinate at {owner}")
            return anchor.min_row
        if name in {"ROW", "ROWS"} and len(args) == 1:
            from excel_to_act.steps.step4.modular_runtime import row_count, row_numbers

            value = self._evaluate(args[0], sheet, owner, criteria_operand=True)
            if isinstance(value, CellRange):
                canonical = self.sheet_names.get(value.sheet.casefold())
                if canonical is None:
                    raise CalculationBlocked(f"{owner}: worksheet not found in source workbook: {value.sheet}")
                if owner in self.cells:
                    self.cells[owner].setdefault("geometry_reads", []).append(value.address)
                height = value.max_row - value.min_row + 1
                if name == "ROW":
                    return row_numbers(value.min_row, height, aggregate_operand)
                return height
            if name == "ROW" and not isinstance(value, ExcelError):
                return ExcelError("#VALUE!")
            return row_count(value, ExcelError)
        if name == "COUNT" and 1 <= len(args) <= 255:
            from excel_to_act.steps.step4.modular_runtime import count_argument

            total = 0
            for arg in args:
                value = self._evaluate(arg, sheet, owner, criteria_operand="COUNT")
                if isinstance(value, CellRange):
                    value = self._criteria_range(value)
                total += count_argument(value, epoch=self.workbook.epoch)
            return total
        if name in {"COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "AVERAGEIFS"}:
            from excel_to_act.steps.step4.modular_runtime import criteria_range_operand, reduce_criteria

            first = 1 if name in {"SUMIFS", "AVERAGEIFS"} else 0
            if ((name == "COUNTIF" and len(args) != 2)
                    or (name == "SUMIF" and len(args) not in {2, 3})
                    or len(args) < first + 2 or len(args) > first + 254
                    or name != "SUMIF" and (len(args) - first) % 2):
                return ExcelError("#VALUE!")
            ranges, criteria = [], []
            for index, arg in enumerate(args):
                if criteria_range_operand(name, index):
                    value = self._evaluate(arg, sheet, owner, criteria_operand=True)
                    if isinstance(value, CellRange):
                        value = self._criteria_range(value, sumif_owner=owner if name == "SUMIF" and index == 2 else None)
                    ranges.append(value)
                else:
                    criteria.append(self._scalar(self._evaluate(arg, sheet, owner)))
            if self._may_have_power_chain and not any(isinstance(value, ExcelError) for value in ranges):
                from excel_to_act.steps.step3.power_consumers import criteria_test_operand

                self._check_power_consumer(tuple(arg for index, arg in enumerate(args)
                                                if criteria_test_operand(name, index)), sheet, owner)
            return reduce_criteria(name, ranges, criteria, ExcelError, epoch=self.workbook.epoch)
        if name in {"SMALL", "LARGE"} and len(args) == 2:
            from excel_to_act.steps.step4.modular_runtime import rank_values

            array = self._evaluate(args[0], sheet, owner, aggregate_operand=name)
            items = self._flatten(array)
            rank = self._scalar(self._evaluate(args[1], sheet, owner))
            return rank_values(name, items, rank, not isinstance(array, (CellRange, list)), ExcelError)
        if name == "ROUND" and len(args) == 2:
            from excel_to_act.steps.step4.modular_runtime import round_values

            number, digits = (self._scalar(self._evaluate(arg, sheet, owner)) for arg in args)
            return round_values(number, digits, ExcelError)
        if name == "IRR" and len(args) in {1, 2} or name == "XIRR" and len(args) in {2, 3}:
            from excel_to_act.steps.step4.modular_runtime import return_rate_values

            count = 2 if name == "XIRR" else 1
            arrays = [self._flatten(self._evaluate(arg, sheet, owner, aggregate_operand=name)) for arg in args[:count]]
            guess = self._scalar(self._evaluate(args[count], sheet, owner)) if len(args) > count else 0.1
            return return_rate_values(arrays[0], arrays[1] if count == 2 else None, guess, ExcelError)
        if name == "PV" and len(args) == 3:
            values = [self._scalar(self._evaluate(a, sheet, owner)) for a in args]
            numbers = []
            for value in values:
                value = _numeric_text_value(value)
                if isinstance(value, ExcelError):
                    return value
                numbers.append(_number(value))
            r, n, p = numbers
            if r == -1 and n:
                return ExcelError("#DIV/0!")
            if r <= -1:
                return ExcelError("#NUM!")
            try:
                return -p * n if not r else p * math.expm1(-n * math.log1p(r)) / r
            except (OverflowError, ValueError):
                return ExcelError("#NUM!")
        if name == "IF":
            from excel_to_act.steps.step3.operators import valid_call_arguments
            from excel_to_act.steps.step4.modular_runtime import array_if, if_condition, LogicalReference

            if not valid_call_arguments(name, len(args)):
                raise CalculationBlocked(f"IF requires two or three arguments at {owner}")

            witness = {"predicate": [], "arms": {}, "elements": []}

            def branch(selected):
                index = 1 if selected else 2
                reads = witness["arms"][str(index)] = []
                current = self._current_reads
                first = len(current) if current is not None else 0
                if index == len(args):
                    return False
                value = self._evaluate(
                    args[index],
                    sheet,
                    owner,
                    aggregate_operand=aggregate_operand,
                    criteria_operand=criteria_operand,
                    match_vector=match_vector,
                    array_formula=array_formula,
                    lookup_column=lookup_column,
                )
                if current is not None:
                    reads.extend(current[first:])
                return _track_reference_reads(value, reads)

            predicate = self._current_reads
            start_reads = len(predicate) if predicate is not None else 0
            condition = self._evaluate(args[0], sheet, owner, aggregate_operand=aggregate_operand)
            if isinstance(condition, list) or isinstance(condition, CellRange) and not condition.single:
                tests = self._matrix(condition)
                if predicate is not None:
                    witness["predicate"] = predicate[start_reads:]
                if self._may_have_power_chain:
                    self._check_power_consumer(args[:1], sheet, owner)

                def record(mask):
                    detail = ({"array_condition": True} if mask else
                              {"condition_error": if_condition(tests[0][0], ExcelError).code})
                    self._record_branch(owner, "IF", args, mask or None, **detail)

                selected_ranges = {}

                def arm(selected):
                    value = branch(selected)
                    if not isinstance(value, CellRange):
                        return value
                    selected_ranges[1 if selected else 2] = value
                    start = value.min_row, value.min_col
                    shape = value.max_row - value.min_row + 1, value.max_col - value.min_col + 1
                    return LogicalReference(
                        None, start, shape, shape, value.sheet, partial(self._reference_cell, value)
                    )

                def shape_name(name, sheet):
                    definition, _ = static_name_definition(self.workbook, sheet, name)
                    if definition and _parse_reference((definition.attr_text or "").removeprefix("="), sheet):
                        return self._name(name, sheet, criteria_operand=True)

                shape = if_arm_shape(args[1:], sheet, shape_name)
                choices = []
                self._record_path(owner, "IF", choices, witness)
                result = array_if(tests, arm, record, ExcelError, arm_shape=shape, witness=witness)
                height, width = len(tests), len(tests[0])
                positioned = {(row, col): reads for row, col, reads in witness["elements"]}
                witness["elements"].clear()
                for row, values in enumerate(result):
                    r = 0 if height == 1 else row
                    arms = []
                    for col in range(len(values)):
                        selected = (
                            _source_if_arm(tests[r][0 if width == 1 else col])
                            if r < height and (width == 1 or col < width)
                            else 0
                        )
                        arms.append(selected)
                        if (area := selected_ranges.get(selected)) is not None:
                            rr = area.min_row + (0 if area.min_row == area.max_row else row)
                            cc = area.min_col + (0 if area.min_col == area.max_col else col)
                            # Derive source positions from the worksheet range and independent mask.
                            # Shared calculation cannot supply the expected coordinate.
                            reads = (
                                [self._address(area.sheet.casefold(), rr, cc)]
                                if rr <= area.max_row and cc <= area.max_col
                                else []
                            )
                        else:
                            reads = positioned.get((row + 1, col + 1), ())
                        if reads:
                            witness["elements"].append([row + 1, col + 1, reads])
                    choices.append(arms)
                return result
            condition = self._scalar(condition)
            if predicate is not None:
                witness["predicate"] = predicate[start_reads:]
            selected = if_condition(condition, ExcelError)
            self._record_path(owner, "IF", _source_if_arm(condition), witness)
            if self._may_have_power_chain and not isinstance(selected, ExcelError):
                self._check_power_consumer(args[:1], sheet, owner)
            if isinstance(selected, ExcelError):
                self._record_branch(owner, "IF", args, None, condition_error=selected.code)
                return selected
            self._record_branch(owner, "IF", args, 1 if selected else (2 if len(args) == 3 else None),
                                condition=_json_value(condition))
            return branch(selected)
        if name in {"IFERROR", "IFNA", "_XLFN.IFNA"}:
            name = name.removeprefix("_XLFN.")
            if len(args) != 2:
                raise CalculationBlocked(f"{name} requires two arguments at {owner}")
            witness = {"predicate": [], "arms": {}, "elements": []}
            current = self._current_reads
            start = len(current) if current is not None else 0

            def fallback(read, /, **options):
                first = len(current) if current is not None else 0
                result = self._evaluate(args[1], sheet, owner, **options)
                result = read(result)
                reads = current[first:] if current is not None else []
                witness["arms"]["2"] = reads
                return _track_reference_reads(result, reads)

            def record_array(operand):
                from excel_to_act.steps.step4.modular_runtime import record_array_reads

                first = len(current) if current is not None else 0
                rows = self._range_values(operand)
                if current is not None:
                    witness["predicate"] = current[start:]
                    record_array_reads(witness, rows, current[first:])
                self._record_path(owner, name, _source_error_arms(name, rows), witness)
                return rows

            value = self._evaluate(args[0], sheet, owner, aggregate_operand=aggregate_operand,
                                   match_vector=match_vector)
            if array_formula and isinstance(value, CellRange) and not value.single:
                from excel_to_act.steps.step3.operators import array_offset_error_handler
                from excel_to_act.steps.step4.modular_runtime import array_error_values

                if array_offset_error_handler(name, args):

                    def replace(replacement):
                        if isinstance(replacement, CellRange) and not replacement.single:
                            raise CalculationBlocked("CSE OFFSET error replacement must be a scalar")
                        return self._scalar(self._aggregate_branch_value(replacement))

                    result, caught = array_error_values(
                        name,
                        record_array(value),
                        lambda: fallback(replace, array_formula=True),
                        ExcelError,
                        consumer="CSE OFFSET",
                    )
                    self._record_branch(owner, name, args, 2 if caught else 1, caught_error=caught.code if caught else None)
                    return result
            if (criteria_operand == "COUNT" and args[0][0] == "reference"
                    and not value.single and (value.min_row, value.max_row) != (1, 1_048_576)):
                from excel_to_act.steps.step4.modular_runtime import array_error_values

                def scalar(replacement):
                    return self._scalar(self._aggregate_branch_value(replacement))

                result, caught = array_error_values(
                    name,
                    record_array(value),
                    lambda: fallback(scalar),
                    ExcelError,
                    consumer="COUNT",
                )
                self._record_branch(owner, name, args, 2 if caught else 1, caught_error=caught.code if caught else None)
                return result
            array = False
            if match_vector:
                from excel_to_act.steps.step4.modular_runtime import is_singleton_matrix

                array = is_singleton_matrix(value)
            collapse = (aggregate_operand or criteria_operand == "COUNT") and not match_vector
            preserve_blank = aggregate_operand == "SUMPRODUCT" and not self.legacy_calculation
            if array:
                tested = value[0][0]
            elif collapse:
                tested = self._aggregate_branch_value(value, preserve_blank=preserve_blank)
            else:
                tested = self._scalar(value) if isinstance(value, CellRange) and value.single else value
            from excel_to_act.steps.step4.modular_runtime import caught_error

            caught = tested.code if isinstance(tested, ExcelError) else None
            failed = caught_error(name, tested, ExcelError)
            if current is not None:
                witness["predicate"] = current[start:]
            self._record_path(owner, name, _source_error_arm(name, tested), witness)
            self._record_branch(owner, name, args, 2 if failed else 1, caught_error=caught)

            def selected(result):
                if (
                    lookup_column
                    or match_vector
                    and isinstance(result, CellRange)
                    and result.single
                ):
                    return self._scalar(result)
                if collapse:
                    return self._aggregate_branch_value(result, preserve_blank=preserve_blank)
                return result

            if failed:
                value = fallback(
                    selected,
                    aggregate_operand=aggregate_operand,
                    match_vector=match_vector,
                    array_formula=array_formula,
                )
                if lookup_column or collapse:
                    return value
            elif collapse or lookup_column:
                return tested
            else:
                first = len(current) if current is not None else 0
                value = selected(value)
                reads = current[first:] if current is not None else []
                witness["arms"]["1"] = reads
                value = _track_reference_reads(value, reads)
            return [[value]] if array and not isinstance(value, (CellRange, list)) else value
        if name in {"AND", "OR"}:
            values = []
            logical_types = (int, float, date, ExcelError)
            for arg in args:
                value = self._evaluate(arg, sheet, owner)
                if isinstance(value, (CellRange, list)):
                    items = ([self._scalar(value)] if isinstance(value, CellRange) and value.single
                             else self._flatten(value))
                    values.extend(item for item in items if isinstance(item, logical_types))
                elif isinstance(value, logical_types):
                    values.append(value)
                elif isinstance(value, str) and value.casefold() in {"true", "false"}:
                    values.append(value.casefold() == "true")
            if error := next((value for value in values if isinstance(value, ExcelError)), None):
                return error
            if not values:
                return ExcelError("#VALUE!")
            truth = map(_truthy, values)
            return all(truth) if name == "AND" else any(truth)
        if name in {"SUM", "MIN", "MAX", "AVERAGE"}:
            values = self._aggregate_arguments(args, sheet, owner, name)
            if name == "SUM" and not self.legacy_calculation:
                from excel_to_act.steps.step4.modular_runtime import sum_values

                return sum_values(((isinstance(value, (CellRange, list)), self._flatten(value)) for value in values),
                                  ExcelError)
            numbers: list[float] = []
            direct_error = None
            reference_error = None
            for value in values:
                direct = not isinstance(value, (CellRange, list))
                items = self._flatten(value)
                # Active dependencies can still block even when a direct argument has an Excel error.
                if direct_error is not None:
                    continue
                for item in items:
                    if isinstance(item, ExcelError):
                        if direct:
                            direct_error = item
                        else:
                            reference_error = reference_error or item
                        break
                    if direct and isinstance(item, str):
                        try:
                            numbers.append(_aggregate_text_number(item))
                        except ValueError:
                            direct_error = ExcelError("#VALUE!")
                    elif type(item) in (int, float) or (direct and isinstance(item, bool)):
                        numbers.append(float(item))
            if error := direct_error or reference_error:
                return error
            if name == "SUM":
                return sum(numbers)
            if name == "AVERAGE":
                return sum(numbers) / len(numbers) if numbers else ExcelError("#DIV/0!")
            if not numbers:
                return 0.0
            return min(numbers) if name == "MIN" else max(numbers)
        if name == "SUMPRODUCT":
            from excel_to_act.steps.step3.operators import reference_sumproduct, valid_call_arguments
            from excel_to_act.steps.step4.modular_runtime import reference_sumproduct_values

            if not self.legacy_calculation and not valid_call_arguments(name, len(args)):
                raise CalculationBlocked(f"invalid active {name} argument count at {owner}")
            values = self._aggregate_arguments(args, sheet, owner, name)
            arrays = [self._matrix(value) for value in values]
            if not self.legacy_calculation:
                product = reference_sumproduct(name, args)
                shapes = [(len(array), len(array[0]) if array else 0) for array in arrays]
                pairs = product[1] if product else (math.prod(shapes[0]) if len(set(shapes)) == 1 else None)
                vectors = [[item for row in array for item in row] for array in arrays]
                return reference_sumproduct_values(pairs, vectors, ExcelError)
            if not arrays:
                return 0.0
            if error := next((value for value in values if isinstance(value, ExcelError)), None):
                return error
            shape = (len(arrays[0]), len(arrays[0][0]) if arrays[0] else 0)
            if any((len(array), len(array[0]) if array else 0) != shape for array in arrays):
                return next((item for array in arrays for row in array for item in row
                             if isinstance(item, ExcelError)), ExcelError("#VALUE!"))
            total = 0.0
            for row in range(shape[0]):
                for col in range(shape[1]):
                    product = 1.0
                    for array in arrays:
                        item = array[row][col]
                        if isinstance(item, ExcelError):
                            return item
                        product *= item if type(item) in (int, float) else 0.0
                    total += product
            if shape == (1, 1) and any(array[0][0] is None for array in arrays):
                return ExcelError("#VALUE!")
            return total
        if name == "TRANSPOSE":
            if len(args) != 1:
                raise CalculationBlocked(f"TRANSPOSE requires one argument at {owner}")
            value = self._evaluate(args[0], sheet, owner, aggregate_operand=aggregate_operand)
            matrix = self._matrix(value)
            if isinstance(value, CellRange):
                matrix = [[0 if item is None else item for item in row] for row in matrix]
            result = [list(row) for row in zip(*matrix)]
            return self._aggregate_branch_value(result) if aggregate_operand else result
        if (name in {"YEAR", "DAY"} and len(args) == 1) or (name == "DATE" and len(args) == 3):
            from excel_to_act.steps.step4.modular_runtime import date_function_values

            values = [self._scalar(self._evaluate(arg, sheet, owner)) for arg in args]
            return date_function_values(name, values, self.workbook.epoch, ExcelError)
        if (text_arity := TEXT_ARITY.get(name.lower())) is not None:
            from excel_to_act.steps.step4 import modular_runtime

            minimum, maximum = text_arity
            if not minimum <= len(args) <= maximum:
                raise CalculationBlocked(f"invalid active {name} argument count at {owner}")
            values = [self._scalar(self._evaluate(arg, sheet, owner)) for arg in args]
            try:
                return modular_runtime.text_function_values(
                    name, values, self.workbook.text_compatibility_version, ExcelError)
            except modular_runtime.CalculationBlocked as exc:
                raise CalculationBlocked(f"{exc} at {owner}") from exc
        if name == "MOD" and len(args) == 2:
            from excel_to_act.steps.step4.modular_runtime import mod_values

            a, b = (self._scalar(self._evaluate(arg, sheet, owner)) for arg in args)
            return mod_values(a, b, ExcelError)
        if name == "ISNUMBER" and len(args) == 1:
            from excel_to_act.steps.step4.modular_runtime import is_number

            value = self._evaluate(args[0], sheet, owner, aggregate_operand=aggregate_operand)
            if isinstance(value, list) or isinstance(value, CellRange) and not value.single:
                return [[is_number(item) for item in row] for row in self._matrix(value)]
            return is_number(self._scalar(value))
        if name == "INDEX" and len(args) in {2, 3}:
            return self._index(args, sheet, owner, match_vector=match_vector)
        if name == "MATCH":
            return self._match(args, sheet, owner, aggregate_operand)
        if name == "VLOOKUP":
            return self._vlookup(args, sheet, owner)
        if name == "OFFSET":
            return self._offset(args, sheet, owner)
        if name == "INDIRECT":
            return self._indirect(args, sheet, owner)
        raise CalculationBlocked(f"unsupported active function {name} at {owner}")

    def _matrix(self, value: Any) -> list[list[Any]]:
        if isinstance(value, CellRange):
            return self._range_values(value)
        if isinstance(value, list):
            return value
        return [[self._scalar(value)]]

    def _index(self, args, sheet, owner, *, match_vector):
        from excel_to_act.steps.step4.modular_runtime import index_selected, index_window

        value = self._evaluate(args[0], sheet, owner, aggregate_operand="INDEX")
        row, *column = [self._scalar(self._evaluate(arg, sheet, owner)) for arg in args[1:]]
        if isinstance(value, ExcelError):
            return value
        if isinstance(value, CellRange):
            shape = (value.max_row - value.min_row + 1, value.max_col - value.min_col + 1)
        else:
            matrix = self._matrix(value)
            shape = (len(matrix), len(matrix[0]) if matrix else 0)
        expected = _source_index_window(shape, row, column)
        selection = index_window(shape, row, column, error_type=ExcelError)
        if expected is _UNPROVED:
            self._record_path(
                owner,
                "INDEX",
                {
                    "unverified": "INDEX selector coercion is outside the independent integer rule",
                    "event": not isinstance(selection, ExcelError),
                },
            )
        elif expected is not None:
            self._record_path(owner, "INDEX", *expected, self._lookup_origin(value))
        if isinstance(selection, ExcelError):
            return selection
        start, size, whole_axis = selection
        if isinstance(value, CellRange):
            first_row, first_col = value.min_row + start[0], value.min_col + start[1]
            reads = []
            self._record_path(owner, "INDEX_READ", reads)
            inherited = getattr(value, "read_paths", ())
            result = IndexedRange(
                value.sheet,
                first_row,
                first_col,
                first_row + size[0] - 1,
                first_col + size[1] - 1,
                (*inherited, reads),
            )
            if self._power_sites:
                self._record_power_selection(args, owner, result)
            return result
        if (site := self._power_sites.get(id(args))) is not None:
            self._power_selections[owner.casefold()][site] = (args[0],)
        return index_selected(matrix, start, size, keep_vector=match_vector and whole_axis)

    def _match(self, args: list[Any], sheet: str, owner: str, aggregate_operand: str | None) -> Any:
        from excel_to_act.steps.step4.modular_runtime import exact_match, match_error_result

        if len(args) not in {2, 3}:
            raise CalculationBlocked(f"MATCH requires two or three arguments at {owner}")
        needle = self._evaluate(args[0], sheet, owner, aggregate_operand=aggregate_operand)
        array_needle = isinstance(needle, list) or isinstance(needle, CellRange) and not needle.single
        if not array_needle:
            needle = self._scalar(needle)
        lookup_range = self._evaluate(args[1], sheet, owner, aggregate_operand="MATCH", match_vector=True)
        if isinstance(needle, ExcelError):
            return needle
        keys = self._matrix(needle) if array_needle else None
        if isinstance(lookup_range, ExcelError):
            return match_error_result(keys, lookup_range, ExcelError)
        mode_value = self._scalar(self._evaluate(args[2], sheet, owner)) if len(args) == 3 else 1
        if isinstance(mode_value, ExcelError):
            return match_error_result(keys, mode_value, ExcelError)
        try:
            mode = int(_number(mode_value))
        except (CalculationBlocked, OverflowError, ValueError):
            return match_error_result(keys, ExcelError("#VALUE!"), ExcelError)
        if (mode not in {-1, 0, 1} or not isinstance(lookup_range, (CellRange, list))
                or isinstance(lookup_range, CellRange) and lookup_range.min_row != lookup_range.max_row
                and lookup_range.min_col != lookup_range.max_col):
            return match_error_result(keys, ExcelError("#N/A"), ExcelError)
        matrix = self._matrix(lookup_range)
        if not matrix or len(matrix) > 1 and len(matrix[0]) > 1:
            return match_error_result(keys, ExcelError("#N/A"), ExcelError)
        values = [item for row in matrix for item in row]
        if array_needle and mode != 0:
            raise CalculationBlocked(f"array MATCH requires exact mode at {owner}")
        lookup = {"formula_cell": owner, "function": "MATCH",
                  "lookup_value": _json_value(needle if keys is None else keys), "match_type": mode}
        if isinstance(lookup_range, CellRange):
            lookup["lookup_range"] = lookup_range.address
            self.lookups.append(lookup)
        if mode == 0:
            result = exact_match(needle if keys is None else keys, values, ExcelError, epoch=self.workbook.epoch)
            if keys is None:
                expected = _source_exact_match(needle, values, len(values))
            else:
                expected = [
                    [_source_exact_match(key, values, len(values)) for key in row] for row in keys
                ]
            if (
                expected is _UNPROVED
                or isinstance(expected, list)
                and any(item is _UNPROVED for row in expected for item in row)
            ):
                self._record_path(
                    owner,
                    "MATCH",
                    {
                        "unverified": "MATCH key coercion or wildcard is outside the independent exact scan"
                    },
                )
            else:
                self._record_path(
                    owner, "MATCH", _json_value(expected), self._lookup_origin(lookup_range)
                )
            if isinstance(lookup_range, CellRange):
                lookup["matched_index"] = _json_value(result)
                if isinstance(result, int):
                    lookup["matched_row"] = lookup_range.min_row + (result - 1 if len(matrix) > 1 else 0)
            return result
        label = lookup_range.address if isinstance(lookup_range, CellRange) else "array constant"
        if mode == 1:
            index = next((i for i in range(len(values) - 1, -1, -1)
                          if not isinstance(values[i], ExcelError) and _excel_compare(values[i], needle) <= 0), None)
            if index is not None and any(_excel_compare(values[i], values[i + 1]) > 0 for i in range(len(values) - 1)):
                raise CalculationBlocked(f"MATCH approximate lookup range is not ascending at {owner}: {label}")
        else:
            index = next((i for i, value in enumerate(values) if not isinstance(value, ExcelError) and _excel_compare(value, needle) >= 0), None)
            if index is not None and any(_excel_compare(values[i], values[i + 1]) < 0 for i in range(len(values) - 1)):
                raise CalculationBlocked(f"MATCH reverse approximate lookup range is not descending at {owner}: {label}")
        result = index + 1 if index is not None else ExcelError("#N/A")
        self._record_path(owner, "MATCH", _json_value(result), self._lookup_origin(lookup_range))
        return result

    def _vlookup(self, args: list[Any], sheet: str, owner: str) -> Any:
        from excel_to_act.steps.step4.modular_runtime import (
            exact_match, exact_vlookup_column, exact_vlookup_scalar_error, vlookup_column_error, vlookup_mode,
        )

        if len(args) not in {3, 4}:
            raise CalculationBlocked(f"VLOOKUP requires three or four arguments at {owner}")
        needle = self._scalar(self._evaluate(args[0], sheet, owner))
        table = self._evaluate(args[1], sheet, owner)
        column_operand = self._evaluate(args[2], sheet, owner, lookup_column=True)
        column_value = self._scalar(column_operand)
        mode_value = self._scalar(self._evaluate(args[3], sheet, owner)) if len(args) == 4 else True
        approximate = vlookup_mode(needle, table, column_value, mode_value, ExcelError)
        if isinstance(approximate, ExcelError):
            return approximate
        exact = not approximate

        def record(keys, size, width):
            position = _source_vlookup_position(needle, keys, size, column_value, mode_value)
            if position is _UNPROVED:
                self._record_path(
                    owner,
                    "VLOOKUP",
                    {
                        "unverified": "VLOOKUP key, mode, return column or unread keys are outside the independent scan"
                    },
                )
            elif position[0] is None or 1 <= position[1] <= width:
                self._record_path(owner, "VLOOKUP", *position, self._lookup_origin(table))
                row, column = position
                if row is not None:
                    addresses = (
                        [
                            self._address(
                                table.sheet.casefold(),
                                table.min_row + row,
                                table.min_col + column - 1,
                            )
                        ]
                        if isinstance(table, CellRange)
                        else []
                    )
                    self._record_path(owner, "VLOOKUP_READ", addresses)

        if exact:
            column_reference = isinstance(column_operand, CellRange) and column_operand.single
            column = exact_vlookup_column(column_value, ExcelError, reference=column_reference)
            if isinstance(column, ExcelError):
                return column
            if isinstance(table, list) and table and table[0]:
                candidates = [row[0] for row in table]
                selected = exact_match(needle, candidates, ExcelError)
                column_error = vlookup_column_error(column, len(table[0]), ExcelError)
                if isinstance(selected, ExcelError) or column_error is None:
                    record(candidates, len(table), len(table[0]))
                if isinstance(selected, ExcelError):
                    return selected
                if column_error is not None:
                    return column_error
                result = table[selected - 1][column - 1]
                return 0 if result is None else result
        else:
            if not isinstance(column_value, (int, float)):
                return ExcelError("#VALUE!")
            column = int(column_value)
        if not isinstance(table, CellRange):
            if exact and (error := exact_vlookup_scalar_error(table, ExcelError)) is not None:
                return error
            return ExcelError("#VALUE!")
        width = table.max_col - table.min_col + 1
        column_error = vlookup_column_error(column, width, ExcelError)
        if not exact and column_error is not None:
            return column_error
        keys = (
            self._reference_cell(table, row, table.min_col, dependency=False)
            for row in range(table.min_row, table.max_row + 1)
        )
        size = table.max_row - table.min_row + 1
        match_index: int | None = None
        if exact:
            observed_keys = []

            def observed():
                for key in keys:
                    observed_keys.append(key)
                    yield key

            selected = exact_match(needle, observed(), ExcelError)
            if column_error is not None:
                end = table.min_row + selected - 1 if isinstance(selected, int) else table.max_row
                key_column = CellRange(table.sheet, table.min_row, table.min_col, end, table.min_col)
                self._record_edge(key_column.address, "range_read")
                if isinstance(selected, ExcelError):
                    record(observed_keys, size, width)
                return selected if isinstance(selected, ExcelError) else column_error
            if isinstance(selected, int):
                match_index = selected - 1
        else:
            observed_keys = keys = list(keys)
            candidate_start = 0
            if (isinstance(needle, (int, float)) and keys and isinstance(keys[0], str)
                    and len(keys) > 1 and all(isinstance(key, (int, float)) for key in keys[1:])):
                # Native approximate VLOOKUP ignores a leading text header for numeric keys.
                candidate_start = 1
            key_error = next((key for key in keys if isinstance(key, ExcelError)), None)
            if key_error is not None:
                key_column = CellRange(table.sheet, table.min_row, table.min_col, table.max_row, table.min_col)
                self._record_edge(key_column.address, "range_read")
                return key_error
            sorted_keys = keys[candidate_start:]
            if any(_excel_compare(sorted_keys[i], sorted_keys[i + 1]) > 0 for i in range(len(sorted_keys) - 1)):
                raise CalculationBlocked(f"VLOOKUP approximate lookup range is not ascending at {owner}: {table.address}")
            selected = next((i for i in range(len(sorted_keys) - 1, -1, -1)
                             if _excel_compare(sorted_keys[i], needle) <= 0), None)
            match_index = selected + candidate_start if selected is not None else None
        self._record_edge(table.address, "lookup_table")
        self.lookups.append({"formula_cell": owner, "function": "VLOOKUP", "lookup_value": _json_value(needle),
                             "table_range": table.address, "lookup_column": 1,
                             "return_column": column, "match_mode": "exact" if exact else "approximate",
                             "matched_row": table.min_row + match_index if match_index is not None else None})
        record(observed_keys, size, width)
        if match_index is None:
            return ExcelError("#N/A")
        # Only the selected return cell is evaluated; unselected columns may contain GP feedback.
        result = self._reference_cell(
            table, table.min_row + match_index, table.min_col + column - 1, dependency=False
        )
        return 0 if result is None else result

    def _offset(self, args: list[Any], sheet: str, owner: str) -> Any:
        if len(args) not in {3, 4, 5}:
            raise CalculationBlocked(f"OFFSET requires three to five arguments at {owner}")
        base = self._evaluate(args[0], sheet, owner)
        if isinstance(base, ExcelError):
            return base
        if not isinstance(base, CellRange):
            return ExcelError("#VALUE!")
        values = [self._scalar(self._evaluate(arg, sheet, owner)) for arg in args[1:]]
        if error := next((value for value in values if isinstance(value, ExcelError)), None):
            return error
        try:
            row_offset, col_offset = int(_number(values[0])), int(_number(values[1]))
            height = int(_number(values[2])) if len(args) >= 4 and args[3] != ("literal", None) else None
            width = int(_number(values[3])) if len(args) >= 5 and args[4] != ("literal", None) else None
        except (ValueError, OverflowError):
            return ExcelError("#VALUE!")
        result = offset_reference(base, row_offset, col_offset, height, width)
        if result is None:
            return ExcelError("#REF!")
        record = {"formula_cell": owner, "function": "OFFSET", "base": base.address,
                  "row_offset": row_offset, "column_offset": col_offset, "selected_range": result.address}
        if (site := self._record_power_selection(args, owner, result)) is not None:
            record["site"] = site
        self.dynamic_ranges.append(record)
        self._record_path(
            owner,
            "OFFSET",
            result.sheet.casefold(),
            result.min_row,
            result.min_col,
            result.max_row - result.min_row + 1,
            result.max_col - result.min_col + 1,
        )
        reads = []
        self._record_path(owner, "OFFSET_READ", reads)
        return _track_reference_reads(result, reads)

    def _indirect(self, args: list[Any], sheet: str, owner: str) -> Any:
        if len(args) not in {1, 2}:
            raise CalculationBlocked(f"INDIRECT requires one or two arguments at {owner}")
        text = self._scalar(self._evaluate(args[0], sheet, owner))
        if isinstance(text, ExcelError):
            return text
        a1 = self._scalar(self._evaluate(args[1], sheet, owner)) if len(args) == 2 else True
        if isinstance(a1, ExcelError):
            return a1
        if not _truthy(a1):
            raise CalculationBlocked(f"INDIRECT R1C1 syntax is unsupported at {owner}")
        if not isinstance(text, str):
            return ExcelError("#REF!")
        reference = _parse_reference(text, sheet)
        if reference is None:
            if "!" in text or "[" in text or "]" in text:
                raise CalculationBlocked(f"unsupported or external INDIRECT reference {text!r} at {owner}")
            value = self._name(text, sheet)
        else:
            value = reference
        record = {"formula_cell": owner, "function": "INDIRECT", "text": text,
                  "selected_range": value.address if isinstance(value, CellRange) else None}
        if (site := self._record_power_selection(args, owner, value, text if reference is None else None)) is not None:
            record["site"] = site
        self.dynamic_ranges.append(record)
        if isinstance(value, CellRange):
            self._record_path(
                owner,
                "INDIRECT",
                value.sheet.casefold(),
                value.min_row,
                value.min_col,
                value.max_row - value.min_row + 1,
                value.max_col - value.min_col + 1,
            )
        return value


_ISO_DATE_PREFIX = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")


def _numeric_text_value(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    try:
        return _aggregate_text_number(value)
    except ValueError:
        return ExcelError("#VALUE!")


def _number(value: Any) -> float:
    if value is None:
        return 0.0
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        if value == "":
            return 0.0
        try:
            return float(value)
        except ValueError as exc:
            raise CalculationBlocked(f"unsupported text-to-number coercion: {value!r}") from exc
    raise CalculationBlocked(f"unsupported numeric value type: {type(value).__name__}")


_UNPROVED = object()


def _source_if_arm(value):
    if value is None:
        return 2
    if type(value) in (bool, int, float):
        return 1 if value else 2
    if isinstance(value, str):
        return {"true": 1, "false": 2}.get(value.casefold(), 0)
    return 0


def _source_error_arm(name, value):
    return 2 if isinstance(value, ExcelError) and (name == "IFERROR" or value.code == "#N/A") else 1


def _source_error_arms(name, rows):
    return [[_source_error_arm(name, value) for value in row] for row in rows]


def _source_index_window(shape, row, column):
    # Only integral selectors use this proof. Their source grid positions need no runtime coercion.
    height, width = shape
    selectors = [0 if value is None else value for value in (row, *column)]
    if any(
        type(value) not in (int, float, bool) or not math.isfinite(value) or int(value) != value
        for value in selectors
    ):
        return _UNPROVED
    r = int(selectors[0])
    c = int(selectors[1]) if column else 0
    if not column and height == 1 < width:
        r, c = 1, r
    if not 0 <= r <= height or not 0 <= c <= width:
        return None
    return max(r - 1, 0), max(c - 1, 0), 1 if r else height, 1 if c else width


def _source_exact_match(needle, values, total):
    if isinstance(needle, ExcelError):
        return needle
    if needle is None:
        needle = 0
    if type(needle) is str and (not needle.isascii() or any(mark in needle for mark in "*?~")):
        return _UNPROVED
    if type(needle) not in (int, float, bool, str):
        return _UNPROVED
    if type(needle) is float and not math.isfinite(needle):
        return _UNPROVED
    for index, key in enumerate(values, 1):
        if type(needle) is str and isinstance(key, str):
            if not key.isascii():
                return _UNPROVED
            matches = needle.lower() == key.lower()
        elif type(needle) in (int, float):
            matches = type(key) in (int, float) and needle == key
        else:
            matches = type(needle) is type(key) and needle == key
        if matches:
            return index
    return ExcelError("#N/A") if len(values) == total else _UNPROVED


def _source_vlookup_position(needle, keys, total, column, mode):
    if isinstance(mode, str) and mode.isascii() and mode.lower() in {"true", "false"}:
        mode = mode.lower() == "true"
    if mode is not None and type(mode) not in (bool, int, float):
        return _UNPROVED
    if column is None and not mode:
        column = 0
    if type(column) not in (bool, int, float) or not math.isfinite(column):
        return _UNPROVED
    if mode:
        if len(keys) != total or type(needle) not in (int, float):
            return _UNPROVED
        start = int(bool(keys and isinstance(keys[0], str)))
        ordered = keys[start:]
        if not ordered or any(
            type(key) not in (int, float) or not math.isfinite(key) for key in ordered
        ):
            return _UNPROVED
        if any(left > right for left, right in zip(ordered, ordered[1:])):
            return _UNPROVED
        match = next(
            (index for index in range(total - 1, start - 1, -1) if keys[index] <= needle), None
        )
    else:
        index = _source_exact_match(needle, keys, total)
        if index is _UNPROVED:
            return _UNPROVED
        match = index - 1 if isinstance(index, int) else None
    return match, int(column)


def _truthy(value: Any) -> bool:
    if isinstance(value, ExcelError):
        return False
    if value is None:
        return False
    if isinstance(value, str):
        return value != ""
    return bool(value)


def _excel_compare(left: Any, right: Any) -> int:
    if isinstance(left, ExcelError) or isinstance(right, ExcelError):
        if isinstance(left, ExcelError) and isinstance(right, ExcelError) and left.code == right.code:
            return 0
        raise CalculationBlocked("Excel error encountered in lookup comparison")
    if left is None:
        left = 0
    if right is None:
        right = 0
    if isinstance(left, str) and isinstance(right, str):
        left_value, right_value = left.casefold(), right.casefold()
    elif isinstance(left, (int, float, bool)) and isinstance(right, (int, float, bool)):
        left_value, right_value = float(left), float(right)
    elif isinstance(left, str) and isinstance(right, (int, float, bool)):
        return -1
    elif isinstance(right, str) and isinstance(left, (int, float, bool)):
        return 1
    else:
        type_order = {bool: 0, int: 0, float: 0, str: 1, datetime: 2, date: 2}
        left_rank = type_order.get(type(left), 3)
        right_rank = type_order.get(type(right), 3)
        if left_rank != right_rank:
            return (left_rank > right_rank) - (left_rank < right_rank)
        left_value, right_value = str(left).casefold(), str(right).casefold()
    return (left_value > right_value) - (left_value < right_value)


def _binary(operator: str, left: Any, right: Any, *, aggregate_operand: bool = False, epoch=None,
            legacy_concat=False, legacy_coercion=False) -> Any:
    if epoch is not None and (
            (isinstance(left, str) and _ISO_DATE_PREFIX.match(left))
            or (isinstance(right, str) and _ISO_DATE_PREFIX.match(right))):
        from excel_to_act.steps.step4.modular_runtime import iso_date_serial

        left = iso_date_serial(left, epoch) if isinstance(left, str) else left
        right = iso_date_serial(right, epoch) if isinstance(right, str) else right
    if not legacy_coercion:
        if operator in NUMERIC_BINARY:
            return numeric_binary(operator, left, right, ExcelError)
        from excel_to_act.steps.step4.modular_runtime import binary_values

        return binary_values(operator, left, right, error_type=ExcelError)
    if aggregate_operand and operator in {"+", "-", "*", "/", "^"}:
        left, right = _numeric_text_value(left), _numeric_text_value(right)
    if isinstance(left, ExcelError):
        return left
    if isinstance(right, ExcelError):
        return right
    if operator == "&":
        if legacy_concat:
            return ("" if left is None else str(left)) + ("" if right is None else str(right))
        from excel_to_act.steps.step4.modular_runtime import _excel_text

        return _excel_text(left) + _excel_text(right)
    if operator in {"=", "<>", "<", ">", "<=", ">="}:
        from excel_to_act.steps.step4.modular_runtime import array_compare

        return array_compare(operator, left, right, ExcelError)
    try:
        first, second = _number(left), _number(right)
    except CalculationBlocked:
        return ExcelError("#VALUE!")
    if operator == "+":
        return first + second
    if operator == "-":
        return first - second
    if operator == "*":
        return first * second
    if operator == "/":
        return ExcelError("#DIV/0!") if second == 0 else first / second
    if operator == "^":
        return numeric_binary(operator, first, second, ExcelError)
    raise CalculationBlocked(f"unsupported operator {operator!r}")


def _unary(operator, value, aggregate_operand, legacy_calculation=False):
    if not legacy_calculation:
        if aggregate_operand and aggregate_operand != "SUMPRODUCT" and value is None:
            value = 0
        return numeric_unary(operator, value, ExcelError)
    if isinstance(value, ExcelError):
        return value
    if aggregate_operand:
        if operator == "+":
            return 0 if value is None else value
        value = _numeric_text_value(value)
        if isinstance(value, ExcelError):
            return value
    number = _number(value)
    if operator == "%":
        return number / 100.0
    return number if operator == "+" else -number


def _array_binary(operator: str, left: Any, right: Any, evaluator: FormulaEvaluator, *,
                  aggregate_operand: str | None = None) -> Any:
    left_multi = isinstance(left, CellRange) and not left.single or isinstance(left, list)
    right_multi = isinstance(right, CellRange) and not right.single or isinstance(right, list)
    comparison = operator in {"=", "<>", "<", ">", "<=", ">="}
    array_comparison = comparison and (left_multi or right_multi or aggregate_operand == "SUMPRODUCT")
    epoch = evaluator.workbook.epoch if operator in {"+", "-"} else None
    legacy_concat = operator == "&" and evaluator.legacy_calculation
    if not left_multi and not right_multi and not array_comparison:
        return _binary(operator, evaluator._scalar(left), evaluator._scalar(right),
                       aggregate_operand=bool(aggregate_operand), epoch=epoch, legacy_concat=legacy_concat,
                       legacy_coercion=evaluator.legacy_calculation)

    from excel_to_act.steps.step4.modular_runtime import array_binary_values, array_compare

    apply = (partial(array_compare, error_type=ExcelError, epoch=evaluator.workbook.epoch) if array_comparison
             else partial(_binary, aggregate_operand=bool(aggregate_operand), epoch=epoch, legacy_concat=legacy_concat,
                          legacy_coercion=evaluator.legacy_calculation))
    if not left_multi and not right_multi:
        return apply(operator, evaluator._scalar(left), evaluator._scalar(right))
    return array_binary_values(operator, evaluator._matrix(left), evaluator._matrix(right), apply, ExcelError)


def _json_value(value: Any) -> Any:
    if isinstance(value, ExcelError):
        return {"excel_error": value.code}
    if isinstance(value, CellRange):
        return {"range": value.address}
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, list):
        return [[_json_value(item) for item in row] if isinstance(row, list) else _json_value(row) for row in value]
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return value


def _hash_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _within(path: Path, parent: Path) -> bool:
    try:
        path.relative_to(parent)
        return True
    except ValueError:
        return False


def _validate_output_path(out_dir: Path, workbook_path: Path, *bound_files: Path) -> Path:
    out = out_dir.expanduser().resolve()
    source = workbook_path.expanduser().resolve()
    if _within(out, source.parent) or _within(source, out):
        raise ValueError("output directory must stay outside the source workbook directory")
    for bound in bound_files:
        resolved = bound.expanduser().resolve()
        if _within(out, resolved.parent) or _within(resolved, out):
            raise ValueError(f"output directory overlaps a bound input directory: {resolved.parent}")
    return out


def _atomic_write(path: Path, content: bytes) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_bytes(content)
    temporary.replace(path)


def _json_bytes(value: Any) -> bytes:
    return (json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True, default=str) + "\n").encode("utf-8")


def _formula_signature(formula: Any) -> tuple[tuple[str, str, str], ...] | None:
    if not isinstance(formula, str) or not formula.startswith("="):
        return None
    try:
        return tuple(
            (token.type, token.subtype,
             "IFNA(" if (token.type == "FUNC" and token.subtype == "OPEN"
                         and token.value.upper() in {"IFNA(", "_XLFN.IFNA("}) else token.value)
            for token in Tokenizer(formula).items if token.type not in {"WSPACE", "WHITE-SPACE"}
        )
    except (TokenizerError, IndexError):
        return None


def _matches_value(actual: Any, expected: Any, *, abs_tol: float, rel_tol: float) -> bool:
    if isinstance(actual, dict) or isinstance(expected, dict):
        return (isinstance(actual, dict) and isinstance(expected, dict)
                and set(actual) == set(expected) == {"excel_error"}
                and actual["excel_error"] == expected["excel_error"])
    if isinstance(actual, bool) or isinstance(expected, bool):
        return actual is expected
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return math.isclose(float(actual), float(expected), rel_tol=rel_tol, abs_tol=abs_tol)
    return actual == expected


def _read_primary_inputs(evaluator: FormulaEvaluator, expected: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    worksheet = evaluator.workbook["Main"]
    actual: dict[str, Any] = {}
    mismatches: list[dict[str, Any]] = []
    for address, expected_record in expected.items():
        cell = worksheet[address]
        value = _json_value(evaluator._source_value(cell.value, cell.data_type))
        actual[address] = {"value": value, "formula": cell.value if cell.data_type == "f" else None}
        if cell.data_type == "f" or not _matches_value(value, expected_record.get("value"), abs_tol=0.0, rel_tol=0.0):
            mismatches.append({"cell": f"Main!{address}", "expected": expected_record.get("value"),
                               "actual": value, "formula_cell": cell.data_type == "f"})
    return actual, mismatches


def _baseline_matrices(baseline: dict[str, Any]) -> tuple[list[list[Any]], list[list[Any]]]:
    values = baseline.get("premium_values_B9_CD115")
    formulas = baseline.get("premium_formulas_B9_CD115")
    ranges = baseline.get("ranges", {})
    record = ranges.get("Premium!B9:CD115") if isinstance(ranges, dict) else None
    if isinstance(values, list) and isinstance(formulas, list):
        errors = baseline.get("premium_errors_B9_CD115")
        if not isinstance(errors, list) and isinstance(record, dict):
            errors = record.get("excel_errors")
        if isinstance(errors, list) and len(errors) == len(values) and all(len(error_row) == len(value_row)
                                                                           for error_row, value_row in zip(errors, values)):
            values = [[{"excel_error": error} if error else value for value, error in zip(value_row, error_row)]
                      for value_row, error_row in zip(values, errors)]
        return values, formulas
    if isinstance(record, dict) and isinstance(record.get("values"), list) and isinstance(record.get("formulas"), list):
        values = record["values"]
        errors = record.get("excel_errors")
        if isinstance(errors, list) and len(errors) == len(values) and all(len(error_row) == len(value_row)
                                                                           for error_row, value_row in zip(errors, values)):
            values = [[{"excel_error": error} if error else value for value, error in zip(value_row, error_row)]
                      for value_row, error_row in zip(values, errors)]
        return values, record["formulas"]
    raise ValueError("baseline must include the finite Premium!B9:CD115 comparison range")


def _trace_markdown(trace: dict[str, Any]) -> str:
    lines = ["# Active GP dependency trace", "", f"Source SHA-256: `{trace['source_sha256']}`", "",
             f"Evaluated cells: {len(trace['cells'])}; dependency records: {len(trace['edges'])}; "
             f"lookups: {len(trace['lookups'])}; branches: {len(trace['branches'])}.", "",
             "## Selected names", ""]
    lines.extend(f"- `{item['name']}` ({item['scope']}): `{item.get('destination') or item['definition']}`"
                 for item in trace["names"][:100])
    if len(trace["names"]) > 100:
        lines.append(f"- {len(trace['names']) - 100} more names are listed in the JSON trace.")
    lines.extend(["", "## Dynamic ranges", ""])
    lines.extend(f"- `{item.get('formula_cell')}` selected `{item.get('selected_range')}` via {item.get('function', 'range expression')}"
                 for item in trace["dynamic_ranges"][:100])
    if len(trace["dynamic_ranges"]) > 100:
        lines.append(f"- {len(trace['dynamic_ranges']) - 100} more ranges are listed in the JSON trace.")
    lines.extend(["", "## Lookup results", ""])
    lines.extend(f"- `{item['formula_cell']}` {item['function']} `{item.get('table_range', item.get('lookup_range'))}`, "
                 f"return column {item.get('return_column', 'n/a')} ({item.get('return_header') or 'unlabeled'}), "
                 f"{item.get('match_mode', item.get('match_type'))}; row {item.get('matched_row', 'n/a')}"
                 for item in trace["lookups"][:100])
    if len(trace["lookups"]) > 100:
        lines.append(f"- {len(trace['lookups']) - 100} more lookups are listed in the JSON trace.")
    lines.extend(["", "## Branch outcomes", ""])
    lines.extend(f"- `{item['formula_cell']}` {item['function']}: argument {item.get('selected_argument')}; "
                 f"condition/error `{item.get('condition', item.get('caught_error'))}`"
                 for item in trace["branches"][:100])
    if len(trace["branches"]) > 100:
        lines.append(f"- {len(trace['branches']) - 100} more branch records are listed in the JSON trace.")
    lines.extend(["", "## Evaluated-cell examples", "", "| Address | Role | Value |", "|---|---|---|"])
    lines.extend(f"| `{item['address']}` | {item['role']} | `{json.dumps(item.get('value'), ensure_ascii=False, default=str)}` |"
                 for item in trace["cells"][:100])
    if len(trace["cells"]) > 100:
        lines.append(f"\n{len(trace['cells']) - 100} more cell records are listed in the JSON trace.")
    return "\n".join(lines) + "\n"


def _result_markdown(result: dict[str, Any]) -> str:
    lines = ["# GP calculation result", "", f"Status: **{result['status']}**", "",
             f"Source: `{result.get('source_path')}`", f"Source SHA-256: `{result.get('source_sha256')}`", ""]
    if result.get("status") in {"pass", "fail"} and result.get("computed"):
        lines.extend(["## Computed values", "", "| Item | Python result | Excel baseline |", "|---|---:|---:|"])
        for name, actual in result["computed"].items():
            expected = result["reconciliation"]["root_values"].get(name, {}).get("expected")
            lines.append(f"| {name} | {actual} | {expected} |")
        lines.extend(["", f"Compared {result['reconciliation']['compared_premium_formulas']} reached Premium formulas "
                      f"and {result['reconciliation']['annual_value_count']} annual values against native Excel.", "",
                      f"Tolerance: absolute {result['reconciliation']['abs_tol']}; relative {result['reconciliation']['rel_tol']}.", "",
                      "The evaluator used source literals and formula text. Stored formula caches were not loaded."])
        if result["reconciliation"]["mismatches"]:
            lines.extend(["", "## Mismatches", "", "```json",
                          json.dumps(result["reconciliation"]["mismatches"][:50], ensure_ascii=False, indent=2), "```"])
    elif result.get("reason"):
        lines.extend(["## Blocker", "", result["reason"]])
    return "\n".join(lines) + "\n"


def _lookup_headers(evaluator: FormulaEvaluator) -> None:
    for lookup in evaluator.lookups:
        table = _parse_reference(lookup.get("table_range", ""), "") if lookup.get("table_range") else None
        if table is None or "return_column" not in lookup:
            continue
        if table.sheet == "Benefit_Table":
            header_row = 3
        else:
            header_row = table.min_row
        lookup["return_header"] = evaluator.workbook[table.sheet].cell(
            header_row, table.min_col + lookup["return_column"] - 1).value


def calculate_gp(workbook_path: Path, baseline_path: Path, out_dir: Path, *, target: str = "GP",
                 abs_tol: float = 1e-10, rel_tol: float = 1e-9) -> dict[str, Any]:
    """Evaluate the active saved-scenario GP path and reconcile it to native Excel."""
    source = workbook_path.expanduser().resolve()
    baseline_file = baseline_path.expanduser().resolve()
    try:
        out = _validate_output_path(out_dir, source, baseline_file)
    except ValueError as exc:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": str(exc)}
    if target != "GP":
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "the current runtime supports only the exact GP target at Premium!J1"}
    if not source.is_file() or not baseline_file.is_file():
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "source workbook or native Excel baseline does not exist"}
    source_hash = _hash_file(source)
    try:
        baseline = json.loads(baseline_file.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": f"cannot read native Excel baseline: {exc}"}
    if not isinstance(baseline, dict):
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "native Excel baseline must be a JSON object"}
    if (baseline.get("schema_version") != "gp.excel_oracle.v1" or baseline.get("tool") != "step5.oracle"
            or baseline.get("status") != "pass" or baseline.get("engine") != "Microsoft Excel"):
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "baseline must be a successful gp.excel_oracle.v1 step5.oracle result from Microsoft Excel"}
    if baseline.get("source_sha256") != source_hash or baseline.get("source_copy_sha256") != source_hash:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "native Excel baseline source hash and source-copy hash must both match the workbook"}
    if not has_native_macro_policy(baseline) or baseline.get("input_overrides") != []:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "baseline must use a macro-disabled full rebuild with no input overrides"}
    expected_inputs = baseline.get("primary_inputs")
    required_inputs = {"C3", "C4", "C6", "C7", "C8", "J48", "O26"}
    if (not isinstance(expected_inputs, dict) or set(expected_inputs) != required_inputs
            or any(not isinstance(record, dict) or "value" not in record for record in expected_inputs.values())):
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "native Excel baseline must include values for all seven saved primary inputs"}
    try:
        expected_values, expected_formulas = _baseline_matrices(baseline)
        if len(expected_values) != 107 or any(len(row) != 81 for row in expected_values) or len(expected_formulas) != 107 or any(len(row) != 81 for row in expected_formulas):
            raise ValueError("baseline Premium!B9:CD115 must be a 107 by 81 finite matrix")
    except ValueError as exc:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": str(exc)}

    evaluator: FormulaEvaluator | None = None
    input_mismatches: list[dict[str, Any]] = []
    source_inputs: dict[str, Any] = {}
    trace: dict[str, Any] = {}
    try:
        evaluator = FormulaEvaluator(source)
        source_inputs, input_mismatches = _read_primary_inputs(evaluator, expected_inputs)
        if input_mismatches:
            raise ValueError(f"saved scenario inputs differ from native baseline: {input_mismatches}")
        computed_values = {
            "AnnuityDue": evaluator.evaluate_cell("Premium", 1, 8, dependency=False),
            "PVLoading": evaluator.evaluate_cell("Premium", 2, 8, dependency=False),
            "PVFB": evaluator.evaluate_cell("Premium", 3, 8, dependency=False),
            "GP": evaluator.evaluate_cell("Premium", 1, 10, dependency=False),
        }
        _lookup_headers(evaluator)
        mismatches: list[dict[str, Any]] = []
        root_values: dict[str, Any] = {}
        root_cells = {"AnnuityDue": "H1", "PVLoading": "H2", "PVFB": "H3", "GP": "J1"}
        after = baseline.get("after_full_rebuild", {})
        for name, actual in computed_values.items():
            cell_address = root_cells[name]
            expected_record = after.get(cell_address) if isinstance(after, dict) else None
            expected = expected_record.get("value") if isinstance(expected_record, dict) else None
            if isinstance(expected_record, dict) and expected_record.get("excel_error"):
                expected = {"excel_error": expected_record["excel_error"]}
            formula_record = evaluator.cells.get(f"Premium!{cell_address}", {})
            expected_formula = expected_record.get("formula") if isinstance(expected_record, dict) else None
            formula_ok = expected_formula is None or _formula_signature(formula_record.get("formula")) == _formula_signature(expected_formula)
            value_ok = _matches_value(_json_value(actual), expected, abs_tol=abs_tol, rel_tol=rel_tol)
            root_values[name] = {"cell": cell_address, "actual": _json_value(actual), "expected": expected,
                                 "formula_matches": formula_ok, "matches": value_ok and formula_ok}
            if not value_ok or not formula_ok:
                mismatches.append({"cell": f"Premium!{cell_address}", "actual": _json_value(actual),
                                   "expected": expected, "formula_matches": formula_ok})

        compared = 0
        annual_compared = 0
        for address, record in evaluator.cells.items():
            if record.get("sheet") != "Premium":
                continue
            match = re.fullmatch(r"Premium!([A-Z]+)([0-9]+)", address)
            if match is None:
                continue
            column, row = column_index_from_string(match.group(1)), int(match.group(2))
            if (not (9 <= row <= 115 and 2 <= column <= 82)
                    or record.get("role") in {"source_value", "structural_blank"}):
                continue
            expected_formula = expected_formulas[row - 9][column - 2]
            expected_value = expected_values[row - 9][column - 2]
            formula_ok = _formula_signature(record.get("formula")) == _formula_signature(expected_formula)
            value_ok = _matches_value(record.get("value"), expected_value, abs_tol=abs_tol, rel_tol=rel_tol)
            compared += 1
            if 10 <= row <= 115 and (8 <= column <= 17 or 20 <= column <= 22 or 74 <= column <= 79):
                annual_compared += 1
            if not formula_ok or not value_ok:
                mismatches.append({"cell": address, "actual": record.get("value"), "expected": expected_value,
                                   "formula_matches": formula_ok})
        reconciliation = {"status": "pass" if not mismatches else "fail", "abs_tol": abs_tol,
                          "rel_tol": rel_tol, "root_values": root_values,
                          "compared_premium_formulas": compared, "annual_value_count": annual_compared,
                          "mismatches": mismatches}
        result = {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp",
                  "status": reconciliation["status"], "target": target, "target_location": "Premium!J1",
                  "source_path": str(source), "source_sha256": source_hash,
                  "scenario": {"id": "saved-workbook-configuration", "primary_inputs": source_inputs,
                               "input_overrides": []},
                  "baseline": {"path": str(baseline_file), "source_sha256": baseline.get("source_sha256"),
                               "engine": baseline.get("engine"), "engine_settings": baseline.get("engine_settings")},
                  "formula_cache_policy": _FORMULA_CACHE_POLICY,
                  "computed": {name: _json_value(value) for name, value in computed_values.items()},
                  "reconciliation": reconciliation,
                  "counts": {"evaluated_cells": len(evaluator.cells), "dependency_records": len(evaluator.edges),
                             "lookups": len(evaluator.lookups), "branches": len(evaluator.branches),
                             "dynamic_ranges": len(evaluator.dynamic_ranges),
                             "source_value_cells": sum(item["role"] == "source_value" for item in evaluator.cells.values()),
                             "calculated_formula_cells": sum(item["role"] not in {"source_value", "structural_blank"}
                                                             for item in evaluator.cells.values())}}
        trace = {"schema_version": "gp.active_trace.v1", "source_path": str(source), "source_sha256": source_hash,
                 "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
                 "cells": sorted(evaluator.cells.values(), key=lambda item: item["address"]),
                 "discovery_order": list(evaluator.cells),
                 "completion_order": [evaluator._address(evaluator.sheet_names[key[0]], key[1], key[2])
                                      for key in evaluator.cache],
                 "edges": sorted(evaluator.edges.values(), key=lambda item: (item["consumer"], item["prerequisite"])),
                 "names": sorted(evaluator.names.values(), key=lambda item: (item["scope"], item["name"])),
                 "lookups": evaluator.lookups, "branches": evaluator.branches,
                 "dynamic_ranges": evaluator.dynamic_ranges,
                 "source_error_values": [item for item in evaluator.cells.values()
                                         if isinstance(item.get("value"), dict) and "excel_error" in item["value"]]}
        trace.update(evaluator.execution_path_evidence())
    except (CalculationBlocked, ValueError, KeyError, TypeError) as exc:
        if input_mismatches:
            return {
                "schema_version": "gp.calculation_result.v1",
                "tool": "step3.gp",
                "status": "blocked",
                "target": target,
                "source_path": str(source),
                "source_sha256": source_hash,
                "reason": f"saved scenario does not match native baseline: {input_mismatches}",
                "input_mismatches": input_mismatches,
            }
        result = {
            "schema_version": "gp.calculation_result.v1",
            "tool": "step3.gp",
            "status": "blocked",
            "target": target,
            "target_location": "Premium!J1",
            "source_path": str(source),
            "source_sha256": source_hash,
            "reason": str(exc),
            "scenario": {"primary_inputs": source_inputs},
            "formula_cache_policy": _FORMULA_CACHE_POLICY,
            "input_mismatches": input_mismatches,
            "reconciliation": {"status": "blocked", "abs_tol": abs_tol, "rel_tol": rel_tol},
        }
        if evaluator is not None:
            _lookup_headers(evaluator)
            trace = {
                "schema_version": "gp.active_trace.v1",
                "source_path": str(source),
                "source_sha256": source_hash,
                "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
                "cells": sorted(evaluator.cells.values(), key=lambda item: item["address"]),
                "discovery_order": list(evaluator.cells),
                "completion_order": [
                    evaluator._address(evaluator.sheet_names[key[0]], key[1], key[2])
                    for key in evaluator.cache
                ],
                "edges": sorted(
                    evaluator.edges.values(),
                    key=lambda item: (item["consumer"], item["prerequisite"]),
                ),
                "names": sorted(
                    evaluator.names.values(), key=lambda item: (item["scope"], item["name"])
                ),
                "lookups": evaluator.lookups,
                "branches": evaluator.branches,
                "dynamic_ranges": evaluator.dynamic_ranges,
            }
            trace.update(evaluator.execution_path_evidence())
    finally:
        if evaluator is not None:
            evaluator.close()
    if _hash_file(source) != source_hash:
        return {"schema_version": "gp.calculation_result.v1", "tool": "step3.gp", "status": "blocked",
                "reason": "source workbook changed during calculation"}
    result_path = out / "gp_result.json"
    trace_path = out / "active_trace.json"
    result["artifacts"] = [str(result_path), str(out / "gp_result.md")]
    if trace:
        result["artifacts"].extend([str(trace_path), str(out / "active_trace.md")])
    _atomic_write(result_path, _json_bytes(result))
    _atomic_write(out / "gp_result.md", _result_markdown(result).encode("utf-8"))
    if trace:
        _atomic_write(trace_path, _json_bytes(trace))
        _atomic_write(out / "active_trace.md", _trace_markdown(trace).encode("utf-8"))
    return result


def _oracle_markdown(result: dict[str, Any]) -> str:
    lines = ["# Native Excel oracle", "", f"Status: **{result['status']}**", "",
             f"Source: `{result['source_path']}`", f"Source SHA-256: `{result['source_sha256']}`", "",
             f"Engine: {result['engine']} {result['engine_settings'].get('version', '')}; "
             f"full rebuild: {result['full_rebuild_seconds']:.3f} s.", "",
             "## Named targets", ""]
    lines.extend(f"- `{name}`: `{record.get('value')}` (formula `{record.get('formula')}`)"
                 for name, record in result.get("named_targets", {}).items())
    lines.extend(["", "## Requested ranges", ""])
    for address, record in result.get("ranges", {}).items():
        rows = len(record.get("values", []))
        columns = len(record["values"][0]) if rows else 0
        lines.append(f"- `{address}`: {rows} rows by {columns} columns, with values and formulas in JSON.")
    lines.extend(["", "Excel 4.0 macro-sheet preflight passed. Force-disable automation security and disabled events were confirmed.",
                  f"Input overrides: `{len(result.get('input_overrides', []))}`; "
                  "workbook saved: `false`."])
    if result.get("rate_overrides"):
        lines.append(f"Excel received {len(result['rate_overrides'])} literal rate inputs before recalculation. "
                     "The JSON records the original formulas and the values read back after the rebuild.")
    return "\n".join(lines) + "\n"


def _rate_from_wire(record: Any) -> float:
    bits = record.get("binary64") if isinstance(record, dict) else None
    if not isinstance(bits, str) or not re.fullmatch(r"[0-9a-fA-F]{16}", bits):
        raise CalculationBlocked("native rate evidence is missing its exact numeric representation")
    value, = struct.unpack(">d", bytes.fromhex(bits))
    if not math.isfinite(value):
        raise CalculationBlocked("native rate readback must be finite")
    return value


def _verify_oracle_rate_readback(payload: dict[str, Any], expected: list[dict[str, Any]]) -> None:
    requested = payload.get("rate_overrides")
    readback = payload.get("rate_readback")
    expected_by_address = {item.get("qualified_address", item["address"]).casefold(): item for item in expected}
    if (not isinstance(requested, list) or len(requested) != len(expected)
            or not isinstance(readback, dict) or len(readback) != len(expected)
            or {key.casefold() for key in readback} != set(expected_by_address)):
        raise CalculationBlocked("native rate readback is missing or incomplete")
    readback_by_address = {key.casefold(): item for key, item in readback.items()}
    seen = set()
    for item in requested:
        address = item.get("qualified_address") if isinstance(item, dict) else None
        key = address.casefold() if isinstance(address, str) else None
        bound = expected_by_address.get(key)
        actual = readback_by_address.get(key)
        expected_formula = _formula_signature(bound["source_formula"]) if bound else None
        if (bound is None or key in seen or item.get("source_formula") != bound["source_formula"]
                or not _matches_value(item.get("value"), bound["value"], abs_tol=0, rel_tol=0)
                or not isinstance(actual, dict) or actual.get("has_formula") is not False
                or actual.get("excel_error") or expected_formula is None
                or _formula_signature(actual.get("original_formula")) != expected_formula
                or not _matches_value(actual.get("value"), bound["value"], abs_tol=0, rel_tol=0)):
            raise CalculationBlocked(f"native rate override or readback mismatch: {address}")
        seen.add(key)


def capture_excel_oracle(workbook_path: Path, out_dir: Path, *, targets: list[str],
                         ranges: list[str], target_shapes: dict[str, list[int]] | None = None,
                         primary_input_addresses: list[str] | None = None,
                         input_overrides: list[dict[str, Any]] | None = None,
                         rate_overrides: list[dict[str, Any]] | None = None,
                         input_sha256: str | None = None,
                         scenario_id: str | None = None) -> dict[str, Any]:
    """Capture requested cells from a private read-only copy using native Excel on Windows."""
    source = workbook_path.expanduser().resolve()
    try:
        out = _validate_output_path(out_dir, source)
    except ValueError as exc:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": str(exc)}
    if not source.is_file():
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": "source workbook does not exist"}
    if not targets and not ranges:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": "request at least one defined name or finite range"}
    if os.name != "nt":
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": "native Excel oracle is available only on Windows with Microsoft Excel installed"}
    powershell = shutil.which("powershell.exe") or shutil.which("pwsh.exe")
    if not powershell:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": "PowerShell is unavailable; native Excel oracle could not start"}

    source_hash = _hash_file(source)
    canonical_targets = list(dict.fromkeys(targets))
    canonical_shapes: dict[str, list[int]] = {}
    target_cells = 0
    try:
        for name in canonical_targets:
            shape = (target_shapes or {}).get(name, [])
            if (not isinstance(shape, list) or len(shape) > 2
                    or any(isinstance(size, bool) or not isinstance(size, int) or size < 0 for size in shape)):
                raise ValueError(f"target {name} needs a scalar, vector, or table shape")
            canonical_shapes[name] = shape
            target_cells += math.prod(shape) if shape else 1
            if target_cells > 50_000:
                raise ValueError("requested named targets exceed the 50,000-cell limit")
    except (TypeError, ValueError) as exc:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": str(exc)}
    canonical_ranges: list[dict[str, Any]] = []
    canonical_primary: list[dict[str, str]] = []
    canonical_overrides: list[dict[str, Any]] = []
    canonical_rates: list[dict[str, Any]] = []
    total_cells = 0
    try:
        require_xlm_free_workbook(source)
        if rate_overrides:
            workbook = load_formula_workbook(source)
        elif isinstance(input_overrides, list) and input_overrides:
            last_row = max((ref.min_row for item in input_overrides
                            if isinstance(item, dict) and isinstance(address := item.get("address"), str)
                            and (ref := _parse_reference(address, "")) is not None), default=0)
            workbook = load_formula_workbook(source, read_only=True, row_limit=last_row)
        else:
            workbook = load_workbook(source, read_only=True)
        try:
            sheet_titles = {title.casefold(): title for title in workbook.sheetnames}
            if primary_input_addresses is None:
                if not input_overrides and "GP" in canonical_targets:
                    canonical_primary = [{"sheet": "Main", "address": cell, "key": cell}
                                         for cell in ("C3", "C4", "C6", "C7", "C8", "J48", "O26")]
            else:
                seen_primary: set[str] = set()
                for requested in primary_input_addresses:
                    reference = _parse_reference(requested, "") if isinstance(requested, str) else None
                    if reference is None or not reference.single or not reference.sheet:
                        raise ValueError(f"primary input must be a qualified single cell: {requested}")
                    sheet_title = sheet_titles.get(reference.sheet.casefold())
                    if sheet_title is None:
                        raise ValueError(f"worksheet does not exist: {reference.sheet}")
                    address = f"{get_column_letter(reference.min_col)}{reference.min_row}"
                    key = f"{sheet_title}!{address}"
                    if key in seen_primary:
                        raise ValueError(f"oracle repeats a primary input coordinate: {requested}")
                    seen_primary.add(key)
                    canonical_primary.append({"sheet": sheet_title, "address": address, "key": key})
            for requested in list(dict.fromkeys(ranges)):
                reference = _parse_reference(requested, "")
                if reference is None or "!" not in requested:
                    raise ValueError(f"range must be a qualified finite A1 range: {requested}")
                sheet_title = sheet_titles.get(reference.sheet.casefold())
                if sheet_title is None:
                    raise ValueError(f"worksheet does not exist: {reference.sheet}")
                size = (reference.max_row - reference.min_row + 1) * (reference.max_col - reference.min_col + 1)
                total_cells += size
                if total_cells > 50_000:
                    raise ValueError("requested oracle ranges exceed the 50,000-cell limit")
                start = f"{get_column_letter(reference.min_col)}{reference.min_row}"
                end = f"{get_column_letter(reference.max_col)}{reference.max_row}"
                address = start if reference.single else f"{start}:{end}"
                canonical_ranges.append({"sheet": sheet_title, "address": address,
                                         "qualified_address": f"{sheet_title}!{address}"})
            available_names = set(workbook.defined_names)
            available_names.update(name for sheet in workbook.worksheets for name in sheet.defined_names)
            unknown = []
            for name in canonical_targets:
                if name in available_names:
                    continue
                cell = _parse_reference(name, "")
                if (not cell or not cell.single or cell.sheet.casefold() not in sheet_titles
                        or canonical_shapes[name] or not re.fullmatch(r".+![A-Za-z]{1,3}[1-9][0-9]{0,6}", name)):
                    unknown.append(name)
            if unknown:
                raise ValueError(f"unknown defined name(s): {', '.join(unknown)}")
            if input_overrides is not None and not isinstance(input_overrides, list):
                raise ValueError("oracle input overrides must be a list")
            if rate_overrides is not None and not isinstance(rate_overrides, list):
                raise ValueError("oracle rate overrides must be a list")
            if rate_overrides:
                seen_rates = set()
                for item in rate_overrides:
                    if not isinstance(item, dict) or set(item) != {"address", "source_formula", "value"}:
                        raise ValueError("oracle rate override needs an address, original formula and numeric value")
                    address, formula, value = item["address"], item["source_formula"], item["value"]
                    reference = _parse_reference(address, "") if isinstance(address, str) else None
                    title = sheet_titles.get(reference.sheet.casefold()) if reference is not None else None
                    if (not title or not reference.single or not isinstance(formula, str)
                            or not formula.startswith("=") or type(value) not in {int, float}
                            or not math.isfinite(value)):
                        raise ValueError(f"invalid oracle rate override: {address}")
                    local = f"{get_column_letter(reference.min_col)}{reference.min_row}"
                    qualified = f"{title}!{local}"
                    if qualified in seen_rates:
                        raise ValueError(f"oracle rate override repeats a source cell: {address}")
                    seen_rates.add(qualified)
                    cell = workbook[title][local]
                    if cell.data_type != "f" or cell.value != formula:
                        raise ValueError(f"oracle rate override formula differs from the original workbook: {address}")
                    canonical_rates.append({"sheet": title, "address": local, "qualified_address": qualified,
                                            "value": value, "source_formula": formula})
            if input_overrides:
                if (not isinstance(input_sha256, str) or len(input_sha256) != 64
                        or not isinstance(scenario_id, str) or not scenario_id):
                    raise ValueError("varied oracle needs an input SHA-256 and scenario ID")
                seen: set[str] = set()
                for item in input_overrides:
                    if not isinstance(item, dict) or set(item) != {"address", "value"}:
                        raise ValueError("oracle override needs an address and typed literal value")
                    address, value = item["address"], item["value"]
                    if not isinstance(address, str):
                        raise ValueError("oracle override needs a qualified literal cell")
                    reference = _parse_reference(address, "")
                    if reference is None or not reference.single or not reference.sheet:
                        raise ValueError(f"oracle override is not a qualified literal cell: {address}")
                    title = sheet_titles.get(reference.sheet.casefold())
                    if title is None:
                        raise ValueError(f"oracle override sheet does not exist: {reference.sheet}")
                    local = f"{get_column_letter(reference.min_col)}{reference.min_row}"
                    key = f"{title.casefold()}!{local}"
                    if key in seen:
                        raise ValueError(f"oracle override repeats a source cell: {address}")
                    seen.add(key)
                    cell = workbook[title][local]
                    if cell.data_type == "f":
                        raise ValueError(f"oracle override is a formula cell: {address}")
                    if (value is not None and type(value) not in {str, int, float, bool}) or (
                            type(value) is float and not math.isfinite(value)):
                        raise ValueError(f"oracle override has an unsupported literal value: {address}")
                    canonical_overrides.append({"sheet": title, "address": local,
                                                "qualified_address": f"{title}!{local}", "value": value})
        finally:
            workbook.close()
    except (OSError, ValueError) as exc:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": str(exc)}

    resource = Path(str(files("excel_to_act.steps.step5").joinpath("native_excel_oracle.ps1")))
    try:
        with tempfile.TemporaryDirectory(prefix="step3-excel-oracle-") as temp_name:
            temp_dir = Path(temp_name)
            copy_path = temp_dir / source.name
            request_path = temp_dir / "request.json"
            output_path = temp_dir / "oracle.json"
            shutil.copy2(source, copy_path)
            copy_hash = _hash_file(copy_path)
            if copy_hash != source_hash:
                raise CalculationBlocked("private oracle copy differs from the source workbook")
            request = {"source_path": str(source), "source_sha256": source_hash, "copy_path": str(copy_path),
                       "targets": canonical_targets, "target_shapes": canonical_shapes, "ranges": canonical_ranges,
                       "primary_input_addresses": canonical_primary,
                       "input_overrides": canonical_overrides,
                       "input_sha256": input_sha256, "scenario_id": scenario_id}
            if canonical_rates:
                # Windows PowerShell 5.1 can round decimal JSON values at parse time.
                request["rate_overrides"] = [
                    {**item, "value": {"binary64": struct.pack(">d", item["value"]).hex()}}
                    for item in canonical_rates
                ]
            request_path.write_bytes(_json_bytes(request))
            completed = subprocess.run(
                [powershell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File",
                 str(resource), "-RequestPath", str(request_path), "-OutputPath", str(output_path)],
                capture_output=True, text=True, timeout=300, check=False)
            if completed.returncode != 0:
                detail = (completed.stderr or completed.stdout).strip()
                raise CalculationBlocked(f"native Excel oracle failed: {detail[-2000:]}")
            payload = json.loads(output_path.read_text(encoding="utf-8"))
            if not has_native_macro_policy(payload):
                raise CalculationBlocked("native Excel oracle did not confirm the required macro policy")
            if canonical_rates:
                requested_rates = payload.get("rate_overrides", [])
                readback_rates = payload.get("rate_readback", {})
                if not isinstance(requested_rates, list) or not isinstance(readback_rates, dict):
                    raise CalculationBlocked("native rate readback is missing or incomplete")
                for item in [*requested_rates, *readback_rates.values()]:
                    if not isinstance(item, dict):
                        raise CalculationBlocked("native rate readback record is invalid")
                    item["value"] = _rate_from_wire(item.get("value"))
                for record in payload.get("ranges", {}).values():
                    for row in record["values"]:
                        for index, value in enumerate(row):
                            if isinstance(value, dict) and "binary64" in value:
                                row[index] = _rate_from_wire(value)
                _verify_oracle_rate_readback(payload, canonical_rates)
            if canonical_overrides:
                applied = payload.get("applied_inputs")
                if not isinstance(applied, dict) or set(applied) != {
                        item["qualified_address"] for item in canonical_overrides}:
                    raise CalculationBlocked("native input readback is missing or incomplete")
                for item in canonical_overrides:
                    readback = applied[item["qualified_address"]]
                    if (not isinstance(readback, dict) or readback.get("excel_error")
                            or isinstance(readback.get("formula"), str) and readback["formula"].startswith("=")
                            or not _matches_value(readback.get("value"), item["value"], abs_tol=0, rel_tol=0)):
                        raise CalculationBlocked(f"native input readback mismatch: {item['qualified_address']}")
            if _hash_file(copy_path) != copy_hash or _hash_file(source) != source_hash:
                raise CalculationBlocked("source workbook or private oracle copy changed during native recalculation")
    except (OSError, ValueError, json.JSONDecodeError, subprocess.TimeoutExpired, CalculationBlocked) as exc:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "source_path": str(source), "source_sha256": source_hash, "reason": str(exc)}

    named_targets = payload.get("named_targets", {})
    after_full_rebuild = payload.get("after_full_rebuild", {})
    payload["source_copy_sha256"] = copy_hash
    payload["source_path"] = str(source)
    payload["source_sha256"] = source_hash
    payload["schema_version"] = "gp.excel_oracle.v1"
    payload["tool"] = "step5.oracle"
    payload["status"] = "pass"
    payload["requested_targets"] = canonical_targets
    payload["requested_ranges"] = [item["qualified_address"] for item in canonical_ranges]
    payload["input_overrides"] = canonical_overrides
    payload["input_sha256"] = input_sha256
    payload["scenario_id"] = scenario_id
    target_cells = {"AnnuityDue": "H1", "PVLoading": "H2", "PVFB": "H3", "GP": "J1"}
    for name, cell in target_cells.items():
        if name in named_targets:
            after_full_rebuild[cell] = named_targets[name]
    payload["after_full_rebuild"] = after_full_rebuild
    if "Premium!B9:CD115" in payload.get("ranges", {}):
        premium = payload["ranges"]["Premium!B9:CD115"]
        payload["premium_values_B9_CD115"] = premium.get("values", [])
        payload["premium_formulas_B9_CD115"] = premium.get("formulas", [])
    result_path = out / "excel_oracle.json"
    _atomic_write(result_path, _json_bytes(payload))
    _atomic_write(out / "excel_oracle.md", _oracle_markdown(payload).encode("utf-8"))
    range_summaries = []
    for address, record in payload.get("ranges", {}).items():
        values = record.get("values", [])
        range_summaries.append({"address": address, "rows": len(values),
                                "columns": len(values[0]) if values else 0,
                                "excel_error_count": sum(error is not None for row in record.get("excel_errors", []) for error in row)})
    return {"schema_version": payload["schema_version"], "tool": payload["tool"], "status": payload["status"],
            "source_path": payload["source_path"], "source_sha256": payload["source_sha256"],
            "engine": payload["engine"], "engine_settings": payload["engine_settings"],
            "full_rebuild_seconds": payload["full_rebuild_seconds"],
            **({"macros_executed": payload["macros_executed"]} if "macros_executed" in payload else {}),
            "input_overrides": payload["input_overrides"],
            **({"rate_override_count": len(canonical_rates)} if canonical_rates else {}),
            "named_targets": payload.get("named_targets", {}), "ranges": range_summaries,
            "artifacts": [str(result_path), str(out / "excel_oracle.md")]}
