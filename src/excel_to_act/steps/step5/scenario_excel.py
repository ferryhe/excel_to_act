"""Capture a finite set of literal-input scenarios in an isolated native Excel process."""

from __future__ import annotations

import json
import math
import re
import shutil
from collections import defaultdict
from itertools import groupby
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl.utils.cell import get_column_letter, range_boundaries

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.native_policy import has_native_macro_policy, require_xlm_free_workbook

_MANUAL = -4135
_A1 = r"\$?[a-zA-Z]{1,3}\$?[1-9]\d*"
_EXCEL_ERRORS = {
    2000: "#NULL!", 2007: "#DIV/0!", 2015: "#VALUE!", 2023: "#REF!",
    2029: "#NAME?", 2036: "#NUM!", 2042: "#N/A", 2043: "#GETTING_DATA",
    2045: "#SPILL!", 2050: "#CALC!",
}


def _coordinates(qualified: str, *, scalar: bool = False) -> tuple[str, int, int, int, int]:
    sheet, separator, address = qualified.rpartition("!")
    if not separator or not sheet or re.fullmatch(rf"{_A1}(?::{_A1})?", address) is None:
        raise ValueError(f"Expected a sheet-qualified A1 address: {qualified}")
    if sheet.startswith("'") and sheet.endswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    left, top, right, bottom = range_boundaries(address)
    if (not (1 <= left <= right <= 16384 and 1 <= top <= bottom <= 1048576)
            or (scalar and (left, top) != (right, bottom))):
        raise ValueError(f"Invalid scenario coordinates: {qualified}")
    return sheet, left, top, right, bottom


def _excel_value(value, cell_range, row: int = 1, column: int = 1):
    # pywin32 unwraps VT_ERROR as a signed HRESULT, while Excel numbers use VT_R8.
    if type(value) is int and value & 0xFFFF0000 == 0x800A0000:
        code = value & 0xFFFF
        return {"excel_error": _EXCEL_ERRORS.get(code) or str(cell_range.Cells.Item(row, column).Text)}
    return value


def _assert_literal(cell_range, qualified: str) -> None:
    if cell_range.HasFormula is not False:
        raise ValueError(f"Expected a literal Excel input at {qualified}")


def _matches_literal(actual, expected) -> bool:
    if type(expected) is bool:
        return actual is expected
    if type(expected) is str:
        return type(actual) is str and actual == expected
    return type(actual) in (float, int) and actual == expected


def _rate_blocks(book, coordinates: dict):
    columns = defaultdict(list)
    for qualified, (sheet, column, row, _, _) in coordinates.items():
        columns[sheet, column].append((row, qualified))
    for (sheet, column), rows in columns.items():
        worksheet = book.Worksheets.Item(sheet)
        letter = get_column_letter(column)
        for _, group in groupby(enumerate(sorted(rows)), key=lambda item: item[1][0] - item[0]):
            block = [pair for _, pair in group]
            yield worksheet.Range(f"{letter}{block[0][0]}:{letter}{block[-1][0]}"), [
                qualified for _, qualified in block
            ]


def _literal_readback(blocks, expected: dict) -> dict:
    readback = {}
    for cell_range, addresses in blocks:
        _assert_literal(cell_range, addresses[0])
        values = cell_range.Value2
        values = (values,) if len(addresses) == 1 else (row[0] for row in values)
        for qualified, actual in zip(addresses, values, strict=True):
            if not _matches_literal(actual, expected[qualified]):
                raise ValueError(f"Excel literal readback differs at {qualified}")
            readback[qualified] = actual
    return readback


def _macro_settings(excel) -> dict:
    settings = {"xlm_preflight": "clear", "automation_security": excel.AutomationSecurity,
                "events_enabled": excel.EnableEvents}
    if not has_native_macro_policy({"engine_settings": settings}):
        raise RuntimeError("Excel did not confirm disabled automation macros and events")
    return settings


def _capture_open_book(excel, book, scenarios: list[dict], ranges: list[str],
                       output: Path, source_sha256: str, *, check_validation=False) -> None:
    def bind(address: str, *, scalar: bool = False):
        sheet, left, top, right, bottom = _coordinates(address, scalar=scalar)
        coordinate = f"{get_column_letter(left)}{top}:{get_column_letter(right)}{bottom}"
        return book.Worksheets.Item(sheet).Range(coordinate), sheet, left, top, right, bottom

    inputs = [(bind(address, scalar=True)[0], (address,)) for address in scenarios[0]["inputs"]]
    rates = list(_rate_blocks(book, {
        address: _coordinates(address, scalar=True) for address in scenarios[0]["rates"]
    }))
    captured = [bind(address) for address in ranges]
    for cell_range, (qualified,) in inputs:
        _assert_literal(cell_range, qualified)
    for scenario in scenarios:
        if excel.Calculation != _MANUAL:
            raise RuntimeError("Excel must be in manual calculation mode before writing inputs")
        for cell_range, addresses in rates:
            numbers = tuple((scenario["rates"][address],) for address in addresses)
            cell_range.Value2 = numbers[0][0] if len(numbers) == 1 else numbers
        for cell_range, (qualified,) in inputs:
            value = scenario["inputs"][qualified]
            cell_range.Value2 = "'" + value if isinstance(value, str) else value

        _literal_readback(rates, scenario["rates"])
        _literal_readback(inputs, scenario["inputs"])
        excel.CalculateFullRebuild()
        state = excel.CalculationState
        if state != 0:
            raise RuntimeError(f"Excel calculation is incomplete for {scenario['case_id']}: {state}")
        rate_values = _literal_readback(rates, scenario["rates"])
        input_values = _literal_readback(inputs, scenario["inputs"])

        cell_values = {}
        for cell_range, sheet, left, top, right, bottom in captured:
            values = cell_range.Value2
            if (left, top) == (right, bottom):
                values = ((values,),)
            letters = [get_column_letter(column) for column in range(left, right + 1)]
            for row, values_row in enumerate(values):
                for column, value in enumerate(values_row):
                    address = f"{sheet}!{letters[column]}{top + row}"
                    cell_values[address] = _excel_value(value, cell_range, row + 1, column + 1)

        targets = {}
        for label, address in scenario["targets"].items():
            cell_range = bind(address, scalar=True)[0]
            targets[label] = _excel_value(cell_range.Value2, cell_range)
        case_id = scenario["case_id"]
        record = {"case_id": case_id, "source_sha256": source_sha256, "inputs": input_values,
                  "rates": rate_values, "targets": targets, "cells": cell_values,
                  "engine_settings": _macro_settings(excel), "calculation_state": state,
                  "macros_executed": False}  # Legacy policy flag.
        if check_validation:
            from pywintypes import com_error

            checks = {}
            for cell, (address,) in inputs:
                try:
                    rule = cell.Validation
                    if rule.Type:
                        checks[address] = rule.Value
                except com_error:
                    # Excel also raises when the cell has no validation rule.
                    checks[address] = None
            record["validation"] = checks
        destination = output / f"{case_id}.json"
        pending = destination.with_suffix(".json.tmp")
        pending.write_text(json.dumps(record, ensure_ascii=False, allow_nan=False) + "\n",
                           encoding="utf-8")
        pending.replace(destination)


def capture_scenarios(workbook: Path, scenarios: list[dict], ranges: list[str], *,
                      output: Path, after_capture=None, check_validation=False) -> None:
    """Write one fresh calculation record per scenario using Windows Excel and pywin32."""
    if not scenarios:
        raise ValueError("At least one Excel scenario is required")
    if workbook.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Excel scenario capture requires an .xlsx or .xlsm workbook")
    ids = set()
    for scenario in scenarios:
        case_id = scenario["case_id"]
        if not re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9_-]*", case_id) or case_id.casefold() in ids:
            raise ValueError(f"Invalid or duplicate Excel scenario ID: {case_id}")
        ids.add(case_id.casefold())
        coordinates = set()
        for kind in ("inputs", "rates"):
            if scenario[kind].keys() != scenarios[0][kind].keys():
                raise ValueError(f"Every scenario must supply the same {kind} addresses")
            for address, value in scenario[kind].items():
                sheet, column, row, _, _ = _coordinates(address, scalar=True)
                coordinate = (sheet.casefold(), column, row)
                if coordinate in coordinates:
                    raise ValueError(f"Duplicate Excel input coordinate: {address}")
                coordinates.add(coordinate)
                if not (type(value) in (int, float) and math.isfinite(value)
                        or kind == "inputs" and type(value) in (str, bool)):
                    raise ValueError(f"Expected a finite literal Excel value at {address}")

    import pythoncom
    from win32com.client import DispatchEx

    output.mkdir(parents=True, exist_ok=True)
    source_sha256 = hash_file(workbook)
    with TemporaryDirectory(prefix="excel-to-act-scenarios-") as directory:
        copy = Path(directory) / workbook.name
        shutil.copyfile(workbook, copy)
        if hash_file(copy) != source_sha256:
            raise ValueError("The private workbook copy differs from the source")
        # Excel's AutomationSecurity setting does not cover Excel 4.0 macro sheets.
        require_xlm_free_workbook(copy)
        pythoncom.CoInitialize()
        excel = calculation_book = source_book = None
        try:
            excel = DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.EnableEvents = False
            excel.AskToUpdateLinks = False
            excel.AutomationSecurity = 3
            # Excel inherits the calculation mode of the first workbook opened.
            calculation_book = excel.Workbooks.Add(-4167)
            excel.Calculation = _MANUAL
            _macro_settings(excel)
            source_book = excel.Workbooks.Open(str(copy), UpdateLinks=0, ReadOnly=True,
                                               IgnoreReadOnlyRecommended=True)
            _macro_settings(excel)
            _capture_open_book(excel, source_book, scenarios, ranges, output, source_sha256,
                               check_validation=check_validation)
            if after_capture is not None:
                after_capture(excel, source_book)
        finally:
            try:
                try:
                    if source_book is not None:
                        source_book.Close(SaveChanges=False)
                    if calculation_book is not None:
                        calculation_book.Close(SaveChanges=False)
                finally:
                    if excel is not None:
                        excel.Quit()
            finally:
                source_book = calculation_book = excel = None
                pythoncom.CoUninitialize()
        if hash_file(copy) != source_sha256 or hash_file(workbook) != source_sha256:
            raise ValueError("The source workbook or private copy changed on disk")


def _scenario_address_key(address: str) -> str:
    if not isinstance(address, str):
        raise ValueError(f"Expected a sheet-qualified cell address: {address!r}")
    _coordinates(address, scalar=True)
    sheet, _, cell = address.rpartition("!")
    return f"{sheet.casefold()}!{cell}"


def _scenario_address_map(items) -> dict:
    values = {}
    for address, value in items:
        key = _scenario_address_key(address)
        if key in values:
            raise ValueError(f"Duplicate scenario address: {address}")
        values[key] = value
    return values


def _scenario_mapping(record: dict, key: str) -> dict:
    values = record.get(key)
    if not isinstance(values, dict):
        raise ValueError(f"Missing scenario mapping: {key}")
    return values


def _scenario_scalar(value) -> bool:
    return (value is None or type(value) in (bool, str)
            or type(value) in (int, float) and math.isfinite(value))


def _scenario_exact(left, right) -> bool:
    return left == right and (type(left) is bool) == (type(right) is bool)


def compare_scenario(request: dict, native: dict, model: dict, active: list[str], *,
                     source_sha256: str) -> dict:
    """Compare a literal-input scenario over independently traced active formula cells."""
    from excel_to_act.steps.step5.workflow import _matches

    case_id = request.get("case_id")
    if (not isinstance(case_id, str) or not case_id
            or case_id != native.get("case_id") or case_id != model.get("case_id")):
        raise ValueError("Scenario IDs differ or are missing")
    if (not isinstance(source_sha256, str) or not source_sha256
            or native.get("source_sha256") != source_sha256):
        raise ValueError("Native scenario source SHA-256 differs")
    state = native.get("calculation_state")
    if type(state) is not int or state != 0 or not has_native_macro_policy(native):
        raise ValueError("Scenario requires a completed native rebuild with macros disabled")

    active_cells = _scenario_address_map((address, address) for address in (active or ()))
    if not active_cells:
        raise ValueError("At least one active formula address is required")
    native_cells, model_cells = [
        _scenario_address_map(_scenario_mapping(record, "cells").items())
        for record in (native, model)
    ]
    for origin, values in (("Native", native_cells), ("Model", model_cells)):
        missing = active_cells.keys() - values.keys()
        if missing:
            raise ValueError(f"{origin} result is missing active cell {active_cells[min(missing)]}")

    mismatches = []
    for kind in ("inputs", "rates"):
        expected, native_values, model_values = [
            _scenario_address_map(_scenario_mapping(record, kind).items())
            for record in (request, native, model)
        ]
        if expected.keys() != native_values.keys() or expected.keys() != model_values.keys():
            raise ValueError(f"Scenario {kind} addresses differ")
        for address, value in expected.items():
            if not _scenario_scalar(value) or not (
                type(value) in (int, float) or kind == "inputs" and type(value) is str
            ):
                raise ValueError(f"Invalid literal scenario value at {address}")
            actual, calculated = native_values[address], model_values[address]
            if not (_matches_literal(actual, value) and _matches_literal(calculated, value)):
                mismatches.append({"kind": kind, "address": address, "expected": value,
                                   "native": actual, "model": calculated})

    targets, native_targets, model_targets = [
        _scenario_mapping(record, "targets") for record in (request, native, model)
    ]
    if not targets:
        raise ValueError("At least one scenario target is required")
    if targets.keys() != native_targets.keys() or targets.keys() != model_targets.keys():
        raise ValueError("Scenario target names differ")
    for label, address in targets.items():
        key = _scenario_address_key(address)
        if key not in active_cells:
            raise ValueError(f"Scenario target {label} is missing from active cells: {address}")
        for origin, values, cells in (("native", native_targets, native_cells),
                                      ("model", model_targets, model_cells)):
            if not _scenario_scalar(values[label]) or not _scenario_exact(values[label], cells[key]):
                mismatches.append({"kind": "target", "label": label, "address": address,
                                   "result": origin, "target": values[label], "cell": cells[key]})

    exact = within_tolerance = 0
    max_abs = 0.0
    for key, address in active_cells.items():
        actual, calculated = native_cells[key], model_cells[key]
        if not (_scenario_scalar(actual) and _scenario_scalar(calculated)):
            mismatches.append({"kind": "cell", "address": address,
                               "native": actual, "model": calculated})
            continue
        if type(actual) in (int, float) and type(calculated) in (int, float):
            max_abs = max(max_abs, abs(float(actual) - float(calculated)))
        if _scenario_exact(calculated, actual):
            exact += 1
        elif _matches(calculated, actual, 1e-12, 1e-12):
            within_tolerance += 1
        else:
            mismatches.append({"kind": "cell", "address": address,
                               "native": actual, "model": calculated})

    return {"status": "fail" if mismatches else "pass", "exact": exact,
            "within_tolerance": within_tolerance, "mismatches": mismatches, "max_abs": max_abs}
