"""Opt-in numerical execution of the approved exact-case matrix with Formualizer."""

from itertools import groupby
from math import isfinite, prod
from pathlib import Path
from time import perf_counter

from openpyxl.utils.cell import get_column_letter

from excel_to_act import formualizer_engine as native
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import ExcelError, _json_value, _matches_value, _parse_reference
from excel_to_act.steps.step3.exact_cases import _ref
from excel_to_act.steps.step4.numeric_preview import _native_value
from excel_to_act.steps.step5 import workflow as validation


_FORMULA_ROLES = {"calculated_formula", "calculated_array_formula"}


def _position(address):
    ref = _parse_reference(address, "")
    if not ref or not ref.single or not ref.sheet:
        raise ValueError(f"Batch cell must be a qualified source coordinate: {address}")
    return ref.sheet.casefold(), ref.min_row, ref.min_col


def _label(position):
    sheet, row, col = position
    return f"{sheet}!{get_column_letter(col)}{row}"


def _target_values(values, shape):
    if not shape:
        return values[0]
    if len(shape) == 1:
        return values
    return [values[i:i + shape[1]] for i in range(0, len(values), shape[1])]


def _ledger_cases(contract, source_sha):
    cases, variants = validation._exact_case_matrix(contract)
    if len(cases) < 2:
        raise ValueError("A Formualizer batch requires at least two approved requests.")
    case_ids = set()
    for case, variant in zip(cases, variants, strict=True):
        case_id, refs, _, trace = validation._current_exact_case(
            contract, {**variant, "request_sha256": case["public_request"]["sha256"]}, source_sha,
        )
        if case_id in case_ids:
            raise ValueError(f"Duplicate approved batch case ID: {case_id}")
        case_ids.add(case_id)
        raw = workflow.read_json(_ref(refs["raw_request"], f"{case_id} raw request")[0])
        producer = workflow.read_json(_ref(refs["producer"], f"{case_id} producer")[0])
        edits = {_position(record["qualified_address"]): record["value"]
                 for record in raw["input_overrides"]}
        if len(edits) != len(raw["input_overrides"]):
            raise ValueError(f"{case_id}: duplicate approved input coordinates")
        for extent, cut in producer["cuts"].items():
            ref = _parse_reference(extent, "")
            if (not ref or not ref.sheet or ref.min_col != ref.max_col
                    or len(cut["values"]) != ref.max_row - ref.min_row + 1):
                raise ValueError(f"{case_id}: malformed approved formula cut: {extent}")
            for row, value in enumerate(cut["values"], ref.min_row):
                position = (ref.sheet.casefold(), row, ref.min_col)
                if position in edits:
                    raise ValueError(f"{case_id}: overlapping approved inputs and cuts at {_label(position)}")
                edits[position] = value
        yield case_id, edits, trace["cells"]


def _edit_groups(edits):
    # Group only consecutive cells in each column, so sparse edits never overwrite intervening cells.
    positions = sorted(edits, key=lambda pos: (pos[0], pos[2], pos[1]))
    for (sheet, col, _), entries in groupby(
        enumerate(positions), key=lambda item: (item[1][0], item[1][2], item[1][1] - item[0]),
    ):
        first = next(entries)[1]
        rows = [[edits[first]]] + [[edits[pos]] for _, pos in entries]
        yield sheet, first[1], col, rows


def _evaluate_cases(source, target_specs, cases, tolerances):
    positions = {_label(pos).casefold(): pos for _, _, coords in target_specs for pos in coords}
    results = []
    stats = {"workbook_loads": 0, "set_values_calls": 0, "evaluate_cells_calls": 0,
             "native_seconds": 0.0, "formualizer_cells": 0, "python_cells": 0}
    started = perf_counter()
    try:
        workbook_type, unavailable = native.probe(), None
    except native.Unavailable as exc:
        workbook_type, unavailable = None, str(exc)
    stats["native_seconds"] = perf_counter() - started
    book, previous = None, {}
    for case_id, edits, rows in cases:
        expected = {}
        for row in rows:
            if (pos := positions.get(row["address"].casefold())) is not None:
                if pos in expected:
                    raise ValueError(f"{case_id}: ambiguous approved Python target at {row['address']}")
                expected[pos] = row
        if len(expected) != len(positions):
            raise ValueError(f"{case_id}: approved targets are missing or ambiguous in the Python trace")
        values, fallback, reason = {}, {}, unavailable
        computed = {pos: None for pos in positions.values() if expected[pos]["role"] in _FORMULA_ROLES}
        started = perf_counter()
        try:
            if computed and workbook_type is not None:
                if book is None or previous.keys() - edits.keys():
                    # A disappearing override can hide a formula. Reload restores the exact source.
                    book = native.load(workbook_type, source)
                    stats["workbook_loads"] += 1
                    titles = {sheet.casefold(): sheet for sheet in book.sheet_names}
                    previous = {}
                changed = {pos: value for pos, value in edits.items()
                           if pos not in previous or type(value) is not type(previous[pos])
                           or value != previous[pos]}
                if any(type(value) not in (type(None), bool, int, float, str)
                       or type(value) is float and not isfinite(value) for value in changed.values()):
                    raise NotImplementedError("Formualizer batch edits must be finite scalar literals")
                for sheet, row, col, column in _edit_groups(changed):
                    book.set_values(titles[sheet], row, col, column)
                    stats["set_values_calls"] += 1
                previous = edits
                target_positions = {pos: (titles[pos[0]], *pos[1:])
                                    for pos in computed if pos[0] in titles}
                if target_positions:
                    stats["evaluate_cells_calls"] += 1
                    values, _ = native.evaluate(book, "targets", target_positions)
        except Exception as exc:
            reason, book = str(exc) or type(exc).__name__, None
        finally:
            stats["native_seconds"] += perf_counter() - started

        output, used = {}, 0
        for pos in positions.values():
            expected_value = expected[pos]["value"]
            output[pos] = expected_value
            if pos not in computed:
                detail = {"reason": "source_value"}
            elif reason is not None:
                detail = {"reason": "native_unavailable" if unavailable is not None else "native_failed",
                          "detail": reason}
            elif values.get(pos) is None:
                detail = {"reason": "missing_or_unresolved"}
            else:
                try:
                    value = _native_value(values[pos])
                    if type(value) not in (bool, int, float, str, ExcelError):
                        raise ValueError("Expected a typed scalar result")
                    actual = _json_value(value)
                except (KeyError, ValueError, NotImplementedError) as exc:
                    detail = {"reason": "unsupported_result", "detail": str(exc)}
                else:
                    if _matches_value(actual, expected_value, abs_tol=tolerances["absolute"],
                                      rel_tol=tolerances["relative"]):
                        output[pos] = actual
                        used += 1
                        continue
                    detail = {"reason": "result_mismatch", "native_value": actual}
            fallback[expected[pos]["address"]] = detail
        stats["formualizer_cells"] += used
        stats["python_cells"] += len(fallback)
        results.append({"case_id": case_id, "formualizer_cells": used, "fallbacks": fallback,
                        "targets": {name: _target_values([output[pos] for pos in coords], shape)
                                    for name, shape, coords in target_specs}})
    return results, stats


def run_formualizer_batch(root: Path) -> dict:
    """Return verified numerical outputs for the current approved cases without writing a receipt."""
    started = perf_counter()
    root, manifest = workflow.load_workflow(root)
    workflow._require_upstream_writable(manifest)
    source = Path(manifest["source"]["workbook_path"]).expanduser().resolve()
    source_sha = manifest["source"]["workbook_sha256"]
    if not source.is_file() or workflow.hash_file(source) != source_sha:
        raise ValueError("Bound source workbook is missing or changed.")
    _, revision, _, bundle = validation._stage4(root)
    design = validation._bound_stage3_design(root, manifest, revision)
    specs = []
    for item in sorted(design.get("targets", []), key=lambda item: item["result_order"]):
        shape, coords = item["shape"], [_position(address) for address in item["start_cells"]]
        if len(shape) > 2 or any(type(size) is not int or size < 1 for size in shape) or prod(shape) != len(coords):
            raise ValueError(f"Batch target has no supported source shape: {item['selector']}")
        specs.append((item["selector"], shape, coords))
    if not specs or len({name for name, _, _ in specs}) != len(specs):
        raise ValueError("Formualizer batch requires unique approved output selectors.")
    contract = validation._exact_case_contract(bundle)
    tolerances = contract["support_domain"]["tolerances"]
    if any(type(tolerances[key]) not in (int, float) or not isfinite(tolerances[key]) or tolerances[key] < 0
           for key in ("absolute", "relative")):
        raise ValueError("Approved Formualizer batch tolerances must be finite and nonnegative.")
    results, stats = _evaluate_cases(source, specs, _ledger_cases(contract, source_sha), tolerances)
    if workflow.hash_file(source) != source_sha or workflow.load_workflow(root)[1] != manifest:
        raise ValueError("Bound source workbook or workflow changed during the Formualizer batch.")
    stats["elapsed_seconds"] = perf_counter() - started
    return {"schema_version": "calculation.formualizer_batch.v1",
            "status": "fallback" if stats["python_cells"] else "pass",
            "requested_engine": "formualizer", "requested_version": native.PIN,
            "reference": "approved_python_trace", "source_sha256": source_sha,
            "generation_sha256": revision["artifact"]["json_sha256"],
            "tolerances": tolerances, "results": results, "stats": stats}
