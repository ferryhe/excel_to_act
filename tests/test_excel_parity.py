"""Replay checked-in native Excel references with no Excel or network access."""

from contextlib import closing
from datetime import datetime
import json
import math
import shutil

from openpyxl import load_workbook
import pytest

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import ExcelError as SourceError
from excel_to_act.steps.step4.modular_runtime import ExcelError as GeneratedError
from excel_to_act.steps.step5.scenario_excel import _EXCEL_ERRORS
from excel_to_act.steps.step5.workflow import (
    _matches, _preflight_oracle, _verify_case_receipts, _with_native_errors,
)
from excel_parity_support import (
    build_plan, cell, read_source, run_generated, run_standalone, source_programs,
)
from fixtures.excel_parity.capture_term_life import (
    INPUT_ADDRESSES, OUTPUT_CELLS, PERIOD_COLUMNS, PERIOD_ROWS, SCENARIOS, SCHEMA, TARGETS, TOOL,
    WORKBOOK, capture, input_digest,
)
from test_step5_workflow import _synthetic_receipt_set


FIXTURES = WORKBOOK.parent
SHARED_CELLS = {group: tuple(f"D{row}" for row in range(1, stop))
                for group, stop in (("A", 15), ("B", 7))}
TERM_RAW = {f"policy_{row}": f"Main!B{row}" for row in range(2, 9)}
TERM_RAW.update(period="Main!A12:A15", mortality_table="Rates!A2:C6")
TERM_OUTPUTS = {**TARGETS, **{f"projection_{column.lower()}": f"Main!{column}12:{column}15"
                            for column in PERIOD_COLUMNS}}
# Freeze tolerances in the test independently from the captured Excel values.
TOLERANCE = (1e-12, 1e-12)


def _keys(records, required, location):
    expected = set(required)
    missing = sorted(expected - records.keys())
    extra = sorted(records.keys() - expected)
    assert not (missing or extra), f"{location} keys: missing {missing}, extra {extra}"


def _indexed(rows, location):
    records = {row["address"]: row for row in rows}
    assert len(records) == len(rows), f"{location} has duplicate addresses"
    return records


def _reference_value(record, location):
    kind, value, error = (record["value2_type"], record["value2"], record["excel_error_code"])
    if kind == "Error":
        assert (type(error) is int and error in _EXCEL_ERRORS and type(value) is int
                and value == error - 2146828288), f"{location}: inconsistent Excel error code {error!r} ({value!r})"
        return {"excel_error": _EXCEL_ERRORS[error]}
    assert error is None, f"{location}: unexpected Excel error code {error!r}"
    valid_types = {"Boolean": (bool,), "String": (str,), "Double": (int, float)}
    assert type(value) in valid_types.get(kind, ()), f"{location}: invalid Value2 type {kind!r} for {value!r}"
    assert kind != "Double" or math.isfinite(value), f"{location}: non-finite Value2 {value!r}"
    return value


def _actual_value(value):
    if isinstance(value, (SourceError, GeneratedError)):
        return {"excel_error": value.code}
    return value


def _assert_matches(actual, native, location, tolerance=TOLERANCE):
    assert _matches(actual, native, *tolerance), f"{location}: actual {actual!r}, native Excel {native!r}"


def _load_files(directory, name):
    workbook, evidence = (directory / f"{name}.{extension}" for extension in ("xlsx", "json"))
    for path in (workbook, evidence):
        assert path.is_file(), f"Required Excel parity fixture missing: {path.name} ({path})"
    record = json.loads(evidence.read_bytes())
    assert record["workbook"] == workbook.name, f"{evidence.name}: workbook binding differs"
    provenance = record.get("provenance", record)
    assert hash_file(workbook) == provenance["source_sha256"] == provenance["source_copy_sha256"], (
        f"{workbook.name}: source/copy SHA-256 differs"
    )
    assert provenance["calculation"] == "CalculateFullRebuild", evidence.name
    assert provenance["opened_read_only"] is True and provenance["ask_to_update_links"] is False, evidence.name
    assert type(provenance["open_update_links"]) is int and provenance["open_update_links"] == 0, evidence.name
    assert provenance["excel_version"] and provenance["excel_build"], evidence.name
    assert datetime.fromisoformat(provenance["captured_utc"]).utcoffset().total_seconds() == 0, evidence.name
    return workbook, record


def _shared(group, directory=FIXTURES):
    workbook, record = _load_files(directory, group)
    assert record["schema_version"] == record["tool_version"] == "issue65.native-excel-parity.v1"
    assert record["sheet"] == "Main"
    assert record["calculation_state"] == 0 and record["automation_security"] == 3
    assert record["enable_events"] is False
    rows = _indexed(record["rows"], workbook.name)
    _keys(rows, SHARED_CELLS[group], workbook.name)
    inputs = _indexed(record["inputs"], f"{workbook.name} inputs")
    _keys(inputs, ("A1", "A2", "A3"), f"{workbook.name} inputs")
    with closing(load_workbook(workbook, data_only=False)) as book:
        for address, entry in inputs.items():
            location = f"{workbook.name} Main!{address} input"
            _assert_matches(book["Main"][address].value, _reference_value(entry, location), location, (0, 0))
    return workbook, rows


def _term_life(directory=FIXTURES):
    workbook, record = _load_files(directory, "term_life")
    assert record["schema_version"] == SCHEMA and record["tool_version"] == TOOL
    provenance = record["provenance"]
    assert provenance["engine"] == "Microsoft Excel" and provenance["package_version"]
    assert len(provenance["capture_script_sha256"]) == 64
    scenarios = record["scenarios"]
    _keys(scenarios, SCENARIOS, "term_life.json scenarios")
    for case, required in SCENARIOS.items():
        entry = scenarios[case]
        location = f"term_life.json {case}"
        assert type(entry["calculation_state"]) is int and entry["calculation_state"] == 0, location
        assert entry["engine_settings"] == {"xlm_preflight": "clear", "automation_security": 3,
                                            "events_enabled": False}, location
        _keys(entry["inputs"], INPUT_ADDRESSES, f"{location} inputs")
        _keys(entry["cells"], OUTPUT_CELLS, f"{location} cells")
        for address, expected in zip(INPUT_ADDRESSES, required, strict=True):
            input_location = f"{location} {address} input"
            native_value = _reference_value(entry["inputs"][address], input_location)
            _assert_matches(native_value, expected, input_location, (0, 0))
        assert input_digest(entry["inputs"]) == entry["inputs_sha256"], f"{location}: input digest differs"
    return workbook, scenarios


def _compare_cells(path, case, rows, actual, phase):
    _keys(actual, rows, f"{path.name} {case} {phase}")
    with closing(load_workbook(path, data_only=False)) as workbook:
        for address, row in rows.items():
            formula = cell(workbook, address).value
            location = f"{path.name} {case} {address} {phase} {formula}"
            assert formula == row["formula"], f"{location}: different Excel formula {row['formula']!r}"
            _assert_matches(_actual_value(actual[address]), _reference_value(row, location), location)


@pytest.mark.parametrize(("group", "coordinate"), [
    pytest.param(group, address, id=f"{group}-Main!{address}")
    for group, addresses in SHARED_CELLS.items() for address in addresses
])
def test_shared_formula_parity(group, coordinate):
    path, rows = _shared(group)
    address = f"Main!{coordinate}"
    source, trace = read_source(path, [address])
    plan, bindings = build_plan(trace, {"input_cells": "Main!A1:A3"}, {"output": address})
    with closing(load_workbook(path, data_only=False)) as workbook:
        raw = {key: cell(workbook, key).value for key in bindings["input_cells"]}
    generated = run_generated(plan, trace, source_programs(trace), bindings, raw)
    expected = {address: rows[coordinate]}
    _compare_cells(path, group, expected, source, "source")
    _compare_cells(path, group, expected, generated, "generated")
    native = _reference_value(rows[coordinate], f"{path.name} {address}")
    print(f"{group} {address} {rows[coordinate]['formula']} | "
          f"source={_actual_value(source[address])!r} generated={_actual_value(generated[address])!r} "
          f"excel={native!r}")


@pytest.mark.parametrize("case", SCENARIOS)
def test_term_life_parity(case, tmp_path):
    path, scenarios = _term_life()
    record = scenarios[case]
    case_book = tmp_path / "scenario.xlsx"
    with closing(load_workbook(path, data_only=False)) as workbook:
        for address in INPUT_ADDRESSES:
            cell(workbook, address).value = record["inputs"][address]["value2"]
        workbook.save(case_book)
        source, trace = read_source(case_book, OUTPUT_CELLS)
        plan, bindings = build_plan(trace, TERM_RAW, TERM_OUTPUTS)
        raw = {address: cell(workbook, address).value for name in TERM_RAW for address in bindings[name]}
    plan["reference_resolution"] = {"named_references": [
        {"name": target, "kind": "variable_coordinate", "variable_id": target, "indices": []}
        for target in TARGETS
    ]}
    programs = source_programs(trace)
    generated = run_generated(plan, trace, programs, bindings, raw)
    _compare_cells(path, case, record["cells"], source, "source")
    _compare_cells(path, case, record["cells"], generated, "generated")

    packaged = run_standalone(case_book, plan, trace, programs, raw, TARGETS, case, tmp_path)
    assert not case_book.exists()
    assert packaged["status"] == "pass" and packaged["formula_count"] == len(OUTPUT_CELLS)
    package_keys = {address.replace("Main!", "main!"): address for address in OUTPUT_CELLS}
    _keys(packaged["cells"], package_keys, f"{case} standalone cells")
    package_cells = {address: packaged["cells"][key] for key, address in package_keys.items()}
    _compare_cells(path, case, record["cells"], package_cells, "standalone")
    _keys(packaged["targets"], TARGETS, f"{case} standalone targets")
    _keys(packaged["calculated_variables"], TERM_OUTPUTS, f"{case} standalone variables")
    for label, address in TARGETS.items():
        _assert_matches(packaged["targets"][label], record["cells"][address]["value2"], f"{case} {address} {label}")
    for variable, coordinates in ((name, bindings[name]) for name in TERM_OUTPUTS):
        output = packaged["calculated_variables"][variable]
        label = f"{case} {variable}"
        expected_shape = [] if variable in TARGETS else [len(PERIOD_ROWS)]
        assert output["shape"] == expected_shape, label
        assert len(output["demanded_values"]) == len(coordinates), label
        for index, (address, item) in enumerate(zip(coordinates, output["demanded_values"], strict=True)):
            assert item["indices"] == ([index] if expected_shape else []), f"{label} {address}"
            _assert_matches(item["value"], record["cells"][address]["value2"], f"{label} {address}")


def test_term_life_native_scenario_distinctions():
    _, scenarios = _term_life()
    claims = {name: case["cells"][TARGETS["total_claims"]]["value2"] for name, case in scenarios.items()}
    assert len(set(claims.values())) == len(SCENARIOS), claims
    for name, case in scenarios.items():
        maturity_row = 15 if name == "last_maturity" else 14
        assert case["cells"][f"Main!G{maturity_row}"]["value2"] > 0, name
        assert case["cells"][f"Main!F{maturity_row}"]["value2"] == 0, name
        if maturity_row < PERIOD_ROWS[-1]:
            assert all(case["cells"][f"Main!{column}15"]["value2"] == 0 for column in "CDEFGHIJ"), name


def test_capture_requires_explicit_native_opt_in(tmp_path, monkeypatch):
    monkeypatch.delenv("EXCEL_TO_ACT_TEST_NATIVE", raising=False)
    destination = tmp_path / "capture"
    with pytest.raises(RuntimeError, match="Windows Excel and EXCEL_TO_ACT_TEST_NATIVE=1"):
        capture(destination)
    assert not destination.exists()


@pytest.mark.parametrize(("mutation", "message"), [
    ("missing_book", r"missing: term_life.xlsx"),
    ("missing_json", r"missing: term_life.json"),
    ("source", r"term_life.xlsx: source/copy SHA-256"),
    ("input", r"baseline Main!B2 input: actual"),
    ("type", r"baseline Main!B2 input: invalid Value2 type"),
    ("expected", r"baseline Main!F13 source .*native Excel"),
    ("period", r"baseline cells keys: missing .*Main!F13"),
    ("scenario", r"scenarios keys: missing .*age_and_rate"),
])
def test_term_life_tampering_fails(mutation, message, tmp_path):
    book = shutil.copyfile(FIXTURES / "term_life.xlsx", tmp_path / "term_life.xlsx")
    evidence = shutil.copyfile(FIXTURES / "term_life.json", tmp_path / "term_life.json")
    data = json.loads(evidence.read_bytes())
    baseline = data["scenarios"]["baseline"]
    if mutation == "missing_book":
        book.unlink()
    elif mutation == "missing_json":
        evidence.unlink()
    elif mutation == "source":
        book.write_bytes(book.read_bytes() + b"changed")
    elif mutation == "input":
        baseline["inputs"]["Main!B2"]["value2"] = 36
    elif mutation == "type":
        baseline["inputs"]["Main!B2"]["value2_type"] = "String"
    elif mutation == "expected":
        baseline["cells"]["Main!F13"]["value2"] += 1
    elif mutation == "period":
        del baseline["cells"]["Main!F13"]
    elif mutation == "scenario":
        del data["scenarios"]["age_and_rate"]
    if evidence.is_file():
        evidence.write_text(json.dumps(data), encoding="utf-8")
    with pytest.raises(AssertionError, match=message):
        path, scenarios = _term_life(tmp_path)
        source, _ = read_source(path, OUTPUT_CELLS)
        _compare_cells(path, "baseline", scenarios["baseline"]["cells"], source, "source")


@pytest.mark.parametrize(("coordinate", "value", "kind"), [("A1", 1, "Double"), ("A2", 2, "Double")])
def test_shared_input_types_do_not_coerce(coordinate, value, kind, tmp_path):
    shutil.copyfile(FIXTURES / "A.xlsx", tmp_path / "A.xlsx")
    path = FIXTURES / "A.json"
    record = json.loads(path.read_bytes())
    entry = next(item for item in record["inputs"] if item["address"] == coordinate)
    entry.update(value2=value, value2_type=kind)
    (tmp_path / path.name).write_text(json.dumps(record), encoding="utf-8")
    with pytest.raises(AssertionError, match=rf"A.xlsx Main!{coordinate} input: actual"):
        _shared("A", tmp_path)


def test_shared_error_code_and_position():
    path, rows = _shared("A")
    addresses = ("Main!D9", "Main!D10", "Main!D11")
    source, _ = read_source(path, addresses)
    native = [rows[address.split("!")[1]] for address in addresses]
    signed = [record["value2"] for record in native]
    errors = [_EXCEL_ERRORS.get(record["excel_error_code"]) for record in native]
    values = [_actual_value(source[address]) for address in addresses]
    _assert_matches(values, _with_native_errors(signed, errors), "A.xlsx Main!D9:D11")
    assert not _matches(values, _with_native_errors(signed, [errors[1], errors[0], errors[2]]), *TOLERANCE)
    changed = {addresses[0]: {**native[0], "excel_error_code": 2023}}
    with pytest.raises(AssertionError, match=r"A.xlsx A Main!D9 source .*inconsistent Excel error code"):
        _compare_cells(path, "A", changed, {addresses[0]: source[addresses[0]]}, "source")


def test_offline_capture_is_not_a_native_oracle_or_finalization_receipt(tmp_path, monkeypatch):
    offline = FIXTURES / "term_life.json"
    offline_bytes = offline.read_bytes()
    source = json.loads(offline_bytes)["provenance"]["source_sha256"]
    root = tmp_path / "workflow"
    contract, reports = _synthetic_receipt_set(tmp_path, monkeypatch, count=1, source_sha=source)
    golden = json.loads(reports[0].read_bytes())
    ledger = root / "workflow.json"
    ledger.write_text('{"synthetic_approval":"unchanged"}', encoding="utf-8")
    before = hash_file(ledger)
    native_path = root / "stage5" / "oracle" / "excel_oracle.json"
    native_path.write_bytes(offline_bytes)
    with pytest.raises(ValueError, match=r"baseline must be a gp.excel_oracle.v1 JSON object"):
        _preflight_oracle(json.loads(native_path.read_bytes()), source, "stage4")

    bundle_files = {"model.py": "synthetic-hash"}
    _verify_case_receipts(root, reports, contract, source, "stage4", "manifest", ["GP"], bundle_files)
    reports[0].write_bytes(offline_bytes)
    with pytest.raises(ValueError, match="exact-case standalone validation changed or is missing"):
        _verify_case_receipts(root, reports, contract, source, "stage4", "manifest", ["GP"], bundle_files)
    candidate = {**golden, **json.loads(offline_bytes)}
    reports[0].write_text(json.dumps(candidate), encoding="utf-8")
    with pytest.raises(ValueError, match="current receipt did not compare its own complete formula set"):
        _verify_case_receipts(root, reports, contract, source, "stage4", "manifest", ["GP"], bundle_files)
    assert hash_file(ledger) == before
