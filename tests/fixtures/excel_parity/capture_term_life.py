"""Opt-in native capture for the synthetic term-life parity fixture."""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
from hashlib import sha256
import json
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

from excel_to_act import __version__
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step5.scenario_excel import capture_scenarios


WORKBOOK = Path(__file__).with_name("term_life.xlsx")
SCHEMA = "test.excel_parity.term_life.v1"
TOOL = "capture_term_life.v1"
INPUT_ADDRESSES = ("Main!B2", "Main!B3", "Main!B4", "Main!B5")
SCENARIOS = {
    "baseline": (35, 1.0, 1, 3),
    "age_only": (36, 1.0, 1, 3),
    "rate_only": (35, 1.5, 1, 3),
    "age_and_rate": (36, 1.5, 1, 3),
    "rate_column": (35, 1.0, 2, 3),
    "last_maturity": (35, 1.0, 1, 4),
}
PERIOD_ROWS = (12, 13, 14, 15)
PERIOD_COLUMNS = "BCDEFGHIJ"
PERIOD_CELLS = tuple(f"Main!{column}{row}" for row in PERIOD_ROWS for column in PERIOD_COLUMNS)
TARGETS = {
    "premium_per_policy": "Main!B9",
    "total_premiums": "Main!B18",
    "total_claims": "Main!B19",
    "total_net_cashflow": "Main!B20",
    "final_in_force": "Main!B21",
}
OUTPUT_CELLS = (*TARGETS.values(), *PERIOD_CELLS)


def value2_record(value):
    # This business fixture has scalar, non-error outputs. Capture must stop on an Excel error.
    value_type = {bool: "Boolean", str: "String", int: "Double", float: "Double"}.get(type(value))
    if value_type is None:
        raise ValueError(f"Unexpected term-life Excel Value2: {value!r}")
    return {"value2": value, "value2_type": value_type, "excel_error_code": None}


def input_digest(inputs: dict) -> str:
    payload = json.dumps(inputs, sort_keys=True, separators=(",", ":"), allow_nan=False)
    return sha256(payload.encode("utf-8")).hexdigest()


def capture(destination: Path) -> Path:
    if sys.platform != "win32" or os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1":
        raise RuntimeError("Native capture requires Windows Excel and EXCEL_TO_ACT_TEST_NATIVE=1")
    if destination.exists():
        raise FileExistsError(f"Capture requires a fresh output directory: {destination}")
    requests = [
        {"case_id": case, "inputs": dict(zip(INPUT_ADDRESSES, inputs, strict=True)),
         "rates": {}, "targets": TARGETS}
        for case, inputs in SCENARIOS.items()
    ]

    def inspect_open_copy(excel, book):
        provenance.update({
            "source_copy_sha256": hash_file(Path(book.FullName)),
            "excel_version": str(excel.Version),
            "excel_build": str(excel.Build),
            "ask_to_update_links": excel.AskToUpdateLinks,
            "opened_read_only": book.ReadOnly,
        })
        if not (provenance["opened_read_only"] is True and provenance["ask_to_update_links"] is False):
            raise RuntimeError("Excel did not confirm read-only, link-disabled capture")
        for address in OUTPUT_CELLS:
            sheet, coordinate = address.split("!")
            cell = book.Worksheets.Item(sheet).Range(coordinate)
            if cell.HasFormula is not True:
                raise ValueError(f"Missing native term-life formula at {address}")
            formulas[address] = cell.Formula

    source_hash = hash_file(WORKBOOK)
    provenance = {
        "source_sha256": source_hash,
        "engine": "Microsoft Excel",
        "calculation": "CalculateFullRebuild",
        "open_update_links": 0,  # Explicit argument of the shared scenario capture call.
        "package_version": __version__,
        "capture_script_sha256": hash_file(Path(__file__)),
    }
    formulas = {}
    scenarios = {}
    with TemporaryDirectory(prefix="term-life-native-records-") as directory:
        raw = Path(directory)
        capture_scenarios(WORKBOOK, requests, list(OUTPUT_CELLS), output=raw,
                          after_capture=inspect_open_copy)
        if provenance["source_copy_sha256"] != source_hash or hash_file(WORKBOOK) != source_hash:
            raise ValueError("Term-life workbook or native opening copy changed during capture")
        for request in requests:
            case = request["case_id"]
            record = json.loads((raw / f"{case}.json").read_text(encoding="utf-8"))
            if record["case_id"] != case or record["source_sha256"] != source_hash:
                raise ValueError(f"Native term-life record identity differs: {case}")
            inputs = {address: value2_record(value) for address, value in record["inputs"].items()}
            cells = {}
            for address in OUTPUT_CELLS:
                try:
                    cells[address] = {"formula": formulas[address], **value2_record(record["cells"][address])}
                except ValueError as exc:
                    raise ValueError(f"Native term-life result {case} {address}: {exc}") from exc
            by_target = {name: cells[address]["value2"] for name, address in TARGETS.items()}
            if record["targets"] != by_target:
                raise ValueError(f"Native term-life target readbacks differ: {case}")
            scenarios[case] = {
                "inputs": inputs,
                "inputs_sha256": input_digest(inputs),
                "calculation_state": record["calculation_state"],
                "engine_settings": record["engine_settings"],
                "cells": cells,
            }

    provenance["captured_utc"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    data = {"schema_version": SCHEMA, "tool_version": TOOL, "workbook": WORKBOOK.name,
            "provenance": provenance, "scenarios": scenarios}
    payload = json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n"
    destination.mkdir()
    path = destination / "term_life.json"
    with path.open("x", encoding="utf-8", newline="\n") as output:
        output.write(payload)
    return path


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, required=True, help="new directory for a reviewed capture")
    args = parser.parse_args()
    try:
        print(capture(args.out))
    except (RuntimeError, FileExistsError) as exc:
        parser.exit(1, f"{exc}\n")
