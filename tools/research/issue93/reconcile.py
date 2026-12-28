"""Compare the exact ordered output projection and validate native receipts."""

from datetime import datetime, timezone
import math
from pathlib import Path
from time import perf_counter

from excel_to_act.steps.native_policy import has_native_macro_policy
from tools.research.issue92.catalog import read_json, sha256

from .fixture import CASES, TARGETS, TOLERANCE, case_inputs, digest, target_addresses, write_json


STATUS = ("pass", "fail", "timeout", "unsupported", "skipped")
EXCEL_ERRORS = frozenset({
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
    "#GETTING_DATA", "#SPILL!", "#CALC!", "#CIRC!",
})


def result_row(case_id, values):
    return {"case_id": case_id, "targets": [[name, value] for name, value in values.items()]}


def expected_rows():
    # Independent fixture invariants guard the native and retained evidence; engines use the workbook.
    rows = []
    for case_id, (amount, stress) in CASES.items():
        rate = 0.05 if stress else 0.02
        first = amount * rate
        second = first * 0.8
        values = (rate, first, second, first + second, bool(stress),
                  {"excel_error": "#DIV/0!"} if stress else "ok")
        rows.append(result_row(case_id, dict(zip(TARGETS, values, strict=True))))
    return rows


def kind(value):
    if type(value) in (int, float) and math.isfinite(value):
        return "number"
    if type(value) is bool:
        return "boolean"
    if type(value) is str:
        return "text"
    if (type(value) is dict and value.keys() == {"excel_error"}
            and type(value["excel_error"]) is str and value["excel_error"] in EXCEL_ERRORS):
        return "error"
    return "missing" if value is None else "invalid"


def compare(actual, reference):
    counts = dict.fromkeys(STATUS, 0)
    details = []
    compared = 0
    max_absolute = max_relative = 0.0
    actual_ids = [row["case_id"] for row in actual]
    reference_ids = list(CASES)
    if [row["case_id"] for row in reference] != reference_ids:
        raise ValueError("Reference case IDs differ from the frozen workload")
    for index, expected in enumerate(reference):
        case_id = reference_ids[index]
        row = actual[index] if index < len(actual) else {}
        targets = row.get("targets", [])
        expected_targets = expected["targets"]
        if [item[0] for item in expected_targets] != list(TARGETS):
            raise ValueError(f"Reference target IDs differ in {case_id}")
        mismatches = []
        if row.get("case_id") != case_id or len(actual) > len(reference):
            mismatches.append({"reason": "case_ids", "expected": reference_ids, "actual": actual_ids})
        elif [item[0] for item in targets] != list(TARGETS):
            mismatches.append({"reason": "target_ids", "expected": list(TARGETS),
                               "actual": [item[0] for item in targets]})
        else:
            for (target_id, value), (_, oracle) in zip(targets, expected_targets, strict=True):
                compared += 1
                left, right = kind(value), kind(oracle)
                if right in ("missing", "invalid"):
                    raise ValueError(f"Reference has a {right} value for {case_id}/{target_id}")
                if left == right == "number":
                    delta = abs(value - oracle)
                    max_absolute = max(max_absolute, delta)
                    if delta:
                        max_relative = max(max_relative, delta / max(abs(value), abs(oracle)))
                    matches = math.isclose(value, oracle, abs_tol=TOLERANCE["absolute"],
                                           rel_tol=TOLERANCE["relative"])
                else:
                    matches = left == right and value == oracle
                if not matches:
                    if value == {"excel_error": "#N/IMPL!"}:
                        reason = "unsupported"
                    else:
                        reason = left if left in ("missing", "invalid") else "type" if left != right else "value"
                    mismatches.append({"reason": reason, "target": target_id, "actual": value,
                                       "expected": oracle, "actual_type": left, "expected_type": right})
        status = "fail" if mismatches else "pass"
        counts[status] += 1
        details.append({"case_id": case_id, "status": status, "mismatches": mismatches})
    return {"cases": counts, "details": details, "targets_compared": compared,
            "first_mismatch": next(({"case_id": item["case_id"], **item["mismatches"][0]}
                                    for item in details if item["mismatches"]), None),
            "max_absolute": max_absolute, "max_relative": max_relative}


def capture(workbook, workload, destination):
    from excel_to_act.steps.step5.scenario_excel import capture_scenarios

    targets = target_addresses()
    requests = [{"case_id": case, "inputs": case_inputs(values), "rates": {}, "targets": targets}
                for case, values in CASES.items()]
    provenance = {"origin": "native_excel", "calculation": "CalculateFullRebuild", "open_update_links": 0}

    def inspect(excel, book):
        provenance.update(copy_sha256=sha256(Path(book.FullName)), excel_version=str(excel.Version),
                          excel_build=str(excel.Build), read_only=book.ReadOnly,
                          ask_to_update_links=excel.AskToUpdateLinks)
        for address, formula, *_ in TARGETS.values():
            sheet, coordinate = address.split("!")
            if book.Worksheets.Item(sheet).Range(coordinate).Formula != formula:
                raise ValueError(f"Excel formula inspection differs at {address}")

    started = perf_counter()
    capture_scenarios(workbook, requests, list(targets.values()), output=destination / "native",
                      after_capture=inspect)
    provenance.update(captured_utc=datetime.now(timezone.utc).isoformat(),
                      capture_seconds=perf_counter() - started)
    records = [read_json(destination / "native" / f"{case}.json") for case in CASES]
    receipt = {"schema": 1, "workload_sha256": digest(workload), "provenance": provenance,
               "records": records}
    verify_receipt(receipt, workload)
    write_json(destination / "native-receipt.json", receipt)
    return receipt


def verify_receipt(receipt, workload):
    if not isinstance(receipt, dict) or not isinstance(receipt.get("provenance"), dict):
        raise ValueError("Native receipt has no provenance")
    provenance = receipt["provenance"]
    source = workload["workbook_sha256"]
    if (receipt.get("schema") != 1 or receipt.get("workload_sha256") != digest(workload)
            or provenance.get("origin") != "native_excel" or provenance.get("copy_sha256") != source
            or provenance.get("calculation") != "CalculateFullRebuild"
            or provenance.get("read_only") is not True or provenance.get("ask_to_update_links") is not False
            or type(provenance.get("open_update_links")) is not int or provenance["open_update_links"] != 0
            or not all(provenance.get(field) for field in ("excel_version", "excel_build", "captured_utc"))):
        raise ValueError("Native receipt provenance or source, workload and tolerance binding differs")
    addresses = target_addresses()
    records = receipt.get("records", [])
    if [record.get("case_id") for record in records] != list(CASES):
        raise ValueError("Native receipt case IDs differ")
    results = []
    for record, (case_id, values) in zip(records, CASES.items(), strict=True):
        expected_inputs = case_inputs(values)
        inputs = record.get("inputs", {})
        targets = record.get("targets", {})
        cells = record.get("cells", {})
        if (record.get("source_sha256") != source or type(record.get("calculation_state")) is not int
                or record["calculation_state"] != 0 or not has_native_macro_policy(record)
                or record.get("rates") != {} or list(inputs) != list(expected_inputs)
                or any(kind(value) != "number" or value != expected_inputs[address]
                       for address, value in inputs.items())
                or list(targets) != list(addresses) or list(cells) != list(addresses.values())
                or any(kind(targets[name]) != kind(cells[address]) or targets[name] != cells[address]
                       for name, address in addresses.items())):
            raise ValueError(f"Native input/output coverage or Excel settings differ in {case_id}")
        results.append(result_row(case_id, targets))
    if compare(results, expected_rows())["cases"]["pass"] != len(CASES):
        raise ValueError("Native results differ from the frozen fixture invariants")
    return results
