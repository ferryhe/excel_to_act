"""Reconcile full rows against native Excel and summarize the frozen performance run."""

import argparse
from collections import defaultdict
from contextlib import ExitStack
from functools import lru_cache
import json
from pathlib import Path
import statistics

from excel_to_act.steps.step5.scenario_excel import compare_scenario
from excel_to_act.steps.step5.workflow import _matches

from design import (
    BRANCH_SITE, FIRST_ROW, PERIODS, PROJECTION, TARGETS, THRESHOLDS, TOLERANCE, WARM_CALLS, WORKERS,
    canonical, digest, native_request,
)
from measure import verify_freeze
from replay import MODES, requests


def compare_values(actual, expected, path=()):
    """Yield leaf differences in order. Allow tolerance only on model evidence values."""
    if isinstance(expected, dict) and isinstance(actual, dict):
        if list(actual) != list(expected):
            yield path, list(actual), list(expected)
        else:
            for key in expected:
                yield from compare_values(actual[key], expected[key], (*path, key))
    elif isinstance(expected, list) and isinstance(actual, list):
        if len(expected) != len(actual):
            yield path, len(actual), len(expected)
        else:
            for index, (left, right) in enumerate(zip(actual, expected, strict=True)):
                yield from compare_values(left, right, (*path, index))
    elif (path and path[0] in {"cells", "targets", "calculated_variables"}
          and (path[0] != "calculated_variables" or path[-1] == "value")):
        if not _matches(actual, expected, TOLERANCE, TOLERANCE):
            yield path, actual, expected
    elif actual != expected or type(actual) is not type(expected):
        yield path, actual, expected


@lru_cache(maxsize=1)
def _shape():
    by_address = {address.replace("Main!", "main!"): (target, []) for target, address in TARGETS.items()}
    by_address.update({f"main!{column}{FIRST_ROW + index}": (variable, [index])
                       for variable, column in PROJECTION.items() for index in range(PERIODS)})
    return dict(sorted(by_address.items()))


def check_shape(row, case_id, source):
    by_address = _shape()
    count = len(by_address)
    if (row["case_id"] != case_id or row["status"] != "pass" or row["source_sha256"] != source
            or row["execution_mode"] != "variable_input" or row["branch_hits"] != {BRANCH_SITE: 3}
            or any(row[key] != count for key in ("formula_count", "cell_count", "calculated_value_count"))
            or row["calculated_variable_count"] != len(TARGETS) + len(PROJECTION)
            or list(row["cells"]) != list(by_address) or list(row["targets"]) != sorted(TARGETS)
            or any(type(value) not in (int, float) for value in row["cells"].values())):
        raise ValueError(f"Status, source, formula coordinates, output order or error codes differ: {case_id}")
    variables = defaultdict(list)
    for address, (name, indices) in by_address.items():
        variables[name].append((indices, row["cells"][address]))
    if list(variables) != list(row["calculated_variables"]):
        raise ValueError(f"Calculated variable order differs: {case_id}")
    for name, values in variables.items():
        record = row["calculated_variables"][name]
        shape = [PERIODS] if name in PROJECTION else []
        demanded = [{"indices": indices, "value": value} for indices, value in sorted(values)]
        if record != {"shape": shape, "demanded_values": demanded}:
            raise ValueError(f"Variable shape, indices or evidence differs: {case_id} {name}")


def check_native(root, row, request, native):
    expected = native_request(request)
    provenance = json.loads((root / "native/provenance.json").read_bytes())
    source = provenance["source_sha256"]
    if (source != provenance["copy_sha256"] or not provenance["opened_read_only"]
            or provenance["ask_to_update_links"] or provenance["open_update_links"] != 0):
        raise ValueError("Native Excel source identity or opening settings differ")
    check_shape(row, request["case_id"], source)
    active = [address.replace("main!", "Main!") for address in _shape()]
    if set(active) != set(native["cells"]) or any(type(v) not in (int, float) for v in native["cells"].values()):
        raise ValueError(f"Native Excel coverage or error codes differ: {request['case_id']}")
    record = {"case_id": row["case_id"], "targets": row["targets"],
              "cells": dict(zip(active, row["cells"].values(), strict=True))}
    for kind in ("inputs", "rates"):
        record[kind] = {address: row["raw_inputs"][address.replace("Main!", "main!").replace("Scenario!", "scenario!")]
                        for address in expected[kind]}
    term = expected["inputs"]["Main!B5"]
    branch_bits = 0
    for index in range(PERIODS):
        row_number = FIRST_ROW + index
        period = index + 1
        phase = int(period <= term) + int(period == term)
        bit = native["cells"][f"Main!N{row_number}"]
        if native["cells"][f"Main!M{row_number}"] != phase or bit != (1 if index == 0 else 2):
            raise ValueError(f"Native Excel lapse/maturity phase or opening branch differs at Main!M{row_number}:N{row_number}")
        branch_bits |= int(bit)
    if row["branch_hits"] != {BRANCH_SITE: branch_bits}:
        raise ValueError(f"Native Excel opening branch evidence differs: {request['case_id']}")
    report = compare_scenario(expected, native, record, active, source_sha256=source)
    report["max_address"] = max(active, key=lambda address: abs(native["cells"][address] - record["cells"][address]))
    return report


def _read_rows(stack, directory, cause):
    paths = [directory / f"{mode}-{cause}" / "full.jsonl" for mode in MODES]
    return [map(json.loads, stack.enter_context(path.open("rb"))) for path in paths]


def compare_evidence(root, sample, directory, freeze, *, cause="api"):
    inputs = requests(root, sample, freeze)
    source = freeze["assets"]["term-life-issue71.xlsx"]
    result = {mode: {"cases": 0, "formula_values": 0, "max_abs_vs_serial": 0.0,
                     "worst_vs_serial": None, "first_difference": None} for mode in MODES}
    native_check = sample == "small" and "native/provenance.json" in freeze["assets"]
    if native_check:
        for item in result.values():
            item["native"] = {"cases": [], "max_abs": 0.0, "first_difference": None}
    with ExitStack() as stack:
        streams = _read_rows(stack, directory, cause)
        for expected, serial, batch, period in zip(inputs, *streams, strict=True):
            case_id = expected["case_id"]
            native = json.loads((root / "native" / f"{case_id}.json").read_bytes()) if native_check else None
            contract = native_request(expected)
            raw = {address.replace("Main!", "main!").replace("Scenario!", "scenario!"): value
                   for address, value in (contract["inputs"] | contract["rates"]).items()}
            for mode, row in zip(MODES, (serial, batch, period), strict=True):
                item = result[mode]
                check_shape(row, case_id, source)
                if row["raw_inputs"] != raw:
                    raise ValueError(f"Runtime inputs differ from the preset case {case_id} on {mode}")
                item["cases"] += 1
                item["formula_values"] += len(row["cells"])
                difference = next(compare_values(row, serial), None) if mode != "serial" else None
                if difference and item["first_difference"] is None:
                    item["first_difference"] = {"case_id": case_id, "difference": difference}
                if mode != "serial":
                    worst = max(row["cells"], key=lambda address: abs(row["cells"][address] - serial["cells"][address]))
                    error = abs(row["cells"][worst] - serial["cells"][worst])
                    if error > item["max_abs_vs_serial"]:
                        item.update(max_abs_vs_serial=error, worst_vs_serial={"case_id": case_id, "address": worst})
                if native_check:
                    report = check_native(root, row, expected, native)
                    native_report = item["native"]
                    native_report["cases"].append({"case_id": case_id, **report})
                    native_report["max_abs"] = max(native_report["max_abs"], report["max_abs"])
                    if report["mismatches"] and native_report["first_difference"] is None:
                        native_report["first_difference"] = {"case_id": case_id, **report["mismatches"][0]}
    return result


def performance(directory):
    result = {}
    for mode in MODES:
        api = json.loads((directory / f"{mode}-api" / "run.json").read_bytes())
        cold = json.loads((directory / f"{mode}-cold" / "run.json").read_bytes())
        samples = api["samples"]
        records = samples + cold["samples"]
        expected_workers = 0 if mode == "serial" else WORKERS
        expected_scope = "serial_api_cumulative" if mode == "serial" else "batch_api"
        if len(samples) != 1 + WARM_CALLS or len(cold["samples"]) != 1 or any(
            row["workers"] != expected_workers or row["timer_scope"] != expected_scope
            or row["detail"] != "full" or row["case_count"] != 400 or row["periods"] != PERIODS
            or (mode != "serial" and row["stats"]["partitions"] != [100] * WORKERS)
            or (mode == "period" and (row["stats"]["period_cases"] != 400
                                      or row["stats"]["period_formula_cells"] != 400 * PERIODS * len(PROJECTION)))
            for row in records
        ):
            raise ValueError(f"Incomparable timing protocol or execution coverage: {mode}")
        for cause, record in (("api", samples[0]), ("cold", cold["samples"][0])):
            saved = directory / f"{mode}-{cause}" / "full.jsonl"
            if saved.stat().st_size != record["result_bytes"] or digest(saved) != record["result_sha256"]:
                raise ValueError(f"Full result differs from measured hash: {saved}")
        if cold["samples"][0]["result_sha256"] != samples[0]["result_sha256"]:
            raise ValueError(f"Cold {mode} result differs from API samples")
        warm = [row["seconds"] for row in samples[1:]]
        peaks = [row["peak_working_set_bytes"] for row in records]
        result[mode] = {"first_seconds": samples[0]["seconds"], "api": api, "cold": cold,
                        "warm_median_seconds": statistics.median(warm), "warm_range_seconds": [min(warm), max(warm)],
                        "cold_seconds": cold["process_end_to_end_seconds"],
                        "peak_bytes": max(peaks) if all(peak is not None for peak in peaks) else None,
                        "result_bytes": samples[0]["result_bytes"],
                        "actual_workers": sorted({row["stats"]["workers_used"] for row in records})}
    baseline, experiment = result["batch"], result["period"]
    equal_workers = baseline["actual_workers"] == experiment["actual_workers"] == [WORKERS]
    ratios = {"warm": experiment["warm_median_seconds"] / baseline["warm_median_seconds"] if equal_workers else None,
              "cold": experiment["cold_seconds"] / baseline["cold_seconds"] if equal_workers else None,
              "peak": experiment["peak_bytes"] / baseline["peak_bytes"]
                      if equal_workers and None not in (experiment["peak_bytes"], baseline["peak_bytes"]) else None}
    gates = {name: ratio <= THRESHOLDS[f"{name}_ratio_max"] if ratio is not None else None
             for name, ratio in ratios.items()}
    return {"paths": result, "ratios": ratios, "gates": gates, "actual_worker_comparison": equal_workers}


def compare_run(root, small, large=None):
    freeze = verify_freeze(root)
    small_report = compare_evidence(root, "small", small, freeze)
    native_available = all("native" in item for item in small_report.values())
    native_ok = native_available and all(item["native"]["first_difference"] is None for item in small_report.values())
    result = {"freeze": freeze, "native_status": ("unverified" if not native_available else "pass" if native_ok else "fail"),
              "small": small_report}
    if large is not None:
        large_report = compare_evidence(root, "large", large, freeze)
        cold_report = compare_evidence(root, "large", large, freeze, cause="cold")
        perf = performance(large)
        comparisons = (small_report, large_report, cold_report)
        full_parity = all(item["first_difference"] is None for run in comparisons for item in run.values())
        complete = perf["actual_worker_comparison"] and None not in perf["gates"].values() and native_available
        result.update(large=large_report, cold_parity=cold_report, performance=perf, full_parity=full_parity,
                      decision=("unverified" if not complete else "stop"
                                if not full_parity or not native_ok or False in perf["gates"].values() else "retain_prototype"))
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("root", type=Path)
    parser.add_argument("small", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--large", type=Path)
    args = parser.parse_args()
    document = compare_run(args.root.resolve(), args.small.resolve(), args.large.resolve() if args.large else None)
    with args.out.open("xb") as stream:
        stream.write(canonical(document))
    print(document.get("decision", document["native_status"]))
