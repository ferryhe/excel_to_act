"""Verify synthetic output and active-read assertions from the stored research runs."""
import argparse
import json
from math import isclose
from pathlib import Path
from statistics import median


def read(path):
    return json.loads(path.read_bytes())


def matches(left, right):
    if type(left) in (int, float) and type(right) in (int, float):
        return isclose(left, right, abs_tol=1e-12, rel_tol=1e-12)
    return type(left) is type(right) and left == right


def check(left, right):
    assert left.keys() == right.keys(), (left, right)
    assert all(matches(left[name], value) for name, value in right.items()), (left, right)


def verify_restructured(directory, layout):
    folder = directory / layout
    spec = read(folder / "spec.json")
    project = read(folder / "python.json")
    native = read(folder / "rust-read.json")["scenarios"]
    plain = read(folder / "rust-plain.json")["scenarios"]
    wheel = read(folder / "wheel.json")["scenarios"]
    graph = read(folder / "static.json")["scenarios"]
    deltas = read(folder / "rust-delta.json")["scenarios"]
    labels = [entry["id"] for entry in spec["targets"]]
    count = 0
    for case, py, rust, evaluated, static, delta, bare in zip(
            spec["scenarios"], project, native, wheel, graph, deltas, plain, strict=True):
        scenario = case["id"]
        for row in (py, rust, evaluated, static, delta, bare):
            assert row["scenario"] == scenario, (scenario, row["scenario"])
        excel = read(folder / "native" / f"{scenario}.json")
        assert excel["source_sha256"] == spec["workbook_sha256"]
        assert set(excel["targets"]) == set(labels) - {"active_cycle"}
        assert list(py["values"]) == labels, (scenario, list(py["values"]), labels)
        expected = py["values"].copy()
        if layout == "restructured":
            assert "active formula cycle" in expected.pop("active_cycle")["blocked"]
        check(expected, excel["targets"])
        evaluated_values = []
        for row in (evaluated, static):
            assert list(row["values"]) == labels, (scenario, list(row["values"]), labels)
            evaluated_values.append(row["values"].copy())
        for row in (rust, delta, bare):
            evaluated_values.append(dict(zip(labels, row["values"], strict=True)))
        for observed in evaluated_values:
            if layout == "restructured":
                assert observed.pop("active_cycle") == {"excel_error": "#CIRC!"}
            check(observed, excel["targets"])
        count += len(expected)
    if layout == "issue":
        d1 = native[0]["reads"][0]["rectangles_zero_based_inclusive"]
        keys, selected = native[0]["reads"][1]["rectangles_zero_based_inclusive"][1:]
        assert d1 == [["Main", 0, 0, 0, 0], ["Main", 0, 1, 0, 1]]
        assert keys == ["Main", 2, 0, 3, 0] and selected == ["Main", 2, 1, 2, 1]
        assert native[2]["reads"][0]["rectangles_zero_based_inclusive"][-1] == ["Main", 0, 2, 0, 2]
        assert native[2]["reads"][1]["rectangles_zero_based_inclusive"][-1] == ["Main", 3, 1, 3, 1]
        assert len(native[2]["reads"][2]["rectangles_zero_based_inclusive"]) == 1
        assert set(graph[0]["static"]["Main!D1"]["nodes"]) == {"Main!A1", "Main!B1", "Main!C1", "Main!D1"}
        assert graph[0]["truncated"]["Main!D1"]["truncation"]["incomplete"]
        assert deltas[1]["changed_regions_zero_based_inclusive"] == [] and d1
    else:
        reads = {row["id"]: row for row in native[0]["reads"]}
        assert reads["condition"]["folded_names"] == ["settlementmode"]
        assert ["Rate Shelf", 16, 10, 16, 10] not in reads["condition"]["rectangles_zero_based_inclusive"]
        assert any(edge["consumer"] == "Settlement!C8" and edge["prerequisite"] == "Rate Shelf!K17"
                   for edge in project[0]["edges"])
        assert reads["array_anchor"]["result"] == [[4.0, 9.0]]
        assert reads["array_follower"]["status"] == "no_formula_text_at_target"
        assert any(edge["relationship"] == "array_formula_anchor" for edge in project[0]["edges"])
    return count


def verify_93(directory, capture):
    spec = read(directory / "issue93" / "spec.json")
    labels = [target["id"] for target in spec["targets"]]
    reference = {}
    for scenario in spec["scenarios"]:
        record = read(capture / "native" / (scenario["id"] + ".json"))
        assert record["source_sha256"] == spec["workbook_sha256"]
        reference[scenario["id"]] = record
    assert len(reference) == 5 and len(labels) == 6
    standalone = read(directory / "standalone" / "isolated-results.json")["scenarios"]
    received = [row["scenario"] for row in standalone]
    assert received == list(reference), ("isolated standalone scenario order and coverage", received, list(reference))
    for row in standalone:
        excel = reference[row["scenario"]]
        check(row["values"], excel["targets"])
        check(row["cells"], {target["address"].lower().split("!")[0] + "!" + target["address"].split("!")[1]:
                             excel["targets"][target["id"]] for target in spec["targets"]})
    timings = read(directory / "timings.json")
    counts = {}
    for mode, runs in timings["runs"].items():
        count = 0
        for run in runs:
            assert [row["scenario"] for row in run["scenarios"]] == list(reference)
            for row in run["scenarios"]:
                observed = row["values"]
                if isinstance(observed, list):
                    observed = dict(zip(labels, observed, strict=True))
                check(observed, reference[row["scenario"]]["targets"])
                count += len(observed)
        counts[mode] = {"matched": count, **timings["median"][mode]}
        setup = [run["setup_seconds"] for run in runs if run["setup_seconds"] is not None]
        if setup:
            counts[mode]["setup_ms"] = median(setup) * 1000
    return counts


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument("capture", type=Path)
    args = parser.parse_args()
    print(json.dumps({"original": verify_restructured(args.directory, "issue"),
                      "restructured": verify_restructured(args.directory, "restructured"),
                      "issue93": verify_93(args.directory, args.capture)}, indent=2))
