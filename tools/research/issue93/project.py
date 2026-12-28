"""Read the synthetic design and exercise the existing modular standalone generator."""

from collections import Counter
from contextlib import closing
from cProfile import Profile
import json
from pathlib import Path
import runpy
import subprocess
import sys
from time import perf_counter

from tools.research.issue92.catalog import read_json, sha256

from .fixture import CASES, FIXED, INPUTS, TARGETS, target_addresses, write_json
from .reconcile import compare, expected_rows, result_row


ROOT = Path(__file__).resolve().parents[3]


def build(workbook, destination):
    from openpyxl.utils.cell import coordinate_to_tuple

    from excel_to_act.steps.step3.calculation import FormulaEvaluator
    from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files

    # Reuse the finite-design adapter also used by the #67 parity and #71 research tools.
    sys.path.insert(0, str(ROOT / "tests"))
    try:
        from excel_parity_support import build_plan, source_programs
    finally:
        sys.path.pop(0)

    source = sha256(workbook)
    targets = target_addresses()
    cells, edges, branches = {}, {}, {}
    for stress in (0, 1):
        with closing(FormulaEvaluator(workbook)) as evaluator:
            evaluator.workbook["Model"]["B3"] = stress
            for address in targets.values():
                evaluator.evaluate_cell("Model", *coordinate_to_tuple(address.split("!")[1]))
            cells.update(evaluator.cells)
            edges.update(evaluator.edges)
            branches[stress] = evaluator.branches
    trace = {"source_sha256": source, "cells": list(cells.values()),
             "edges": list(edges.values()), "lookups": []}
    raw_extents = {name: item[0] for name, item in (INPUTS | FIXED).items()}
    raw = {address: value for address, value, *_ in (INPUTS | FIXED).values()}
    plan, _ = build_plan(trace, raw_extents, targets)
    plan["reference_resolution"] = {"named_references": [
        {"name": name, "kind": "variable_coordinate", "variable_id": name, "indices": []}
        for name in targets
    ]}
    profile = {"source_sha256": source, "families": [
        {"family_id": item["source_family_id"], "member_count": item["member_count"],
         "source_members": item["source_members"]} for item in plan["source_mappings"]
    ]}
    destination.mkdir()
    paths = {}
    for name, data in (("design", plan), ("trace", trace), ("profile", profile), ("branch-trace", branches)):
        paths[name] = destination / f"{name}.json"
        write_json(paths[name], data)
    hashes = {key: sha256(path) for key, path in paths.items()}
    interface = {
        "schema_version": "step3.tool_interface.v1", "contract_readiness": {"status": "defined"},
        "bindings": {"source": {"workbook_sha256": source}, "design": {"sha256": hashes["design"]},
                     "input_boundary": {"kind": "synthetic_research", "version": "issue93.v1"}},
        "support_domain": {"status": "fixed_trace", "active_trace_sha256": hashes["trace"],
                           "external_policy": {}},
        "objects": [
            {"variable_id": name, "logical_name": name, "mutability": "mutable" if name in INPUTS else "immutable",
             "shape": [], "axes": [], "value_type": "integer" if name == "stress_scenario" else "number",
             "required": True, "default_policy": {"status": "none"},
             "allowed_range": ({"status": "declared", "minimum": 0, "maximum": 1}
                               if name == "stress_scenario" else {"status": "unbounded"})}
            for name in raw_extents
        ],
        "outputs": {"properties": {}},
        "source_provenance": {"inputs": {name: {"role": "source_raw"} for name in raw_extents}},
    }
    write_json(destination / "interface.json", interface)
    built = build_modular_bundle_files(
        semantic_plan=plan, source_profile=profile, trace=trace, raw_source_values=raw,
        source_path=workbook, semantic_plan_path=paths["design"], source_profile_path=paths["profile"],
        semantic_map_path=paths["design"], revision_dir=destination / "generated",
        target_names=list(targets), path_coverage={}, source_sha256=source, design_sha256=hashes["design"],
        semantic_plan_sha256=hashes["design"], source_profile_sha256=hashes["profile"],
        trace_sha256=hashes["trace"], trace_path=paths["trace"], trace_source="Issue #93 synthetic branches",
        scenario_ids=list(CASES), variable_interface=interface, programs=source_programs(trace),
    )
    return Path(built["bundle"])


def open_model(bundle):
    sys.path.insert(0, str(bundle))
    return runpy.run_path(str(bundle / "model.py"))["run_model"]


def evaluate(model, values):
    inputs = {name: {"values": value, "axes": []} for name, value in zip(INPUTS, values, strict=True)}
    response = model(inputs, {})
    if response["status"] != "pass" or response["formula_count"] != len(TARGETS):
        raise ValueError("Project model returned incomplete formula coverage")
    return response["targets"]


def quality(bundle):
    model = open_model(bundle)
    manifest = read_json(bundle / "family_manifest.json")
    names = set(manifest["source_family_to_function"].values())
    probes = []
    for case, values in CASES.items():
        before = perf_counter()
        profile = Profile()
        result = profile.runcall(evaluate, model, values)
        counts = Counter()
        for stats in profile.getstats():
            if getattr(stats.code, "co_name", None) in names:
                counts[stats.code.co_name] += stats.callcount
        ordered = {name: result[name] for name in TARGETS if name in result}
        probes.append({"case_id": case, "observed_family_calls": dict(counts),
                       "outside_benchmark_seconds": perf_counter() - before,
                       "result": result_row(case, ordered)})
    comparison = compare([probe["result"] for probe in probes], expected_rows())
    return {
        "scope": "Six scalar families; profile per case outside benchmark timings",
        "generated_files_sha256": {path.name: sha256(path) for path in sorted(bundle.glob("*"))
                                   if path.is_file()},
        "business_names": manifest["source_family_to_function"],
        "source_coordinates": target_addresses(),
        "case_probes": probes,
        "dependency_update": comparison,
        "input_modification_cost": {"editable_values_per_single_change": 1, "generated_source_edits": 0,
                                    "bundle_rebuilds": 0, "entry_point": "run_model(inputs, {})"},
    }



def change_formula(workbook, bundle, destination):
    from openpyxl import load_workbook

    destination.mkdir()
    edited = destination / "edited-claims.xlsx"
    with closing(load_workbook(workbook, keep_links=False)) as book:
        book["Model"]["D4"] = "=B2*D2*B6*B6"
        book.save(edited)
    start = perf_counter()
    edited_bundle = build(edited, destination / "build")
    rebuild_seconds = perf_counter() - start
    inputs = [{name: {"values": value, "axes": []} for name, value in zip(INPUTS, values, strict=True)}
              for values in CASES.values()]
    write_json(destination / "requests.json", inputs)
    runner = (
        "import json,sys; sys.path.insert(0,'.'); from model import run_model; "
        "print(json.dumps([run_model(request, {})['targets'] for request in json.load(sys.stdin)]))"
    )
    with (destination / "requests.json").open("rb") as requests:
        completed = subprocess.run([sys.executable, "-I", "-B", "-S", "-c", runner],
                                   cwd=edited_bundle, stdin=requests, capture_output=True, check=True, timeout=30)
    (destination / "standalone-outputs.json").write_bytes(completed.stdout)
    changed = json.loads(completed.stdout)
    actual = [result_row(case_id, {name: values[name] for name in TARGETS if name in values})
              for case_id, values in zip(CASES, changed, strict=True)]
    expected = expected_rows()
    for row in expected:
        period_one = row["targets"][1][1]
        period_two = period_one * 0.8**2
        row["targets"][2][1] = period_two
        row["targets"][3][1] = period_one + period_two

    def direct_period_two(build_directory):
        trace = read_json(build_directory / "trace.json")
        return sorted(edge["prerequisite"] for edge in trace["edges"] if edge["consumer"] == "Model!D4")

    edits = [path.name for path in sorted(edited_bundle.iterdir())
             if path.is_file() and path.suffix == ".py"
             and sha256(path) != sha256(bundle / path.name)]
    return {"coordinate": "Model!D4", "from": TARGETS["period_two_claim"][1], "to": "=B2*D2*B6*B6",
            "workbook_formula_edits": 1, "manual_generated_python_edits": 0, "rebuild_seconds": rebuild_seconds,
            "changed_generated_python_files": edits,
            "old_direct_precedents": direct_period_two(bundle.parents[1]),
            "new_direct_precedents": direct_period_two(edited_bundle.parents[1]),
            "expected_changed_targets": ["period_two_claim", "total_claim"],
            "comparison": compare(actual, expected)}


if __name__ == "__main__":
    bundle = Path(sys.argv[1])
    workbook, evidence = map(Path, sys.argv[2:4])
    result = quality(bundle)
    result["formula_modification_cost"] = change_formula(workbook, bundle, evidence.parent / "maintenance")
    write_json(evidence, result)
    if any(result_item["cases"]["pass"] != len(CASES) for result_item in (
        result["dependency_update"], result["formula_modification_cost"]["comparison"],
    )):
        raise SystemExit(1)
