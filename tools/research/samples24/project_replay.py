"""Research-only replay of frozen baseline inputs, separate from workflow approvals."""
import hashlib
import json
from pathlib import Path
import shutil
import subprocess
import sys
from time import perf_counter

from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step4.modular_bundle import (
    _formula_cell_bindings, _named_bindings, _raw_bindings, _source_index, _target_bindings,
)
from excel_to_act.steps.step4.modular_compiler import _address_key, bind_mapped_families, grouped_execution
from .benchmark import matches, ROOT


def analyze(work, dest):
    from excel_to_act.steps.step1.workflow import convert_directory
    from excel_to_act.steps.step2.prepare import prepare
    from excel_to_act.steps.step2.workflow import build_index

    first, second = dest / "step1", dest / "step2"
    converted = convert_directory(work / "input", first)
    index = build_index(first / converted["artifacts"][0]["path"], first, second)
    result = {"inventory": converted["entries"][0]["status"], "index": index["status"]}
    if (second / "index.json").exists():
        prepared = prepare(second / "index.json", first, dest / "read")
        result["graphs"] = prepared.get("metrics", {}).get("graph_builds", 0)
    return result


def rust_probe(trace, programs, targets, out, *, semantic_plan=None):
    """Replay the same mapped source groups as Python, without creating approval evidence."""
    from excel_parity_support import standalone_plan

    # Reject unsupported operations before materializing a large, unusable schedule.
    for address, program in programs.items():
        try:
            rust_project._expression(program, str, str, epoch=trace['criteria_epoch'])
        except ValueError as exc:
            raise ValueError(f"Case base at {address}: {exc}") from exc
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    semantic = semantic_plan if semantic_plan is not None else standalone_plan(trace, raw)
    index, variables = _source_index(semantic)
    names = _named_bindings(semantic, index, {_address_key(a) for a in raw})
    outputs = _target_bindings(targets, index, variables, names)
    layout = {"raw_bindings": _raw_bindings(semantic, index, variables),
              "target_bindings": {key: var for key, (var, _) in outputs.items()},
              "target_indices": {key: indices for key, (_, indices) in outputs.items()}}
    cells = _formula_cell_bindings(semantic, trace, index)
    for cell in cells:
        if cell["role"] != "ordinary_formula" or len(cell["indices"]) > 1:
            raise ValueError(f"Case base at {cell['address']}: Rust does not support array formulas")
    bound = bind_mapped_families(semantic, trace, programs, named_bindings=names)
    steps = grouped_execution(semantic, bound, fallback_trace=trace)
    request = {"input_overrides": [], "source_sha256": trace["source_sha256"]}
    case = {"id": "base", "trace": trace, "request": json.dumps(request).encode(), "raw_request": request,
            "metadata": {"formula_cells": cells, "named_bindings": names, "fixed_raw_bindings": [],
                         "criteria_epoch": trace["criteria_epoch"], "calculation_steps": steps}}
    rust_project.write_project(out, None, layout, [case],
                               {address: member["formula"] for address, member in bound["formula_members"].items()})


REPLAY = """
import json, sys, time
sys.path.insert(0, '.')
import model
times = []
for i in range(6):
    start = time.perf_counter()
    result = model.run_model()
    times.append((time.perf_counter()-start)*1000)
    if i == 0:
        first = result
    assert first == result and result["status"] == "pass"
print(json.dumps([times, first["targets"]], allow_nan=False))
"""


def probe(work, folder, book):
    from excel_parity_support import read_source, run_standalone, source_programs, standalone_plan

    source = work / "input" / book["name"]
    assert hashlib.sha256(source.read_bytes()).hexdigest() == book["input_sha256"]
    targets = json.loads((work / "targets.json").read_bytes())
    expected = json.loads((work / "base.json").read_bytes())["cells"]
    started = perf_counter()
    _, trace = read_source(source, targets, complete_arrays=True)
    programs = source_programs(trace)
    result = {"trace_ms": (perf_counter()-started)*1000, "expressions": len(programs)}
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan = standalone_plan(trace, raw)
    try:
        rust_probe(trace, programs, targets, folder / "rust", semantic_plan=plan)
    except (ValueError, KeyError) as error:
        result["rust_error"] = str(error)[:170]
    copy = folder / source.name
    shutil.copyfile(source, copy)
    run_standalone(copy, plan, trace, programs, raw, targets, "base", folder)
    assert not copy.exists()
    times, values = json.loads(subprocess.check_output(
        [sys.executable, "-I", "-S", "-c", REPLAY], cwd=folder / "isolated", timeout=180))
    result["python_correct"] = sum(a in expected and matches(expected[a], values.get(a)) for a in targets)
    result["python_ms"] = times
    return result


if __name__ == "__main__":
    sys.path.insert(0, str(ROOT.parents[2] / "tests"))
    root = Path(sys.argv[1]).resolve()
    output = root / sys.argv[2]
    output.mkdir()
    for i, book in enumerate(json.loads((ROOT / "expanded/measurements.json").read_bytes())["samples"], 1):
        if not book["checked"]:
            continue
        dest = output / str(i)
        dest.mkdir()
        try:
            result = probe(root / str(i), dest, book)
        except Exception as exc:
            result = {"error": type(exc).__name__ + " " + str(exc)[:130]}
        print(i, result, flush=True)
        (dest / "probe.json").write_text(json.dumps(result))
        (dest / "analysis.json").write_text(json.dumps(analyze(root / str(i), dest)))
