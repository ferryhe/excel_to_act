"""Probe Step 4 standalone generation separately from the timed evaluator."""
import json
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

from .benchmark import matches, ROOT, sources


def standalone(path, targets, expected):
    from excel_parity_support import read_source, run_standalone, source_programs, standalone_plan

    targets = tuple(targets)
    approved = {k.casefold(): k for k in targets}
    if not approved or len(approved) != len(targets):
        return False
    _, trace = read_source(path, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    formulas = {c["address"].casefold() for c in trace["cells"]
                if c["role"] in {"calculated_formula", "calculated_array_formula"}}
    plan = standalone_plan(trace, raw)
    with TemporaryDirectory() as temp:
        directory = Path(temp)
        # run_standalone removes only this temporary copy before isolated replay.
        copy = directory / path.name
        shutil.copyfile(path, copy)
        result = run_standalone(copy, plan, trace, source_programs(trace), raw, targets, "base", directory)
        cells = {k.casefold(): v for k, v in result["cells"].items()}
        outputs = result["targets"]
        return (result["status"] == "pass" and result["formula_count"] == len(formulas)
                and cells.keys() == formulas and approved.keys() <= formulas and outputs.keys() == set(targets)
                and all(k in expected and matches(expected[k], cells[key]) and matches(expected[k], outputs[k])
                        for key, k in approved.items()))


if __name__ == "__main__":
    sys.path.insert(0, str(ROOT.parents[2] / "tests"))
    for i, row in enumerate(sources(), 1):
        work = Path(sys.argv[1]) / str(i)
        if i == 21:
            continue
        targets = json.loads((work / "targets.json").read_bytes())
        expected = json.loads((work / "base.json").read_bytes())["cells"]
        path = work / "input" / row["publication"]["title"]
        try:
            passed = standalone(path, targets, expected)
        except Exception as exc:
            print(i, type(exc).__name__, str(exc)[:130], flush=True)
            passed = False
        print(i, passed, flush=True)
        (work / "standalone.json").write_text(json.dumps(passed))
