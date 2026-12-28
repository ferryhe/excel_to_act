"""Probe Step 4 standalone generation separately from the timed evaluator."""
import json
from pathlib import Path
import shutil
import sys
from tempfile import TemporaryDirectory

from .benchmark import matches, ROOT, sources


def standalone(path, targets, expected):
    from excel_parity_support import build_plan, read_source, run_standalone, source_programs

    _, trace = read_source(path, targets)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    outputs = {f"y{i}": addr for i, addr in enumerate(targets)}
    plan, _ = build_plan(trace, {f"x{i}": k for i, k in enumerate(raw)}, outputs)
    with TemporaryDirectory() as temp:
        directory = Path(temp)
        # run_standalone removes only this temporary copy before isolated replay.
        copy = directory / path.name
        shutil.copyfile(path, copy)
        result = run_standalone(copy, plan, trace, source_programs(trace), raw, targets, "base", directory)
        cells = {k.upper(): v for k, v in result["cells"].items()}
        return (result["status"] == "pass" and result["formula_count"] == len(targets)
                and all(matches(expected[k], cells[k.upper()]) for k in targets))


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
