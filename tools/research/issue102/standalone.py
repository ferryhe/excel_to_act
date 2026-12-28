"""Prepare and recheck Issue #93's existing standalone bundle with the source removed."""
import argparse
import json
from pathlib import Path
import shutil
import sys
from time import perf_counter


def run(folder, repetitions):
    # Invoked under -I -S once the build and workbook have been separated.
    assert sys.flags.isolated and sys.flags.no_site
    assert not (folder / "input.xlsx").exists()
    from importlib.util import find_spec
    assert all(find_spec(module) is None for module in ("formualizer", "excel_to_act", "openpyxl"))
    sys.path.insert(0, str(folder / "isolated"))
    from model import run_model

    vectors = json.loads((folder / "requests.json").read_bytes())
    outputs = []
    for _ in range(repetitions):
        for scenario, request in vectors.items():
            start = perf_counter()
            result = run_model(request, {})
            elapsed = perf_counter() - start
            assert result["status"] == "pass"
            outputs.append({"scenario": scenario, "complete_call_seconds": elapsed,
                            "cells": result["cells"], "values": result["targets"]})
    print(json.dumps({"scenarios": outputs}))


def prepare(folder, source, generated=None):
    from tools.research.issue93.fixture import CASES, INPUTS, TARGETS
    from tools.research.issue93.project import build
    from compare_reads import position

    folder.mkdir(parents=True, exist_ok=True)
    private_copy = folder / "input.xlsx"
    shutil.copyfile(source, private_copy)
    bundle = build(private_copy, folder / "build") if generated is None else generated
    shutil.copytree(bundle, folder / "isolated")
    requests = {scenario: {name: {"values": value, "axes": []}
                           for name, value in zip(INPUTS, values, strict=True)}
                for scenario, values in CASES.items()}
    (folder / "requests.json").write_text(json.dumps(requests), encoding="utf-8")
    # Retain a public calculation fixture in another directory; remove the bundle's bound source.
    matched = folder.parent / "issue93"
    matched.mkdir(exist_ok=True)
    shutil.copyfile(private_copy, matched / "input.xlsx")
    from hashlib import sha256

    spec = {"workbook_sha256": sha256(private_copy.read_bytes()).hexdigest(), "external_overrides": [],
            "targets": [{"id": name, "address": address, **position(address), "formula": formula}
                        for name, (address, formula, *_) in TARGETS.items()],
            "scenarios": [{"id": scenario, "edits": [
                {**position(INPUTS[name][0]), "value": value["values"]}
                for name, value in request.items()]}
                for scenario, request in requests.items()]}
    (matched / "spec.json").write_text(json.dumps(spec), encoding="utf-8")
    private_copy.unlink()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    parser.add_argument("--prepare", type=Path)
    parser.add_argument("--generated", type=Path)
    parser.add_argument("--repeat", type=int, default=1)
    args = parser.parse_args()
    if args.prepare:
        prepare(args.folder, args.prepare, args.generated)
    else:
        run(args.folder, args.repeat)
