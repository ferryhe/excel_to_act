"""Prepare private B selector workloads and independently sourced reference shards."""

import argparse
from hashlib import sha256
from itertools import chain, zip_longest
from pathlib import Path
import subprocess
from time import perf_counter

from openpyxl import load_workbook

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from excel_to_act.steps.step4.selector_model import _bind, write_selector_model
from tools.research.issue153.fixtures import BASELINE, B_COLUMNS, B_INPUT, B_TARGETS, VERSION, _artifact
from tools.research.issue153.measure import SHARD
from tools.research.issue153.protocol import Difference, file_sha, json_line, read_rows, select_policies
from tools.research.issue94.assets import external

HISTORICAL_HEADERS = ("保单编号", "情景序号", *(f"第 {n} 年净额" for n in range(1, 21)),
                      "保费现值", "赔款现值", "费用现值", "佣金现值", "净现值")


def _descriptor(path):
    return {"path": str(path.resolve()), "sha256": file_sha(path)}


def _export(folder, source, bounds, rustc):
    start = perf_counter()
    args = (B_INPUT, list(B_TARGETS), 1, bounds)
    plan = folder / "ordered-plan.json"
    plan.write_bytes(json_line(_bind(source, *args)))
    write_selector_model(source, folder / "selector.py", *args)
    write_selector_hybrid(source, folder / "hybrid", *args)
    builds = {"export_seconds": perf_counter() - start,
              "entrypoints": ["selector_model.write_selector_model", "selector_hybrid.write_selector_hybrid"]}
    adapters = {
        "selector_python": _artifact(folder, "selector.py", [folder / "selector.py"]),
        "selector_hybrid": _artifact(folder, "hybrid/batch.py", (folder / "hybrid").iterdir()),
    }
    if rustc:
        start = perf_counter()
        rust_source, binary = folder / "selector.rs", folder / "selector.exe"
        write_selector_model(source, rust_source, *args)
        builds["rust_export_seconds"] = perf_counter() - start
        command = [rustc, "--edition=2021", "-O", str(rust_source), "-o", str(binary)]
        start = perf_counter()
        result = subprocess.run(command, capture_output=True, timeout=120)
        (folder / "rust-compile.log").write_bytes(result.stdout + result.stderr)
        result.check_returncode()
        builds["rust_compile_seconds"] = perf_counter() - start
        builds["rust_compile_command"] = command
        builds["rust_version"] = subprocess.check_output([rustc, "--version"], text=True).strip()
        receipt = binary.with_suffix(".build.json")
        receipt.write_bytes(json_line({"plan_sha256": file_sha(plan), "source_sha256": file_sha(rust_source),
                                       "binary_sha256": file_sha(binary)}))
        adapters["selector_rust"] = _artifact(folder, binary.name, (rust_source, binary, receipt))
    for name, adapter in adapters.items():
        adapter.update(adapter=name, columns=list(B_COLUMNS), targets=list(B_TARGETS))
    return plan, builds, adapters


def _reference_array(path, policies, scenarios):
    import numpy as np

    data = np.load(path, mmap_mode="r", allow_pickle=False)
    if (data.shape not in {(scenarios, policies, 25), (policies * scenarios, 25)}
            or data.dtype.kind not in "fi" or not data.flags.c_contiguous):
        raise ValueError(f"Independent array must be row-major and cover {policies} × {scenarios} × 25")
    return data.reshape(policies * scenarios, 25)


def _freeze_rows(folder, policies, scenarios, order, array, reference_rows):
    requests = folder / "requests.jsonl"
    ref_dir = folder / "reference"
    ref_dir.mkdir()
    shard = []
    parts, count = [], 0
    missing = object()

    def flush(position):
        path = ref_dir / f"{len(parts) + 1:05d}.jsonl"
        ref_sha = sha256()
        with path.open("xb") as target:
            for row in shard:
                encoded = json_line(row)
                ref_sha.update(encoded)
                target.write(encoded)
        parts.append({"path": path.relative_to(folder).as_posix(), "sha256": ref_sha.hexdigest(),
                      "first_position": position - len(shard) + 1, "rows": len(shard)})
        shard.clear()

    pairs = ((selector, None) for selector in order) if array is not None else zip_longest(
        order, reference_rows, fillvalue=missing)
    with requests.open("xb") as ordered:
        for count, (selector, supplied) in enumerate(pairs, 1):
            if selector is missing or supplied is missing:
                raise Difference(count, "reference rows", "one row per selector", "different lengths")
            if type(selector) is not int or not 1 <= selector <= policies * scenarios:
                raise Difference(count, "selector", [1, policies * scenarios], selector)
            scenario, policy = divmod(selector - 1, policies)
            if array is not None:
                supplied = [policy + 1, scenario + 1, *array[selector - 1].tolist()]
            if not isinstance(supplied, list) or len(supplied) != 27 or supplied[:2] != [policy + 1, scenario + 1]:
                raise Difference(count, "reference identifiers and columns", [policy + 1, scenario + 1, 27],
                                 supplied[:2] + [len(supplied)] if isinstance(supplied, list) else supplied)
            ordered.write(json_line(selector))
            shard.append(supplied)
            if len(shard) == SHARD:
                flush(count)
    if not count:
        raise ValueError("No ordered requests")
    if shard:
        flush(count)
    return requests, parts, count


def prepare(source, output, policies, scenarios, origin, *, sample=None, order_files=(),
            reference_npy=None, reference_jsonl=(), rustc=None):
    if min(policies, scenarios) < 1 or sample is not None and not 1 <= sample <= policies:
        raise ValueError("Policy, scenario and sample sizes must be within the declared axes")
    if bool(reference_npy) == bool(reference_jsonl) or not origin.strip():
        raise ValueError("Provide exactly one independent reference form and its source")
    output = external(output)
    source = source.resolve()
    book = load_workbook(source, read_only=True, keep_links=False)
    try:
        headers = next(book["Results"].iter_rows(min_row=11, max_row=11, min_col=3, max_col=29,
                                                 values_only=True))
    finally:
        book.close()
    if headers not in (B_COLUMNS, HISTORICAL_HEADERS):
        raise Difference(0, "workbook output column names", list(B_COLUMNS), headers)
    output.mkdir()
    folder = output / "B"
    folder.mkdir()
    order = (chain.from_iterable(read_rows(path) for path in order_files) if order_files
             else select_policies(policies, scenarios, sample or policies))
    array = _reference_array(reference_npy, policies, scenarios) if reference_npy else None
    reference = chain.from_iterable(read_rows(path) for path in reference_jsonl)
    requests, shards, count = _freeze_rows(folder, policies, scenarios, order, array, reference)
    plan, stages, adapters = _export(folder, source, policies * scenarios, rustc)
    reference_sources = [_descriptor(path) for path in ([reference_npy] if reference_npy else reference_jsonl)]
    part_hash = sha256(json_line(shards)).hexdigest()
    manifest = {
        "version": VERSION, "starting_revision": BASELINE,
        "B": {
            "source": _descriptor(source), "plan": {"path": plan.name, "sha256": file_sha(plan)},
            "requests": {"path": requests.name, "sha256": file_sha(requests), "rows": count,
                         "sources": [_descriptor(path) for path in order_files]},
            "reference": {"parts": shards, "sha256": part_hash, "rows": count, "origin": origin,
                          "level": "independent_source_supplied", "sources": reference_sources},
            "contract": {"kind": "selector", "detail": "ordered_targets", "tolerance": 1e-6,
                         "columns": list(B_COLUMNS), "targets": list(B_TARGETS), "selector": B_INPUT,
                         "id_columns": 2, "policies": policies, "scenarios": scenarios},
            "build": stages, "adapters": adapters,
        },
    }
    (output / "manifest.json").write_bytes(json_line(manifest))
    return manifest


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--policies", type=int, required=True)
    parser.add_argument("--scenarios", type=int, required=True)
    parser.add_argument("--origin", required=True, help="Independent engine and pinned reference provenance")
    order = parser.add_mutually_exclusive_group()
    order.add_argument("--order", action="append", type=Path, default=[], dest="order_files")
    order.add_argument("--sample", type=int, help="Leading policy count in each scenario segment")
    kind = parser.add_mutually_exclusive_group(required=True)
    kind.add_argument("--reference-npy", type=Path, help="Full independent 25-metric array in source order")
    kind.add_argument("--reference-jsonl", type=Path, action="append", default=[],
                      help="Independent 27-column rows in request order; repeat for source shards")
    parser.add_argument("--rustc", help="Path or command for the optional existing Rust compiler")
    prepare(**vars(parser.parse_args()))
