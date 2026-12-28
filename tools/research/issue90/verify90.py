"""Check both research Rust interfaces against the original executable and native Excel."""

import argparse
import importlib
import json
from pathlib import Path
import subprocess
import sys
import time
from types import SimpleNamespace

import psutil

from accelerated90 import engine
from results90 import atomic_json
from workload90 import HERE
from design import digest
from measure88 import native_oracle, read, request_list
from reconcile import compare, positive, require_record


def verified(rows, reference, requests):
    result = compare(rows, reference, [request["case_id"] for request in requests])
    if result["differences"]:
        raise ValueError(f"Original workload reconciliation failed: {result}")
    return result


def gate(prepared, legacy, output):
    old = read(legacy / "rust-build.json")
    binary = legacy / old["binary"]
    if binary.parent.name != "release" or digest(binary) != old["binary_sha256"]:
        raise ValueError("Original executable differs from its #88 release build")
    build = read(prepared / "binaries/rust-build.json")
    for name, sha in build["artifacts"].items():
        if digest(prepared / "binaries" / name) != sha:
            raise ValueError("Optional Rust artifact differs from the release build receipt")
    marker = "use serde_json::{json, Value as JsonValue};"
    original_source = (legacy / "rust/src/main.rs").read_text(encoding="utf-8")
    if original_source.count(marker) != 1:
        raise ValueError("Cannot locate the original Rust evaluator")
    from hashlib import sha256

    if build["issue88_evaluator_sha256"] != sha256(original_source.split(marker)[0].encode()).hexdigest():
        raise ValueError("Prepared accelerator evaluator differs from the original #88 executable source")

    sys.path.insert(0, str(prepared / "binaries"))
    native_module = importlib.import_module("_issue90_rust")
    if not native_module.release:
        raise ValueError("Regression requires the actual release PyO3 extension")
    report = {"original": old, "optional_rust": build, "samples": {}}
    small, large = (request_list(prepared, size) for size in ("small", "large"))
    native = native_oracle(prepared, small, read(prepared / "native/provenance.json"))
    cores = psutil.Process().cpu_affinity()
    for workers in (1, 2):
        evaluator = native_module.Batch(workers)
        rows, work = evaluator.run_batch(small)
        report["samples"][f"pyo3-{workers}/excel"] = {"comparison": verified(rows, native, small), "work": work}
        sha = digest(prepared / "large.json")
        previous = json.loads(subprocess.run([str(binary), str(prepared / "large.json"), str(workers), sha],
                                            cwd=HERE, capture_output=True, check=True).stdout)
        require_record(previous, "rust-1" if workers == 1 else "rust-n", 0, len(large), workers, sha)
        py_rows, py_work = evaluator.run_batch(large)
        report["samples"][f"pyo3-{workers}/original"] = {
            "comparison": verified(py_rows, previous["rows"], large), "work": py_work,
            "original_work": previous["work"],
        }
        mode = f"subprocess-{workers}"
        args = SimpleNamespace(mode=mode, prepared=prepared, workers=workers, affinity=",".join(map(str, cores)))
        execute, preload, finish = engine(args, large)
        # An uneven split proves that each run command advances and merges the preloaded case stream.
        metadata = []
        actual = []
        for part in (large[:199], large[199:]):
            started = time.perf_counter()
            values, stats = execute(part, started)
            stats["api_seconds"] = time.perf_counter() - started
            metadata.append(stats)
            actual.extend(values)
        finish(metadata)
        for index, item in enumerate(metadata):
            count = (199, 201)[index]
            require_record({"backend": "rust", "sample": index, "workload_sha256": sha,
                            "api_seconds": item["api_seconds"], "fallback": False, "work": item},
                           "rust-1" if workers == 1 else "rust-n", index, count, workers, sha)
            chunk_fields = ("bind_seconds", "compute_seconds", "result_pack_seconds")
            if (any(not positive(worker[key]) for worker in item["chunks"] for key in chunk_fields)
                    or sum(worker["cases"] for worker in item["chunks"]) != count
                    or any(not positive(item[key]) for key in ("result_encode_seconds", "result_wire_seconds"))):
                raise ValueError("Missing per-worker bind/evaluate/pack or result transport evidence")
        if ({chunk["worker"] for chunk in metadata[0]["chunks"]}
                != {chunk["worker"] for chunk in metadata[1]["chunks"]}):
            raise ValueError("Legacy subprocess did not retain its workers")
        report["samples"][f"{mode}/original"] = {"comparison": verified(actual, previous["rows"], large),
                                                  "work": metadata, "preload": preload}
    cuda, setup, _ = engine(SimpleNamespace(mode="cuda"), small)
    rows, work = cuda(small, time.perf_counter())
    report["samples"]["cuda/excel"] = {"comparison": verified(rows, native, small), "work": work, "setup": setup}
    atomic_json(output, report)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("prepared", type=Path)
    parser.add_argument("legacy", type=Path, help="a prepared and built original #88 evidence directory")
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    gate(args.prepared.resolve(), args.legacy.resolve(), args.output.resolve())
