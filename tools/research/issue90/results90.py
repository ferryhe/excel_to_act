"""Complete result reconciliation and acceptance checks for an Issue #90 sample."""

import gzip
import json
from pathlib import Path

from workload90 import CHUNK_SIZE, case_id
from design import canonical
from reconcile import NAMES, compare, require_record


def atomic_json(path, value):
    staging = path.with_suffix(".pending")
    staging.write_bytes(canonical(value) + b'\n')
    staging.replace(path)


def read_rows(path):
    with gzip.open(path, "rt", encoding="utf-8") as source:
        for line in source:
            yield json.loads(line)


def reconcile_rows(rows, count, oracle):
    if len(rows) != count:
        raise ValueError("Whole batch did not return every result")
    reference = iter(rows) if oracle is None else read_rows(oracle)
    totals = {"cases": count, "targets": 0, "differences": 0, "first_difference": None,
              "max_absolute": 0.0, "max_relative": 0.0, "oracle_created": oracle is None}
    for start in range(0, count, CHUNK_SIZE):
        part = rows[start:start + CHUNK_SIZE]
        expected = [next(reference) for _ in part]
        report = compare(part, expected, [case_id(i) for i in range(start, start + len(part))])
        for field in ("targets", "differences"):
            totals[field] += report[field]
        for field in ("max_absolute", "max_relative"):
            totals[field] = max(totals[field], report[field])
        if totals["first_difference"] is None:
            totals["first_difference"] = report["first_difference"]
    if next(reference, None) is not None or totals["targets"] != count * len(NAMES):
        raise ValueError("Reference had incorrect result coverage")
    return totals


def save_rows(path, rows):
    staging = path.with_suffix(".pending")
    with gzip.open(staging, "wt", encoding="utf-8", compresslevel=1) as output:
        for row in rows:
            print(json.dumps(row, allow_nan=False, separators=(",", ":")), file=output)
    staging.replace(path)


def check_work(mode, workers, index, count, sha, work):
    backend = "python" if mode.startswith("python-") else "cuda" if mode == "cuda" else "rust"
    check = {"backend": backend, "sample": index, "workload_sha256": sha,
             "api_seconds": work["api_seconds"], "fallback": False, "work": work}
    require_record(check, {"python": f"python-{'1' if workers == 1 else 'n'}",
                           "cuda": "cuda", "rust": f"rust-{'1' if workers == 1 else 'n'}"}[backend],
                   index, count, workers, sha)


def sample_file(directory, sample, suffix):
    return Path(directory) / f"sample-{sample}.{suffix}"
