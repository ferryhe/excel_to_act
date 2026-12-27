"""Freeze inputs and sample isolated child-process working sets from the host."""

import argparse
import json
import os
from pathlib import Path
import platform
import statistics
import subprocess
import sys
from threading import Event, Thread
import time

from design import (
    PERIODS, SAMPLE_SECONDS, THRESHOLDS, TOLERANCE, VERSION, WARM_CALLS, WORKERS, canonical, digest,
)
from replay import MODES


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
ISOLATED_FLAGS = ["-I", "-B", "-S"]


def freeze(root):
    import psutil

    fixed = ["term-life-issue71.xlsx", "design.json", "trace.json", "profile.json",
             "research-interface.json", "experiment-axes.json"]
    paths = [root / name for name in fixed]
    paths += sorted((root / "generated/bundle").iterdir())
    paths += sorted((root / "native").glob("*.json"))
    document = {
        "version": VERSION, "frozen_utc": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()),
        "source_head": subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True).strip(),
        "fixture_sha256": digest(ROOT / "tests/fixtures/excel_parity/term_life.xlsx"),
        "assets": {str(path.relative_to(root).as_posix()): digest(path) for path in paths},
        "inputs": {f"{sample}.json": digest(root / f"{sample}.json") for sample in ("small", "large")},
        "harness": {path.name: digest(path) for path in sorted(HERE.glob("*.py"))},
        "python": {"executable": sys.executable, "version": sys.version,
                   "sha256": digest(Path(sys.executable)), "flags": ISOLATED_FLAGS},
        "host": {"system": platform.platform(), "architecture": platform.machine(),
                 "processor": os.environ.get("PROCESSOR_IDENTIFIER") or platform.processor(),
                 "logical_cpus": psutil.cpu_count(), "physical_cpus": psutil.cpu_count(logical=False),
                 "ram_bytes": psutil.virtual_memory().total},
        "config": {"workers": WORKERS, "warm_calls": WARM_CALLS, "periods": PERIODS, "cases": 400,
                   "partitions": [100] * WORKERS, "detail": "full", "tolerance": TOLERANCE,
                   "sample_seconds": SAMPLE_SECONDS, "host_psutil_version": psutil.__version__,
                   "memory": "sum of root and current descendants' working sets at one sample time",
                   "cold": "Popen start through exit, including import, validation, full write and pool exit",
                   "shared_pages": "working sets can count shared physical pages more than once",
                   **THRESHOLDS},
    }
    with (root / "freeze.json").open("xb") as stream:
        stream.write(canonical(document))
    return document


def verify_freeze(root):
    import psutil

    document = json.loads((root / "freeze.json").read_bytes())
    for key, folder in (("assets", root), ("inputs", root), ("harness", HERE)):
        for name, sha in document[key].items():
            if digest(folder / name) != sha:
                raise ValueError(f"Frozen {key} file changed: {name}")
    if ({path.name for path in HERE.glob("*.py")} != set(document["harness"])
            or sys.executable != document["python"]["executable"]
            or digest(Path(sys.executable)) != document["python"]["sha256"]
            or sys.version != document["python"]["version"]
            or platform.platform() != document["host"]["system"]
            or psutil.__version__ != document["config"]["host_psutil_version"]
            or document["version"] != VERSION):
        raise ValueError("Frozen experiment environment or harness changed")
    return document


def _sample(pid, stop, samples, failures):
    import psutil

    while not stop.is_set():
        start = time.perf_counter()
        try:
            root = psutil.Process(pid)
            processes = [root, *root.children(recursive=True)]
            row = {}
            for process in processes:
                try:
                    memory = process.memory_info()
                    row[process.pid] = memory.wset if sys.platform == "win32" else memory.rss
                except psutil.NoSuchProcess:
                    continue
            end = time.perf_counter()
            if pid in row:
                samples.append({"time": (start + end) / 2, "duration": end - start,
                                "working_sets": row, "total_bytes": sum(row.values())})
        except psutil.NoSuchProcess:
            return
        except (psutil.Error, OSError) as exc:
            failures.append(f"{type(exc).__name__}: {exc}")
            return
        stop.wait(max(0.0, SAMPLE_SECONDS - (time.perf_counter() - start)))


def run_process(root, sample, mode, path, count, *, cold=False):
    path.mkdir()
    command = [sys.executable, *ISOLATED_FLAGS, str(HERE / "replay.py"), str(root), sample, mode,
               str(path), "--repetitions", str(count), "--workers", str(WORKERS)]
    samples, failures = [], []
    stop = Event()
    with (path / "process.log").open("wb") as log:
        start = time.perf_counter()
        process = subprocess.Popen(command, cwd=root / "generated/bundle", stdout=log,
                                   stderr=subprocess.STDOUT)
        monitor = Thread(target=_sample, args=(process.pid, stop, samples, failures))
        monitor.start()
        try:
            rc = process.wait()
            end = time.perf_counter()
        finally:
            stop.set()
            monitor.join()
    with (path / "rss.jsonl").open("wb") as stream:
        for row in samples:
            stream.write(canonical(row) + b"\n")
    if rc:
        raise RuntimeError(f"{mode} exited {rc}. See {path / 'process.log'}")
    records = [json.loads(line) for line in (path / "api.jsonl").read_bytes().splitlines()]
    for record in records:
        left, right = record["api_window"]
        if cold:
            left, right = start, end
        in_window = [row for row in samples if left <= row["time"] <= right]
        required = {process.pid, *record["stats"]["worker_pids"]}
        seen = set().union(*(row["working_sets"] for row in in_window))
        # During computation a peak needs at least one complete measurement of all evaluators.
        complete_tree = any(row["working_sets"].keys() >= required for row in in_window)
        record.update(peak_working_set_bytes=max(row["total_bytes"] for row in in_window)
                      if complete_tree and not failures else None,
                      rss_samples=len(in_window), rss_missing_pids=sorted(required - seen),
                      rss_complete_tree_observed=complete_tree)
    intervals = [right["time"] - left["time"] for left, right in zip(samples, samples[1:])]
    report = {"command": command, "main_pid": process.pid, "samples": records,
              "process_end_to_end_seconds": end - start if cold else None,
              "cold_timer_scope": "process_end_to_end" if cold else None,
              "rss_window": "process_end_to_end" if cold else "api_window",
              "rss_interval_seconds": {"min": min(intervals), "median": statistics.median(intervals),
                                       "max": max(intervals)} if intervals else None,
              "rss_monitor_errors": failures}
    (path / "run.json").write_bytes(canonical(report))
    print(f"{sample} {mode} {'cold' if cold else 'API'}: {path}", flush=True)


def measure(root, sample, output):
    document = verify_freeze(root)
    if sample == "large" and (sys.platform != "win32" or sys.version_info[:3] != (3, 11, 9)
                              or "native/provenance.json" not in document["assets"]):
        raise RuntimeError("Official large measurement requires Windows, Python 3.11.9 and fresh Excel evidence")
    output.mkdir()
    for mode in MODES:
        run_process(root, sample, mode, output / f"{mode}-api", 1 if sample == "small" else 1 + WARM_CALLS)
        if sample == "large":
            run_process(root, sample, mode, output / f"{mode}-cold", 1, cold=True)
    verify_freeze(root)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    freeze_parser = sub.add_parser("freeze")
    freeze_parser.add_argument("root", type=Path)
    run_parser = sub.add_parser("run")
    run_parser.add_argument("root", type=Path)
    run_parser.add_argument("sample", choices=["small", "large"])
    run_parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.command == "freeze":
        freeze(args.root.resolve())
    else:
        measure(args.root.resolve(), args.sample, args.output.resolve())
