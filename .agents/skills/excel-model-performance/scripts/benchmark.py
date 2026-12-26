"""Measure complete Excel-to-Act requests and preserve one untimed result file."""

import argparse
import hashlib
import inspect
import json
import os
import platform
import statistics
import subprocess
import sys
import time
from pathlib import Path


def _bundle_manifest_sha256(folder, model_source, model_sha):
    manifest = folder / "model_manifest.json"
    modular = manifest.is_file()
    if not modular:
        manifest = folder / "manifest.json"
    if not manifest.is_file():
        return None

    data = manifest.read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    if not modular:
        # The exploratory generator binds the manifest in its model entry point.
        binding = f'    if hashlib.sha256(data).hexdigest() != "{digest}":'.encode()
        if binding not in model_source.splitlines():
            return None

    metadata = json.loads(data)
    files = metadata.get("files", {})
    if modular:
        if files.get("model.py") != model_sha:
            return None
    elif metadata.get("scope") != "exploratory" or "input_layout.json" not in files:
        return None

    for name, expected in files.items():
        if hashlib.sha256((folder / name).read_bytes()).hexdigest() != expected:
            raise ValueError(f"Bundle asset changed: {name}")
    return digest


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("model_dir", type=Path)
    parser.add_argument("requests", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--mode", choices=["single", "batch", "compact"], required=True)
    parser.add_argument("--repeat", type=int)
    parser.add_argument("--workers", type=int, default=1)
    parser.add_argument("--cold", action="store_true", help="Measure one fresh process through output write")
    parser.add_argument("--_cold-child", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    finish = args.out / ".cold-finished"
    if args.repeat is None:
        args.repeat = 1 if args.cold else 6
    if args.repeat < 1 or args.workers < 1 or args.out.exists():
        parser.error("Choose positive counts and a new output directory")
    if args.mode == "single" and args.workers != 1:
        parser.error("Single calls run sequentially")
    if args.cold:
        if args.repeat != 1:
            parser.error("A cold process must run exactly one sample")
        first_arg = len(sys.orig_argv) - len(sys.argv) + 1
        command = [sys.executable, *sys.orig_argv[1:first_arg],
                   str(args.model_dir.resolve()), str(args.requests.resolve()), str(args.out.resolve()),
                   "--mode", args.mode, "--workers", str(args.workers), "--repeat", "1", "--_cold-child"]
        start = time.perf_counter()
        subprocess.run(command, check=True)
        elapsed = float(finish.read_text(encoding="ascii")) - start
        finish.unlink()
        (args.out / "cold_timing.json").write_text(
            json.dumps(dict(timer_scope="process_end_to_end", seconds=elapsed)), encoding="utf-8")
        return

    sys.path.insert(0, str(args.model_dir.resolve()))
    import model

    data = args.requests.read_bytes()
    requests = json.loads(data)
    if not isinstance(requests, list) or not requests or any(
        not isinstance(q, dict) or set(q) != {"case_id", "inputs", "external_data"}
        or not isinstance(q["case_id"], str) or not q["case_id"].strip() for q in requests
    ):
        parser.error("Supply a list of named, complete requests")
    ids = [r["case_id"] for r in requests]
    if len(set(ids)) != len(ids):
        parser.error("Duplicate case IDs")
    args.out.mkdir(parents=True)

    serial = args.mode == "single"
    detailed = args.mode != "compact"
    record_stats = not serial and "stats" in inspect.signature(model.run_batch).parameters
    times = []
    sample_stats = []
    for iteration in range(args.repeat):
        if serial:
            results, elapsed = [], 0.0
            for request in requests:
                inputs, external_data = request["inputs"], request["external_data"]
                start = time.perf_counter()
                row = model.run_model(inputs, external_data)
                elapsed += time.perf_counter() - start
                results.append(dict(case_id=request["case_id"], **row))
            stats = dict(worker_pids=[os.getpid()], workers_used=1, formula_reuses=0, request_reuses=0)
        else:
            stats = {} if record_stats else None
            options = {"stats": stats} if record_stats else {}
            start = time.perf_counter()
            results = model.run_batch(requests, include_cells=detailed, workers=args.workers, **options)
            elapsed = time.perf_counter() - start
        times.append(elapsed)
        sample_stats.append(stats)
        if ([r["case_id"] for r in results] != ids or any(r["status"] != "pass" for r in results)
                or requests != json.loads(data)):
            raise ValueError("Missing, reordered or modified cases")
        if detailed and any(not r["targets"] or len(r["cells"]) != r["formula_count"] for r in results):
            raise ValueError("Missing target or cell evidence")
        payload = json.dumps(results, allow_nan=False, separators=(",", ":"), sort_keys=True).encode()
        if iteration == 0:
            first = payload
        elif first != payload:
            raise ValueError("Repeated run changed results")
        print(args.mode, args.workers, iteration + 1, len(results), times[-1], flush=True)
        del results, payload

    model_source = (args.model_dir / "model.py").read_bytes()
    model_sha = hashlib.sha256(model_source).hexdigest()
    manifest_sha = _bundle_manifest_sha256(args.model_dir, model_source, model_sha)

    environment = dict(machine=platform.node(), os=platform.platform(), arch=platform.machine(),
                       processor=platform.processor(), cpus=os.cpu_count(),
                       python_implementation=platform.python_implementation(), executable=sys.executable,
                       python_flags=list(sys.flags))
    timing = dict(mode=args.mode, workers=args.workers,
                  timer_scope="serial_api_cumulative" if serial else "batch_api",
                  evidence_level="full" if detailed else "compact", environment=environment,
                  seconds=times, first_seconds=times[0], median=statistics.median(times),
                  cases=len(ids), python=platform.python_version(), inputs_sha256=hashlib.sha256(data).hexdigest(),
                  inputs_bytes=len(data), model_sha256=model_sha, model_manifest_sha256=manifest_sha,
                  results_sha256=hashlib.sha256(first).hexdigest(), results_bytes=len(first),
                  sample_stats=sample_stats)
    if record_stats:
        timing["stats"] = sample_stats[-1]
    if len(times) > 1:
        timing.update(warm_median=statistics.median(times[1:]), warm_range=[min(times[1:]), max(times[1:])])
    (args.out / "results.json").write_bytes(first)
    (args.out / "timing.json").write_text(json.dumps(timing, allow_nan=False), encoding="utf-8")
    if args._cold_child:
        finish.write_text(str(time.perf_counter()), encoding="ascii")


if __name__ == "__main__":
    main()
