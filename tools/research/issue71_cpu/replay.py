"""Run one frozen synthetic sample in an isolated, standard-library-only process."""

import argparse
import hashlib
import json
import os
from pathlib import Path
import sys
import time

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from design import PERIODS, PRESET_REQUESTS, VERSION, WORKERS, digest  # noqa: E402 - isolated Python omits script directory
from period_batch import run_experiment  # noqa: E402


MODES = ("serial", "batch", "period")


def requests(root, sample, freeze):
    path = root / f"{sample}.json"
    data = json.loads(path.read_bytes())
    if data.get("version") != VERSION or freeze.get("version") != VERSION:
        raise ValueError("Research request version differs")
    if digest(path) != freeze["inputs"][path.name] or freeze["inputs"][path.name] != PRESET_REQUESTS[sample]:
        raise ValueError("Request batch differs from the frozen synthetic requests")
    return data["requests"]


def run(mode, inputs, workers, stats):
    import model

    if mode == "serial":
        rows = []
        seconds = 0.0
        for request in inputs:
            case_id, raw, external = request["case_id"], request["inputs"], request["external_data"]
            start = time.perf_counter()
            row = model.run_model(raw, external)
            seconds += time.perf_counter() - start
            rows.append({"case_id": case_id, **row})
        stats.update(worker_pids=[], workers_used=0, evaluator_pid=os.getpid(),
                     baseline_cases=len(inputs), fallback_reasons={})
        return rows, seconds
    start = time.perf_counter()
    if mode == "batch":
        rows = model.run_batch(inputs, include_cells=True, workers=workers, stats=stats)
    else:
        rows = run_experiment(inputs, workers=workers, stats=stats)
    seconds = time.perf_counter() - start
    if mode == "batch":
        executed = len(inputs) - stats["request_reuses"]
        count = min(workers, executed, 61)
        stats.update(baseline_cases=executed, fallback_reasons={},
                     partitions=[(i + 1) * executed // count - i * executed // count for i in range(count)])
    return rows, seconds


def _write_result(rows, inputs, destination=None):
    from contextlib import nullcontext

    complete = hashlib.sha256()
    size = 0
    with (destination.open("xb") if destination else nullcontext()) as stream:
        for request, row in zip(inputs, rows, strict=True):
            if (row["case_id"] != request["case_id"] or row["status"] != "pass"
                    or not row["targets"] or len(row["cells"]) != row["formula_count"]):
                raise ValueError(f"Incomplete or reordered case {request['case_id']}")
            payload = json.dumps(row, allow_nan=False, separators=(",", ":")).encode() + b"\n"
            complete.update(payload)
            size += len(payload)
            if stream is not None:
                stream.write(payload)
    return complete.hexdigest(), size


def replay(root, sample, mode, out, repetitions, workers):
    freeze = json.loads((root / "freeze.json").read_bytes())
    bundle = root / "generated/bundle"
    if (digest(bundle / "model_manifest.json") != freeze["assets"]["generated/bundle/model_manifest.json"]
            or digest(Path(sys.executable)) != freeze["python"]["sha256"]):
        raise ValueError("Replay model or Python executable differs from the frozen experiment")
    sys.path.insert(0, str(bundle))
    import model

    if Path(model.__file__).resolve().parent != bundle.resolve():
        raise ValueError("Replay imported a different sandbox model")
    inputs = requests(root, sample, freeze)
    for index in range(repetitions):
        stats = {}
        start = time.perf_counter()
        rows, seconds = run(mode, inputs, workers, stats)
        stop = time.perf_counter()
        result = _write_result(rows, inputs, out / "full.jsonl" if index == 0 else None)
        del rows  # Never retain the preceding full detail while timing the next result.
        if index == 0:
            first_result = result
        elif result != first_result:
            raise ValueError(f"Repeated {mode} result changed after sample {index}")
        record = {"sample": index, "seconds": seconds, "api_window": [start, stop], "mode": mode,
                  "timer_scope": "serial_api_cumulative" if mode == "serial" else "batch_api",
                  "workers": 0 if mode == "serial" else workers, "detail": "full",
                  "result_sha256": result[0], "result_bytes": result[1], "stats": stats,
                  "case_count": len(inputs), "periods": PERIODS, "main_pid": os.getpid()}
        with (out / "api.jsonl").open("a", encoding="utf-8") as stream:
            stream.write(json.dumps(record, allow_nan=False) + "\n")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("root", type=Path)
    parser.add_argument("sample", choices=["small", "large"])
    parser.add_argument("mode", choices=MODES)
    parser.add_argument("out", type=Path)
    parser.add_argument("--repetitions", type=int, default=1)
    parser.add_argument("--workers", type=int, default=WORKERS)
    args = parser.parse_args()
    if not (sys.flags.isolated and sys.flags.dont_write_bytecode and sys.flags.no_site):
        parser.error("Use python -I -B -S")
    if args.repetitions < 1:
        parser.error("At least one repetition is required")
    if args.sample == "large" and args.workers != WORKERS:
        parser.error("The large sample requires four requested batch workers")
    replay(args.root.resolve(), args.sample, args.mode, args.out.resolve(), args.repetitions, args.workers)
