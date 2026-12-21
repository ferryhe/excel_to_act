"""Measure complete Excel-to-Act requests and preserve one untimed result file."""

import argparse
import hashlib
import inspect
import json
import platform
import statistics
import sys
import time
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("model_dir", type=Path)
    parser.add_argument("requests", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("--mode", choices=["single", "batch", "compact"], required=True)
    parser.add_argument("--repeat", type=int, default=4)
    parser.add_argument("--workers", type=int, default=1)
    args = parser.parse_args()
    if args.repeat < 1 or args.workers < 1 or args.out.exists():
        parser.error("Choose positive counts and a new output directory")
    if args.mode == "single" and args.workers != 1:
        parser.error("Single calls run sequentially")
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

    options = {}
    if args.mode != "single" and "stats" in inspect.signature(model.run_batch).parameters:
        options["stats"] = {}

    def run():
        if args.mode == "single":
            return [dict(case_id=q["case_id"], **model.run_model(q["inputs"], q["external_data"]))
                    for q in requests]
        return model.run_batch(requests, include_cells=args.mode == "batch", workers=args.workers, **options)

    times = []
    for iteration in range(args.repeat):
        start = time.perf_counter()
        results = run()
        times.append(time.perf_counter() - start)
        if ([r["case_id"] for r in results] != ids or any(r["status"] != "pass" for r in results)
                or requests != json.loads(data)):
            raise ValueError("Missing, reordered or modified cases")
        if iteration == 0:
            first = results
        elif first != results:
            raise ValueError("Repeated run changed results")
        print(args.mode, args.workers, iteration + 1, len(results), times[-1], flush=True)
        del results

    timing = dict(mode=args.mode, workers=args.workers, seconds=times, median=statistics.median(times),
                  cases=len(ids), python=platform.python_version(), inputs_sha256=hashlib.sha256(data).hexdigest(),
                  model_sha256=hashlib.sha256((args.model_dir/"model.py").read_bytes()).hexdigest())
    if options:
        timing["stats"] = options["stats"]
    if len(times) > 1:
        timing.update(first_seconds=times[0], warm_median=statistics.median(times[1:]),
                      warm_range=[min(times[1:]), max(times[1:])])
    for name, obj in (("results.json", first), ("timing.json", timing)):
        (args.out/name).write_text(json.dumps(obj, allow_nan=False, separators=(",", ":")), encoding="utf-8")


if __name__ == "__main__":
    main()
