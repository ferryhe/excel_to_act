"""One cold or retained Python caller. Use measure90.py to supervise it."""

import argparse
import mmap
import os
from pathlib import Path
import struct
import time

import psutil

from results90 import atomic_json, check_work, reconcile_rows, sample_file, save_rows
from workload90 import CHUNK_SIZE, chunks, load_requests
from measure88 import affinity_snapshot
from replay88 import use_model, python_batch


PROGRESS = struct.Struct("=3q2d")


def python_engine(bundle, workers):
    os.environ["ISSUE90_MODEL_BUNDLE"] = str(bundle)
    model = use_model(bundle)
    process = psutil.Process()
    return lambda part, start: python_batch(model, part, workers, process, start)


def run(args):
    start = time.perf_counter()
    requests = load_requests(args.prepared, args.policies)
    input_seconds = time.perf_counter() - start
    start = time.perf_counter()
    if args.mode.startswith("python-"):
        execute = python_engine(args.prepared / "generated/bundle", args.workers)
        details = {}
        finish = None
    else:
        from accelerated90 import engine

        execute, details, finish = engine(args, requests)
    init_seconds = time.perf_counter() - start
    expected_affinity = list(map(int, args.affinity.split(",")))
    affinity_snapshot([os.getpid()], expected_affinity)
    telemetry_start = time.perf_counter()
    with (args.output / "progress.bin").open("r+b") as marker:
        with mmap.mmap(marker.fileno(), PROGRESS.size) as progress:
            setup_seconds = time.perf_counter() - telemetry_start
            for index in range(args.calls):
                rows = []
                metadata = []
                count = len(requests)
                start = time.perf_counter()
                PROGRESS.pack_into(progress, 0, os.getpid(), index, 0, start, start)
                progress_seconds = time.perf_counter() - start
                for part in chunks(requests):
                    t = time.perf_counter()
                    part_rows, work = execute(part, t)
                    end = time.perf_counter()
                    work["api_seconds"] = end - t
                    metadata.append(work)
                    rows.extend(part_rows)
                    probe_start = time.perf_counter()
                    PROGRESS.pack_into(progress, 0, os.getpid(), index, len(rows), start, end)
                    progress_seconds += time.perf_counter() - probe_start
                end = time.perf_counter()
                probe = time.perf_counter()
                peak_probe = psutil.Process().memory_info().rss
                peak_probe_window = [probe, time.perf_counter()]
                if finish is not None:
                    finish(metadata)
                evaluators = set()
                for part_index, work in enumerate(metadata):
                    check_work(args.mode, args.workers, index,
                               min(CHUNK_SIZE, count - part_index * CHUNK_SIZE), args.sha, work)
                    evaluators.update(work["worker_pids"])
                observed = affinity_snapshot(evaluators, expected_affinity)
                comparison = reconcile_rows(rows, count, args.oracle)
                save_rows(sample_file(args.output, index, "jsonl.gz"), rows)
                record = {"sample": index, "pid": os.getpid(), "affinity": observed,
                          "mode": args.mode, "workers": args.workers, "count": count,
                          "policies": args.policies, "workload_sha256": args.sha,
                          "api_seconds": end - start - progress_seconds, "api_window": [start, end],
                          "progress_observation_seconds": progress_seconds,
                          "progress_setup_seconds": setup_seconds if index == 0 else 0,
                          "input_load_seconds": input_seconds if index == 0 else None,
                          "backend_setup_seconds": init_seconds if index == 0 else None,
                          "backend_setup": details if index == 0 else None,
                          "comparison": comparison, "work_chunks": metadata,
                          "after_api_caller_working_set": {"bytes": peak_probe, "window": peak_probe_window}}
                atomic_json(sample_file(args.output, index, "json"), record)
                if comparison["differences"]:
                    raise ValueError(f"Results differ from the generated Python oracle: {comparison}")
                del rows, part_rows, metadata


if __name__ == "__mp_main__" and "ISSUE90_MODEL_BUNDLE" in os.environ:
    use_model(Path(os.environ["ISSUE90_MODEL_BUNDLE"]))
elif __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("prepared", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("policies", type=int)
    parser.add_argument("mode")
    parser.add_argument("workers", type=int)
    parser.add_argument("calls", type=int)
    parser.add_argument("affinity")
    parser.add_argument("sha")
    parser.add_argument("--oracle", type=Path)
    args = parser.parse_args()
    if args.policies < 1 or args.calls < 1 or args.workers < 1:
        parser.error("policies, calls and workers must be positive")
    run(args)
