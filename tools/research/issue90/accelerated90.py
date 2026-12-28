"""Optional accelerator adapters. This module is only imported by accelerator callers."""

import atexit
import importlib
import json
import os
from pathlib import Path
import subprocess
import sys
import time

from workload90 import HERE
from design import PERIODS, PROJECTION, RATES, SCALARS, TARGETS
from measure88 import affinity_snapshot


def engine(args, requests):
    if args.mode == "cuda":
        from gpu_batch import CudaBatch

        gpu = CudaBatch("cuda:0")

        def execute(part, api_start):
            rows, stats = gpu.run(part, api_start)
            count = len(rows)
            return rows, {"cases": count, "periods": count * PERIODS, "partitions": [count],
                          "formula_values": count * (len(PROJECTION) * PERIODS + len(TARGETS)),
                          "request_reuses": 0, "formula_reuses": 0, "worker_pids": [os.getpid()],
                          "workers_used": 1, "gpu": stats}

        return execute, {"torch_import_seconds": gpu.import_seconds,
                         "cuda_init_seconds": gpu.device_init_seconds}, None

    binaries = args.prepared / "binaries"
    if args.mode.startswith("pyo3-"):
        sys.path.insert(0, str(binaries))
        t = time.perf_counter()
        module = importlib.import_module("_issue90_rust")
        import_seconds = time.perf_counter() - t
        if not module.release or Path(module.__file__).resolve().parent != binaries.resolve():
            raise RuntimeError("Expected the locally generated release PyO3 extension")
        t = time.perf_counter()
        evaluator = module.Batch(args.workers)
        worker_setup_seconds = time.perf_counter() - t

        def execute(part, _):
            return evaluator.run_batch(part)

        return execute, {"extension_import_seconds": import_seconds, "worker_setup_seconds": worker_setup_seconds,
                         "module": Path(module.__file__).name, "pid": os.getpid(), "release": module.release}, None

    if args.mode.startswith("subprocess-"):
        transport = LegacyTransport(binaries, requests, args.workers, args.affinity)
        return transport.execute, transport.preload, transport.finish

    raise ValueError(f"Unknown experiment path {args.mode}")


def compact_preload(requests):
    table = []
    index = {}
    rows = []
    for request in requests:
        inputs = request["inputs"]
        vectors = tuple(inputs[name]["values"] for name in RATES)
        key = tuple(map(id, vectors))
        if key not in index:
            index[key] = len(table)
            table.append(vectors)
        values = [inputs[name]["values"] for name in SCALARS]
        rows.append((request["case_id"], values, index[key]))
    return {"rates": table, "requests": rows}


class LegacyTransport:
    """A retained Rust process with JSON preload, chunk commands and JSON result rows."""

    def __init__(self, binaries, requests, workers, affinity):
        from tempfile import TemporaryDirectory

        binary = binaries / ("issue90-subprocess.exe" if os.name == "nt" else "issue90-subprocess")
        t = time.perf_counter()
        payload = compact_preload(requests)
        transformed = time.perf_counter() - t
        t = time.perf_counter()
        encoded = json.dumps(payload, allow_nan=False, separators=(",", ":")).encode("utf-8")
        encoded_seconds = time.perf_counter() - t
        rate_count = len(payload["rates"])
        encoded_bytes = len(encoded)
        del payload
        t = time.perf_counter()
        self.preload_directory = TemporaryDirectory(dir=binaries.parent)
        preload_path = Path(self.preload_directory.name) / "preload.json"
        preload_path.write_bytes(encoded)
        del encoded
        write_seconds = time.perf_counter() - t
        started = time.perf_counter()
        self.process = subprocess.Popen([str(binary), str(preload_path), str(workers)],
                                        stdin=subprocess.PIPE, stdout=subprocess.PIPE, cwd=HERE,
                                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        atexit.register(self.close)
        launch_seconds = time.perf_counter() - started
        t = time.perf_counter()
        ready = json.loads(self.receive())
        read_seconds = time.perf_counter() - t
        if not ready["ready"] or ready["requests"] != len(requests) or ready["rates"] != rate_count:
            raise RuntimeError("Legacy Rust process did not preload the complete frozen workload")
        observed = affinity_snapshot([self.process.pid], list(map(int, affinity.split(","))))
        self.preload = {**ready, "process_start_seconds": launch_seconds, "preload_transform_seconds": transformed,
                        "preload_encode_seconds": encoded_seconds, "preload_write_seconds": write_seconds,
                        "ready_reply_seconds": read_seconds,
                        "preload_bytes": encoded_bytes, "affinity": observed,
                        "pid": self.process.pid}

    def send(self, command):
        self.process.stdin.write(command)
        self.process.stdin.flush()

    def receive(self):
        payload = self.process.stdout.readline()
        if not payload.endswith(b"\n"):
            raise RuntimeError("Legacy Rust subprocess did not return a complete JSON response")
        return payload

    def execute(self, part, _):
        t = time.perf_counter()
        self.send(f"run {len(part)}\n".encode("ascii"))
        dispatched = time.perf_counter()
        payload = self.receive()
        received = time.perf_counter()
        rows = json.loads(payload)["rows"]
        decoded = time.perf_counter()
        return rows, {"request_write_seconds": dispatched - t, "result_receive_seconds": received - dispatched,
                      "result_decode_seconds": decoded - received, "result_bytes": len(payload)}

    def finish(self, metadata):
        # Timing and calculation diagnostics are fetched only after the results are usable in Python.
        self.send(b"metrics\n")
        for local, remote in zip(metadata, json.loads(self.receive()), strict=True):
            local.update(remote)

    def close(self):
        try:
            self.process.stdin.close()
            self.process.stdout.close()
            self.process.wait()
        finally:
            self.preload_directory.cleanup()
