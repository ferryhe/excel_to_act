"""Measured child adapters for the existing generated public APIs."""

import argparse
from contextlib import ExitStack
import importlib
from itertools import islice
import os
from pathlib import Path
import sys
from time import perf_counter, perf_counter_ns

from tools.research.issue153.protocol import json_line, read_rows


class DriverTrace:
    """Observe completed CUDA calls at the driver boundary."""

    def __init__(self, driver, record):
        self.driver, self.record = driver, record

    def __getattr__(self, name):
        return getattr(self.driver, name)

    def cuLaunchKernel(self, *args, **kwargs):
        result = self.driver.cuLaunchKernel(*args, **kwargs)
        if not result[0].value:
            self.record["launch"] += 1
        return result

    def cuCtxSynchronize(self, *args, **kwargs):
        result = self.driver.cuCtxSynchronize(*args, **kwargs)
        if not result[0].value:
            self.record["sync"] += 1
        return result

    def cuMemcpyDtoH(self, *args):
        result = self.driver.cuMemcpyDtoH(*args)
        if not result[0].value:
            self.record["download"] += 1
            self.record["download_bytes"] += args[2]
        return result


def _driver_observation(module, trace):
    original = module._Device

    class ObservedDevice(original):
        def __init__(self):
            super().__init__()
            status, name = self.cu.cuDeviceGetName(100, self.device)
            if status.value:
                raise RuntimeError(f"Cannot identify the contributing CUDA device: {status}")
            trace["device_name"] = name.split(b"\0", 1)[0].decode()
            self.cu = DriverTrace(self.cu, trace)

        def execute(self, group, packed, stats):
            result = super().execute(group, packed, stats)
            trace["lanes"] += group["lanes"]
            return result

    module._Device = ObservedDevice


def _selector_rows(model, requests):
    for n in requests:
        targets = model.run_model({model.SELECTOR: n})["targets"]
        if tuple(targets) != tuple(model.TARGETS):
            raise ValueError(f"Selector {n} returned targets out of order: {tuple(targets)!r}")
        yield list(targets.values())


def child(entry, adapter, mode, requests, out, repeats, chunk):
    trace = dict.fromkeys(("launch", "sync", "download", "download_bytes", "lanes"), 0)
    trace["observer"] = "cuda.bindings.driver"
    load_start = perf_counter_ns()
    sys.path.insert(0, str(entry.parent))
    with ExitStack() as resources:
        generated = importlib.import_module(entry.stem)
        if Path(generated.__file__).resolve() != entry.resolve():
            raise ValueError("A different generated entry was imported")
        if adapter == "selector_hybrid":
            _driver_observation(generated, trace)
            runner = resources.enter_context(generated.SelectorModel())
        load_ns = perf_counter_ns() - load_start
        for iteration in range(1, repeats + 1):
            for key in ("launch", "sync", "download", "download_bytes", "lanes"):
                trace[key] = 0
            begin = perf_counter()
            phases = dict.fromkeys(("read_requests", "api", "json_encoding", "ordered_write"), 0)
            details, row_count, bytes_written = [], 0, 0
            pids = {os.getpid()}
            failure, failed_stats = None, None
            try:
                with (out / f"{iteration}.jsonl").open("xb") as stream:
                    pending = read_rows(requests)
                    while True:
                        tick = perf_counter_ns()
                        ordered = list(islice(pending, chunk))
                        phases["read_requests"] += perf_counter_ns() - tick
                        if not ordered:
                            break
                        stats = {}
                        tick = perf_counter_ns()
                        if adapter == "modular_serial":
                            rows = [{"case_id": row["case_id"], **generated.run_model(
                                row["inputs"], row["external_data"])} for row in ordered]
                            stats.update(request_reuses=0, formula_reuses=0)
                        elif adapter == "modular_batch":
                            rows = generated.run_batch(ordered, include_cells=True, workers=1, stats=stats)
                        elif adapter == "selector_python":
                            rows = list(_selector_rows(generated, ordered))
                        elif adapter == "selector_hybrid":
                            preceding = getattr(runner, "stats", None)
                            try:
                                rows = runner.run(ordered, mode)
                            except Exception:
                                observed = getattr(runner, "stats", None)
                                if observed is not preceding:
                                    failed_stats = observed
                                phases["api"] += perf_counter_ns() - tick
                                raise
                            stats = runner.stats
                        else:
                            raise ValueError(f"Unsupported generated adapter {adapter}")
                        phases["api"] += perf_counter_ns() - tick
                        pids.update(stats.get("worker_pids", ()))
                        for row in rows:
                            tick = perf_counter_ns()
                            payload = json_line(row)
                            phases["json_encoding"] += perf_counter_ns() - tick
                            tick = perf_counter_ns()
                            bytes_written += stream.write(payload)
                            phases["ordered_write"] += perf_counter_ns() - tick
                        row_count += len(rows)
                        details.append({**stats, "rows": len(rows)})
                        del rows
                    tick = perf_counter_ns()
                    stream.flush()
                    phases["ordered_write"] += perf_counter_ns() - tick
            except Exception as exc:
                failure = exc
            end = perf_counter()
            device_shards = [row for row in details if row.get("device") == "cuda"]
            targets = sorted({index for row in device_shards for index in row["device_targets"]})
            counts = {
                "valid_rows": row_count,
                "padding_rows": sum(row["capacity"] * row["kernel_count"] - row["rows"]
                                    for row in device_shards),
                "request_reuses": sum(row.get("request_reuses", 0) for row in details)
                if adapter.startswith("modular") else None,
                "formula_reuses": sum(row.get("formula_reuses", 0) for row in details)
                if adapter.startswith("modular") else None,
                "device_rows": sum(row["rows"] for row in device_shards),
                "fallback_rows": sum(row["rows"] for row in details
                                     if mode == "auto" and row.get("device") == "cpu"),
                "failures": int(failure is not None),
            }
            record = {"pid": os.getpid(), "interval": [begin, end], "rows": row_count,
                      "output_bytes": bytes_written, "startup_import_and_model_ns": load_ns if iteration == 1 else 0,
                      "phase_ns": phases, "counts": counts, "process_ids": sorted(pids),
                      "execution": {"host_runtime": "python", "requested": mode,
                                    "actual": ("hybrid" if device_shards else
                                               "cpu" if details or failure is None else "unobserved"),
                                    "processes": len(pids), "device_rows": counts["device_rows"],
                                    "device_targets": targets, "failures": counts["failures"],
                                    "driver": dict(trace) if trace["launch"] or failed_stats is not None else None,
                                    "shards": details}}
            if failure is not None:
                message = str(failure)
                prefix = "selector requires CUDA: "
                reason = (message.removeprefix(prefix) if adapter == "selector_hybrid"
                          and message.startswith(prefix) else "execution_error")
                record["execution"]["failure"] = {"reason": reason, "type": type(failure).__name__,
                                                  "message": message, "last_shard_stats": failed_stats}
            if adapter == "selector_python":
                record["output_targets"] = list(generated.TARGETS)
            with (out / "api.jsonl").open("ab") as stream:
                stream.write(json_line(record))
            if failure is not None:
                raise failure


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("entry", type=Path)
    parser.add_argument("adapter")
    parser.add_argument("mode")
    parser.add_argument("requests", type=Path)
    parser.add_argument("out", type=Path)
    parser.add_argument("repeats", type=int)
    parser.add_argument("chunk", type=int)
    child(**vars(parser.parse_args()))
