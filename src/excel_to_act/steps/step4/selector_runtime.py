"""Copied into a generated selector package. The workbook and the project are not needed."""

from array import array
from hashlib import sha256
import json
import math
from pathlib import Path
import sys
from time import perf_counter_ns

from device import _Device, _Unavailable
import model


class SelectorModel:
    def __init__(self):
        base = Path(__file__).resolve().parent
        raw = (base / "plan.json").read_bytes()
        self.digest = sha256(raw).hexdigest()
        self.plan = json.loads(raw)
        version = self.plan.get("operator_semantics_version")
        if version is None or version != getattr(model, "OPERATOR_SEMANTICS_VERSION", None):
            raise ValueError("selector plan uses a different operator semantics version; regenerate the package")
        for name, digest in self.plan["files"].items():
            if sha256((base / name).read_bytes()).hexdigest() != digest:
                raise ValueError(f"{name} differs from the selector plan")
        self.constants = array("d", json.loads((base / "constants.json").read_bytes()))
        self.kernel = (base / "kernel.cu").read_text(encoding="utf-8")
        self.device = None

    def __enter__(self):
        return self

    def __exit__(self, *_):
        if self.device is not None:
            self.device.close()
            self.device = None

    def run(self, selectors, mode="auto"):
        if mode not in ("auto", "cpu", "require-device"):
            raise ValueError("expected auto, cpu or require-device")
        selectors = list(selectors)
        count = len(selectors)
        lower, upper = self.plan["bounds"]
        if not count or any(type(n) is not int or not lower <= n <= upper for n in selectors):
            raise ValueError("invalid selector batch")
        stats = self.stats = dict.fromkeys((
            "initialization_ns", "compile_ns", "module_load_ns", "pack_ns", "writeback_ns",
            "host_to_device_ns", "kernel_sync_ns", "device_to_host_ns", "reserved_peak_bytes",
            "host_to_device_bytes", "host_to_device_calls", "device_to_host_bytes", "device_to_host_calls",
            "kernel_count", "synchronized_round_trips"), 0)
        stats.update(plan_sha256=self.digest, mode=mode, rows=count, device_targets=[], device="cpu")
        direct = self.plan["device_targets"]
        if mode == "cpu":
            reason = "forced_cpu"
        elif not direct:
            reason = "no_device_targets"
        # Conservative cold-start crossover from paired selector runs, including compilation.
        elif mode == "auto" and (count < 512 or count * self.plan["device_steps"] < 8_000_000):
            reason = "small_batch"
        else:
            if self.device is None:
                start = perf_counter_ns()
                try:
                    self.device = _Device()
                except _Unavailable:
                    reason = "cuda_unavailable"
                stats["initialization_ns"] = perf_counter_ns() - start
            if self.device is not None:
                return self._execute(selectors, direct)
        if mode == "require-device":
            raise RuntimeError(f"selector requires CUDA: {reason}")
        stats["reason"] = reason
        rows = [model.calculate(n) for n in selectors]
        if not all(all(map(math.isfinite, row)) for row in rows):
            raise ValueError("non-finite output")
        return rows

    def _execute(self, selectors, direct):
        stats = self.stats
        capacity = min(self.plan["tile"], 1 << (len(selectors) - 1).bit_length())
        width = len(direct) + 1
        stats["capacity"] = capacity
        rows = []
        # A buffer ID always has the same capacity. Tail lanes are never evaluated.
        for start in range(0, len(selectors), capacity):
            tick = perf_counter_ns()
            part = selectors[start:start+capacity]
            packed = self.constants[:]
            packed.append(len(part))
            for n in part:
                try:
                    row, inputs = model.route(n)
                except (ArithmeticError, ValueError):
                    # An earlier row or a device output can precede this host error.
                    for selector in part[:len(rows) - start + 1]:
                        if not all(map(math.isfinite, model.calculate(selector))):
                            raise ValueError("non-finite output")
                    raise
                rows.append(row)
                packed.extend(inputs)
            packed.extend([0.] * ((capacity - len(part)) * self.plan["inputs"]))
            group = dict(id=capacity, kernel=self.kernel, lanes=len(part), cached=len(self.constants),
                         input_bytes=8*len(packed), output_bytes=8*capacity*width, members=capacity*width)
            stats["pack_ns"] += perf_counter_ns() - tick
            result = self.device.execute(group, packed, stats)
            tick = perf_counter_ns()
            if stats["synchronized_round_trips"] != start // capacity + 1 or len(result) != group["members"]:
                raise RuntimeError("incomplete CUDA execution")
            for i, row in enumerate(rows[start:]):
                offset = i * width
                if result[offset + width - 1]:
                    # Replay only the rejected lane to locate the first active error.
                    try:
                        model.calculate(part[i])
                    except (ArithmeticError, ValueError) as exc:
                        raise ValueError(f"CUDA selector calculation failed: {exc}") from exc
                    raise ValueError("CUDA selector calculation failed")
                for j, ordinal in enumerate(direct):
                    row[ordinal] = result[offset+j]
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
            stats["writeback_ns"] += perf_counter_ns() - tick
        stats["reserved_peak_bytes"] += self.plan["workspace_bytes"]
        stats.update(device_targets=direct, device="cuda", reason="parallel_numeric")
        return rows


def write_rows(rows, stream):
    """Fingerprint the ordered binary64 values the parent will read back from JSON."""
    digest = sha256()
    for row in rows:
        print(json.dumps(row, allow_nan=False), file=stream)
        digest.update(array("d", row))
    return digest.hexdigest()


if __name__ == "__main__":
    with SelectorModel() as runner:
        rows = runner.run(map(int, sys.stdin), sys.argv[1] if len(sys.argv) > 1 else "auto")
        runner.stats["output_sha256"] = write_rows(rows, sys.stdout)
        if len(sys.argv) > 2:
            Path(sys.argv[2]).write_text(json.dumps(runner.stats, allow_nan=False) + "\n")
