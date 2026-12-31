"""Copied into a generated selector package. The workbook and the project are not needed."""

from array import array
from contextlib import contextmanager
from functools import partial
from types import SimpleNamespace
from hashlib import sha256
import json
import math
from pathlib import Path
import sys
from time import perf_counter_ns

_STREAM_CLI = __name__ == "__main__" and sys.argv[1:2] == ["--stream"]
if not _STREAM_CLI:
    from device import _Device, _Unavailable
    import model


def _plan_snapshot(base):
    raw = (base / "plan.json").read_bytes()
    return json.loads(raw), sha256(raw).hexdigest()


class SelectorModel:
    def __init__(self, *, _snapshot=None):
        base = Path(__file__).resolve().parent
        self.plan, self.digest = _plan_snapshot(base) if _snapshot is None else _snapshot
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
        return self._run(selectors, mode, None, None)

    @contextmanager
    def batch(self, *, reuse=True, columns=True, cache_entries=65536):
        """Share verified host preparations across the ordered chunks of one batch."""
        if type(columns) is not bool or type(reuse) is not bool or type(cache_entries) is not int or cache_entries < 0:
            raise ValueError("expected boolean optimization flags and a nonnegative cache entry limit")
        numpy = None
        if columns:
            try:
                import numpy
            except ImportError:
                pass
        scope = model.batch(reuse=reuse, cache_entries=cache_entries) if hasattr(model, "batch") else None
        closed = False

        def run(selectors, mode="auto"):
            if closed:
                raise ValueError("selector batch is closed")
            if scope is not None:
                scope.start()
            try:
                rows = self._run(selectors, mode, scope, numpy)
            except BaseException:
                if scope is not None:
                    scope.entries.clear()
                raise
            if scope is not None:
                scope.finish()
                self.stats.update(scope.stats)
            return rows

        try:
            yield SimpleNamespace(run=run)
        finally:
            closed = True
            if scope is not None:
                scope.__exit__()

    def _run(self, selectors, mode, scope, numpy):
        if mode not in ("auto", "cpu", "require-device"):
            raise ValueError("expected auto, cpu or require-device")
        selectors = list(selectors)
        count = len(selectors)
        lower, upper = self.plan["bounds"]
        if not count or any(type(n) is not int or not lower <= n <= upper for n in selectors):
            raise ValueError("invalid selector batch")
        direct = self._start(count, mode, numpy)
        if direct:
            return self._execute(selectors, direct, scope, numpy)
        calculate = model.calculate if scope is None else partial(model.calculate_batch, scope=scope)
        rows = [calculate(n) for n in selectors]
        self._check_finite(rows)
        return rows

    @staticmethod
    def _check_finite(rows):
        if not all(all(map(math.isfinite, row)) for row in rows):
            raise ValueError("non-finite output")

    def _start(self, count, mode, numpy=None):
        stats = self.stats = dict.fromkeys((
            "initialization_ns", "compile_ns", "module_load_ns", "pack_ns", "writeback_ns",
            "host_to_device_ns", "kernel_sync_ns", "device_to_host_ns", "reserved_peak_bytes",
            "host_to_device_bytes", "host_to_device_calls", "device_to_host_bytes", "device_to_host_calls",
            "kernel_count", "synchronized_round_trips", "writeback_rows", "writeback_cells"), 0)
        stats.update(plan_sha256=self.digest, mode=mode, rows=count, device_targets=[], device="cpu")
        if numpy is not None:
            stats.update(column_buffers=False, host_buffer_peak_bytes=0)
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
                return direct
        if mode == "require-device":
            raise RuntimeError(f"selector requires CUDA: {reason}")
        stats["reason"] = reason
        return []

    def _execute(self, selectors, direct, scope, numpy):
        capacity = self._device_capacity(len(selectors))
        groups = (selectors[start:start+capacity] for start in range(0, len(selectors), capacity))
        rows = []
        for part in self._device_rows(groups, capacity, direct, scope, numpy):
            rows.extend(part)
        return rows

    def _device_capacity(self, count):
        return min(self.plan["tile"], 1 << (count - 1).bit_length())

    def _ordered_rows(self, chunks, count, mode, chunk_rows):
        direct = self._start(count, mode)
        if direct:
            capacity = self._device_capacity(count)
            for part in self._device_rows(chunks(capacity), capacity, direct, None, None):
                for start in range(0, len(part), chunk_rows):
                    yield part[start:start+chunk_rows]
            return
        finite_error = None
        for part in chunks(chunk_rows):
            rows = [model.calculate(n) for n in part]
            # Legacy CPU reports any calculation failure before checking output finiteness.
            if finite_error is None:
                try:
                    self._check_finite(rows)
                except (ValueError, OverflowError, TypeError) as exc:
                    finite_error = (type(exc), exc.args)
                else:
                    yield rows
        if finite_error is not None:
            error, arguments = finite_error
            raise error(*arguments)

    def _device_rows(self, groups, capacity, direct, scope, numpy):
        stats = self.stats
        route = model.route if scope is None else partial(model.route_batch, scope=scope)
        input_width = self.plan["inputs"]
        width = len(direct) + 1
        stats["capacity"] = capacity
        # A buffer ID always has the same capacity. Tail lanes are never evaluated.
        for group_number, part in enumerate(groups, 1):
            tick = perf_counter_ns()
            rows = []
            packed = self.constants[:]
            packed.append(len(part))
            staged = []
            for n in part:
                try:
                    row, inputs = route(n)
                except (ArithmeticError, ValueError):
                    # An earlier row or a device output can precede this host error.
                    for selector in part[:len(rows) + 1]:
                        if not all(map(math.isfinite, model.calculate(selector))):
                            raise ValueError("non-finite output")
                    raise
                rows.append(row)
                if numpy is None:
                    packed.extend(inputs)
                else:
                    staged.append(inputs)
            if numpy is None:
                packed.extend([0.] * ((capacity - len(part)) * input_width))
            else:
                packed.extend(array("d", [0.]) * (capacity * input_width))
                dynamic = numpy.frombuffer(packed, dtype=numpy.float64,
                                           offset=8 * (len(self.constants) + 1)).reshape(capacity, input_width)
                for j, column in enumerate(zip(*staged, strict=True)):
                    dynamic[:len(part), j] = column
                del dynamic, staged, column
                stats["column_buffers"] = True
            group = dict(id=capacity, kernel=self.kernel, lanes=len(part), cached=len(self.constants),
                         input_bytes=8*len(packed), output_bytes=8*capacity*width, members=capacity*width)
            stats["pack_ns"] += perf_counter_ns() - tick
            result = self.device.execute(group, packed, stats)
            tick = perf_counter_ns()
            if stats["synchronized_round_trips"] != group_number or len(result) != group["members"]:
                raise RuntimeError("incomplete CUDA execution")
            if numpy is not None:
                outputs = numpy.frombuffer(result, dtype=numpy.float64).reshape(capacity, width)[:len(part)]
                errors = outputs[:, -1] != 0
                finite = numpy.isfinite(outputs[:, :-1]).all(axis=1)
                # This measures transfer buffers only. Process memory includes staging and result rows.
                stats["host_buffer_peak_bytes"] = max(
                    stats["host_buffer_peak_bytes"], group["input_bytes"] + group["output_bytes"])
                host = [j for j in range(len(self.plan["targets"])) if j not in direct]
                for i, row in enumerate(rows):
                    if errors[i]:
                        self._device_error(part[i])
                    if not finite[i] or not all(math.isfinite(row[j]) for j in host):
                        raise ValueError("non-finite output")
                for j, ordinal in enumerate(direct):
                    for row, value in zip(rows, outputs[:, j].tolist(), strict=True):
                        row[ordinal] = value
            else:
                for i, row in enumerate(rows):
                    offset = i * width
                    if result[offset + width - 1]:
                        self._device_error(part[i])
                    for j, ordinal in enumerate(direct):
                        row[ordinal] = result[offset+j]
                    if not all(map(math.isfinite, row)):
                        raise ValueError("non-finite output")
            stats["writeback_rows"] += len(part)
            stats["writeback_cells"] += len(part) * len(direct)
            stats["writeback_ns"] += perf_counter_ns() - tick
            yield rows
        stats["reserved_peak_bytes"] += self.plan["workspace_bytes"]
        stats.update(device_targets=direct, device="cuda", reason="parallel_numeric")

    @staticmethod
    def _device_error(selector):
        # Replay only the rejected lane to locate the first active error.
        try:
            model.calculate(selector)
        except (ArithmeticError, ValueError) as exc:
            raise ValueError(f"CUDA selector calculation failed: {exc}") from exc
        raise ValueError("CUDA selector calculation failed")


def write_rows(rows, stream, *, chunk_rows=None, width=None):
    """Fingerprint the ordered binary64 values the parent will read back from JSON."""
    if chunk_rows is not None:
        from ordered_output import write_chunks

        return write_chunks(rows, stream, chunk_rows, width)
    digest = sha256()
    for row in rows:
        print(json.dumps(row, allow_nan=False), file=stream)
        digest.update(array("d", row))
    return digest.hexdigest()


def _stream_main():
    from ordered_output import cli_options, run_stream

    def open_model(snapshot):
        global model, _Device, _Unavailable
        from device import _Device, _Unavailable
        import model

        return SelectorModel(_snapshot=snapshot)

    read_plan = partial(_plan_snapshot, Path(__file__).resolve().parent)
    run_stream(read_plan, open_model, cli_options(sys.argv[2:]))


if _STREAM_CLI:
    _stream_main()
elif __name__ == "__main__":
    with SelectorModel() as runner:
        rows = runner.run(map(int, sys.stdin), sys.argv[1] if len(sys.argv) > 1 else "auto")
        runner.stats["output_sha256"] = write_rows(rows, sys.stdout)
        if len(sys.argv) > 2:
            Path(sys.argv[2]).write_text(json.dumps(runner.stats, allow_nan=False) + "\n")
