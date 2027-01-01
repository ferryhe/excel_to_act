"""Copied into a generated selector package. The workbook and the project are not needed."""

from array import array
from collections import defaultdict
from contextlib import contextmanager
from functools import partial
from types import SimpleNamespace
from hashlib import sha256
import json
import math
from pathlib import Path
from struct import calcsize, pack
import sys
from tempfile import TemporaryFile
from time import perf_counter_ns

from resource_budget import (
    SELECTOR_BUFFER_BYTES,
    memory_budget,
    memory_snapshot,
    require_memory,
    selector_allocator_slack,
    selector_buffers,
    stage_selector_requests,
)

_STREAM_CLI = __name__ == "__main__" and sys.argv[1:2] == ["--stream"]
if not _STREAM_CLI:
    from device import _Device, _Unavailable
    import model


DEVICE_LAYOUTS = ("original", "sorted", "bounded", "sorted-bounded", "policy", "combined")
_BOUNDED_LAYOUTS = {"bounded", "sorted-bounded", "combined"}


def _group_work(profiles, order, width):
    return [sum(map(max, zip(*(profiles[i] for i in order[start:start + width]))))
            for start in range(0, len(order), width)]


def _same_policy_neighbors(policies, order, warp):
    return sum(policies[order[i - 1]] == policies[order[i]]
               for i in range(1, len(order)) if i % warp) if policies is not None else 0


def _device_order(layout, profiles, policies, warp):
    original = list(range(len(profiles)))
    if layout in ("original", "bounded") or len(original) <= warp:
        return original
    if not profiles[0] or all(profile == profiles[0] for profile in profiles):
        return original

    def by_length(positions):
        buckets = defaultdict(list)
        for i in positions:
            buckets[sum(profiles[i])].append(i)
        return [i for length in sorted(buckets, reverse=True) for i in buckets[length]]

    if layout == "policy":
        if policies is None:
            return original
        candidate = sorted(original, key=policies.__getitem__)
        if (_same_policy_neighbors(policies, candidate, warp) <=
                _same_policy_neighbors(policies, original, warp)):
            return original
    elif layout == "combined" and policies is not None:
        by_policy = defaultdict(list)
        for i, policy in enumerate(policies):
            by_policy[policy].append(i)
        full, tail = [], []
        for positions in by_policy.values():
            cut = len(positions) // warp * warp
            full.extend(positions[i:i + warp] for i in range(0, cut, warp))
            tail.extend(positions[cut:])
        # Keep equal-length requests in their original position order even across policy tails.
        tail.sort()
        full.sort(key=lambda lanes: _group_work(profiles, lanes, warp)[0], reverse=True)
        candidate = [i for lanes in full for i in lanes] + by_length(tail)
    else:
        candidate = by_length(original)
    before = _group_work(profiles, original, warp)
    after = _group_work(profiles, candidate, warp)
    baseline = sum(before)
    # Reordering must save at least the mean work of one original warp.
    if baseline and (baseline - sum(after)) * len(before) >= baseline:
        return candidate
    return original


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
        if "device_layouts" in self.plan:
            self.layout_constants = array("d", json.loads((base / "layout_constants.json").read_bytes()))
            self.layout_kernel = (base / "layout.cu").read_text(encoding="utf-8")
        self.device = None
        self.generation = 0

    def __enter__(self):
        return self

    def __exit__(self, *_):
        if self.device is not None:
            self.device.close()
            self.device = None

    def run(self, selectors, mode="auto", *, layout=None):
        return self._run(selectors, mode, None, None, layout)

    @contextmanager
    def batch(self, *, reuse=True, columns=True, cache_entries=None, memory_bytes=None):
        """Share verified host preparations across the ordered chunks of one batch."""
        if (type(columns) is not bool or type(reuse) is not bool or cache_entries is not None
                and (type(cache_entries) is not int or cache_entries < 0)):
            raise ValueError("expected boolean optimization flags and a nonnegative cache entry limit")
        scope = (model.batch(reuse=reuse, cache_entries=cache_entries, memory_bytes=memory_bytes)
                 if hasattr(model, "batch") else None)
        row_bytes, working_bytes = selector_buffers(
            self.plan["cpu_steps"] + self.plan["device_steps"], len(self.plan["targets"]))
        if scope is None:
            require_memory(memory_budget(memory_snapshot(), memory_bytes=memory_bytes,
                                         minimum_bytes=working_bytes), "selector batch")
        numpy = None
        if columns:
            try:
                import numpy
            except ImportError:
                pass
        closed = False

        def run(selectors, mode="auto", *, layout=None):
            if closed:
                raise ValueError("selector batch is closed")
            limit = scope.limit if scope is not None else None
            try:
                if type(selectors) in (list, tuple, range):
                    return run_materialized(selectors, len(selectors), mode, layout)
                with TemporaryFile(buffering=SELECTOR_BUFFER_BYTES) as spool:
                    count, checked = stage_selector_requests(selectors, spool, *self.plan["bounds"])
                    return run_materialized(checked, count, mode, layout)
            except BaseException:
                if scope is not None:
                    scope.entries.clear()
                raise
            finally:
                if scope is not None:
                    scope.limit = limit

        def run_materialized(selectors, count, mode, layout):
            # _run copies an existing request list but only a lazy input needs new boxed integers.
            pointer = calcsize("P")
            scalar = 0 if type(selectors) in (list, tuple) else sys.getsizeof(2**53)
            input_bytes = sys.getsizeof([]) + count * (2 * pointer + scalar)
            device_bytes = 0
            if count and mode != "cpu" and self.plan["device_targets"]:
                capacity = self._device_capacity(count)
                # Charge the live packed input, returned lanes, and Python's scalar staging.
                device_bytes = 64 * (len(self.constants) + capacity * (
                    self.plan["inputs"] + len(self.plan["device_targets"]) + 1))
            pending = input_bytes + device_bytes
            if scope is None:
                allocator_slack = selector_allocator_slack()
                minimum = working_bytes + count * (row_bytes + 2 * pointer) + pending + allocator_slack
                decision = require_memory(memory_budget(memory_snapshot(), memory_bytes=memory_bytes,
                                                        minimum_bytes=minimum), "requested materialized result")
                decision["allocator_slack_bytes"] = allocator_slack
                rows = self._run(selectors, mode, None, numpy, layout)
                self.stats["resource_budget"] = decision
                return rows

            scope.reserve_result(count, pending)
            scope.start()
            rows = self._run(selectors, mode, scope, numpy, layout)
            scope.finish()
            self.stats.update(scope.stats)
            return rows

        try:
            yield SimpleNamespace(run=run)
        finally:
            closed = True
            if scope is not None:
                scope.__exit__()

    def _run(self, selectors, mode, scope, numpy, layout=None):
        if layout is not None and (layout not in DEVICE_LAYOUTS or "device_layouts" not in self.plan):
            raise ValueError("device layout requires an explicit layout and a layout-enabled selector package")
        if mode not in ("auto", "cpu", "require-device"):
            raise ValueError("expected auto, cpu or require-device")
        selectors = list(selectors)
        count = len(selectors)
        lower, upper = self.plan["bounds"]
        if not count or any(type(n) is not int or not lower <= n <= upper for n in selectors):
            raise ValueError("invalid selector batch")
        direct = self._start(count, mode, numpy)
        if layout is not None:
            self.stats["requested_layout"] = layout
        if direct:
            return self._execute(selectors, direct, scope, numpy, layout)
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

    def _execute(self, selectors, direct, scope, numpy, layout=None):
        capacity = self._device_capacity(len(selectors))
        groups = (selectors[start:start+capacity] for start in range(0, len(selectors), capacity))
        parts = (self._device_rows(groups, capacity, direct, scope, numpy) if layout is None else
                 self._layout_rows(groups, capacity, direct, scope, layout))
        rows = []
        for part in parts:
            rows.extend(part)
        return rows

    def _device_capacity(self, count):
        return min(self.plan["tile"], 1 << (count - 1).bit_length())

    def _ordered_rows(self, chunks, count, mode, chunk_rows, scope=None):
        direct = self._start(count, mode)
        if scope is not None:
            scope.start()
        calculate = model.calculate if scope is None else partial(model.calculate_batch, scope=scope)
        if direct:
            capacity = self._device_capacity(count)
            for part in self._device_rows(chunks(capacity), capacity, direct, scope, None):
                for start in range(0, len(part), chunk_rows):
                    yield part[start:start+chunk_rows]
            if scope is not None:
                scope.finish()
                self.stats.update(scope.stats)
            return
        finite_error = None
        for part in chunks(chunk_rows):
            rows = [calculate(n) for n in part]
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
        if scope is not None:
            scope.finish()
            self.stats.update(scope.stats)

    def ordered_reuse(self, options, planned, limits):
        if not hasattr(model, "batch"):
            raise ValueError("selector reuse requires a verified selector evidence receipt")
        memory = limits.get("per_process_limit_bytes", options.memory_bytes)
        return model.batch(cache_entries=options.cache_entries, memory_bytes=memory,
                           _pending_bytes=planned["memory_planned_other_bytes"])

    def _layout_rows(self, shards, capacity, direct, scope, layout):
        metadata = self.plan["device_layouts"]
        period_groups = metadata["groups"]
        starts = tuple(group["start"] - 1 for group in period_groups)
        ends = tuple(group["end"] for group in period_groups)
        strict = tuple(group["comparison"] == "<" for group in period_groups)
        retained = tuple(metadata["retained_group_periods"])
        full = tuple(end - start for start, end in zip(starts, ends, strict=True)) + retained
        full_per_row = sum(full)
        bounded = layout in _BOUNDED_LAYOUTS
        mapping = metadata["coordinates"]
        lower = self.plan["bounds"][0]
        route = model.route_layout if scope is None else partial(model.route_layout_batch, scope=scope)
        stats = self.stats
        warp, block, device_identity = self.device.layout_geometry()
        width = len(direct) + 3
        permutation = sha256()
        position = 0
        stats.update(dict.fromkeys((
            "bound_ns", "layout_ns", "gather_ns", "scatter_ns", "reordered_rows", "reordered_shards",
            "useful_group_periods", "processed_group_periods", "omitted_group_periods", "full_group_periods",
            "unproved_group_requests", "estimated_warp_group_periods", "estimated_block_group_periods",
            "launch_max_group_periods", "max_launch_group_periods", "unused_lanes", "padded_buffer_rows",
            "warps_launched", "blocks_launched", "adjacent_same_policy", "device_rows", "host_buffer_peak_bytes",
        ), 0))
        stats.update(capacity=capacity, warp_width=warp, block_width=block, physical_device=device_identity,
                     coordinate_proof=mapping is not None, period_groups=len(period_groups),
                     retained_period_groups=len(retained), retained_group_periods_per_row=sum(retained),
                     retention_reasons=metadata["retention_reasons"], retained_device_slots=metadata["retained_device_slots"],
                     dispatched_device_slots=self.plan["device_steps"] * stats["rows"],
                     table_access_scope={"device_immutable_tables": metadata["device_tables"],
                                         "device_sharing": "immutable device-buffer prefix, request-local lookup",
                                         "host_sharing": "verified batch scope" if scope is not None else "per request"})
        for number, part in enumerate(shards, 1):
            tick = perf_counter_ns()
            rows, inputs, endpoints = [], [], []
            for n in part:
                try:
                    row, values, limits = route(n)
                except (ArithmeticError, ValueError):
                    for selector in part[:len(rows) + 1]:
                        self._check_finite([model.calculate(selector)])
                    raise
                rows.append(row)
                inputs.append(values)
                endpoints.append(limits)
            stats["pack_ns"] += perf_counter_ns() - tick

            tick = perf_counter_ns()
            bounds, profiles = [], []
            for raw in endpoints:
                limits = []
                for value, start, end, is_strict in zip(raw, starts, ends, strict, strict=True):
                    if math.isfinite(value) and abs(value) <= 2**30 and int(value) == value:
                        limits.append(max(start, min(end, int(value) - is_strict)))
                    else:
                        limits.append(end)
                        stats["unproved_group_requests"] += 1
                bounds.append(limits)
                profiles.append(tuple(limit - start for limit, start in zip(limits, starts, strict=True)) + retained)
            stats["bound_ns"] += perf_counter_ns() - tick

            tick = perf_counter_ns()
            policies = None
            if mapping is not None:
                if "explicit" in mapping:
                    policies = [mapping["explicit"][n - lower][1] for n in part]
                elif mapping["quotient_remainder"] == "P":
                    policies = [(n - lower) % mapping["sizes"]["P"] for n in part]
                else:
                    policies = [(n - lower) // mapping["sizes"]["S"] for n in part]
            order = _device_order(layout, profiles, policies, warp)
            running = profiles if bounded else [full] * len(part)
            stats["layout_ns"] += perf_counter_ns() - tick

            tick = perf_counter_ns()
            self.generation += 1
            if self.generation >= 2**53:
                raise RuntimeError("CUDA layout receipt sequence exhausted")
            packed = self.layout_constants[:]
            packed.extend((len(part), self.generation))
            inverse = [0] * len(part)
            for lane, i in enumerate(order):
                inverse[i] = lane
                packed.extend(inputs[i])
                packed.extend(bounds[i] if bounded else ends)
                permutation.update(pack("<Q", position + i))
            packed.extend(array("d", [0.]) * ((capacity - len(part)) * metadata["inputs"]))
            position += len(part)
            group = dict(id=("layout", capacity), kernel=self.layout_kernel, lanes=len(part),
                         cached=len(self.layout_constants), input_bytes=8*len(packed),
                         output_bytes=8*capacity*width, members=capacity*width,
                         block=block, generation=self.generation, valid_output_bytes=8*len(part)*width)
            stats["gather_ns"] += perf_counter_ns() - tick
            stats["host_buffer_peak_bytes"] = max(stats["host_buffer_peak_bytes"],
                                                  group["input_bytes"] + group["output_bytes"])
            result = self.device.execute(group, packed, stats)
            tick = perf_counter_ns()
            if (stats["synchronized_round_trips"] != number or stats["kernel_count"] != number
                    or len(result) != group["members"]):
                raise RuntimeError("incomplete CUDA layout execution")
            omitted = 0
            for i, row in enumerate(rows):
                offset = inverse[i] * width
                flag, generation, skipped = result[offset + width - 3:offset + width]
                expected = full_per_row - sum(running[i])
                if generation != self.generation or skipped != expected or flag not in (0, 1):
                    raise RuntimeError(f"invalid CUDA layout receipt at request position {position - len(part) + i}")
                if flag:
                    self._device_error(part[i])
                for j, ordinal in enumerate(direct):
                    row[ordinal] = result[offset + j]
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
                omitted += int(skipped)
            elapsed = perf_counter_ns() - tick
            stats["scatter_ns"] += elapsed
            stats["writeback_ns"] += elapsed
            stats["writeback_rows"] += len(part)
            stats["writeback_cells"] += len(part) * len(direct)
            stats["device_rows"] += len(part)

            tick = perf_counter_ns()
            useful = sum(map(sum, profiles))
            full_work = full_per_row * len(part)
            launch_max = _group_work(running, order, len(part))[0]
            moved = sum(i != lane for lane, i in enumerate(order))
            blocks = (len(part) + block - 1) // block
            stats["useful_group_periods"] += useful
            stats["full_group_periods"] += full_work
            stats["processed_group_periods"] += full_work - omitted
            stats["omitted_group_periods"] += omitted
            stats["estimated_warp_group_periods"] += sum(_group_work(running, order, warp))
            stats["estimated_block_group_periods"] += sum(_group_work(running, order, block))
            stats["launch_max_group_periods"] += launch_max
            stats["max_launch_group_periods"] = max(stats["max_launch_group_periods"], launch_max)
            stats["blocks_launched"] += blocks
            stats["warps_launched"] += blocks * (block // warp)
            stats["unused_lanes"] += blocks * block - len(part)
            stats["padded_buffer_rows"] += capacity - len(part)
            stats["reordered_rows"] += moved
            stats["reordered_shards"] += bool(moved)
            stats["adjacent_same_policy"] += _same_policy_neighbors(policies, order, warp)
            stats["layout_ns"] += perf_counter_ns() - tick
            yield rows
        work = stats["estimated_warp_group_periods"] * warp
        stats.update(useful_warp_lane_ratio=stats["useful_group_periods"] / work if work else None,
                     permutation_sha256=permutation.hexdigest())
        self._device_contribution(direct, "explicit_device_layout")

    def _device_contribution(self, targets, reason):
        modules = getattr(self.device, "modules", ())
        both = hasattr(self, "layout_kernel") and self.kernel in modules and self.layout_kernel in modules
        self.stats["reserved_peak_bytes"] += self.plan["workspace_bytes"] * (2 if both else 1)
        self.stats.update(device_targets=targets, device="cuda", reason=reason)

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
        self._device_contribution(direct, "parallel_numeric")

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
    arguments = sys.argv[2:]
    if "-h" in arguments or "--help" in arguments:
        cli_options(arguments)
    explicit = any(arg == "--memory-bytes" or arg.startswith("--memory-bytes=") for arg in arguments)
    options = cli_options(arguments) if explicit else None
    snapshot = memory_snapshot()
    decision = require_memory(memory_budget(
        snapshot, memory_bytes=options.memory_bytes if explicit else None, minimum_bytes=1), "ordered output")
    effective = min(sys.maxsize, decision["effective_bytes"])
    if options is None:
        options = cli_options([*arguments, "--memory-bytes", str(effective)])
    else:
        options.memory_bytes = effective
    options.automatic_memory = not explicit
    options.resource_budget = decision
    run_stream(read_plan, open_model, options)


if _STREAM_CLI:
    _stream_main()
elif __name__ == "__main__":
    with SelectorModel() as runner:
        rows = runner.run(map(int, sys.stdin), sys.argv[1] if len(sys.argv) > 1 else "auto")
        runner.stats["output_sha256"] = write_rows(rows, sys.stdout)
        if len(sys.argv) > 2:
            Path(sys.argv[2]).write_text(json.dumps(runner.stats, allow_nan=False) + "\n")
