"""Detached adapter for the formal compiler's grouped driver and formula families."""
# ruff: noqa: F821

from itertools import product
import math
import os

import modular_runtime as runtime


class _SourceColumn:
    def __init__(self, rows):
        self.rows = rows
        self.array = None


class _LogicalReference:
    def __init__(self, data, start, shape, *, block_storage=True):
        self.data, self.start, self.shape = data, start, shape
        self.block_storage = block_storage

    def coordinates(self):
        if not self.shape:
            yield self.start
            return
        axes = (
            range(start, start + length)
            for start, length in zip(self.start, self.shape, strict=True)
        )
        yield from product(*axes)

    def at(self, indices):
        value = self.data
        for index in indices:
            if not 0 <= index < len(value):
                raise ArrayUnsupported("unproved_logical_index")
            value = value[index]
        return value


class _FormalArrays(ArrayBlock):
    def __init__(self, np, width):
        super().__init__(np, width)
        self.hits = [{} for _ in range(width)]
        self.rounds = 0

    def __getattr__(self, operation):
        raise ArrayUnsupported("formal_operation_" + operation)

    def literal(self, value):
        return self.read(value)

    def logical_reference(self, data, start, shape, *, source_shape=None):
        return _LogicalReference(data, start, shape)

    def bound_reference(self, values, key, *arguments, **options):
        return self.logical_reference(values[key], *arguments, **options)

    def source_literal(self, values, address):
        inputs = values["__numpy_source_values__"]
        lanes = range(self.width) if self.active is None else self.active
        return self.pack([runtime.source_literal(inputs[index], address) for index in lanes])

    def _reference_at(self, reference, indices):
        value = reference.at(indices)
        if reference.block_storage and isinstance(value, self.np.ndarray):
            return self.read(value)
        return self.reference_value(value)

    def reference_value(self, value):
        if isinstance(value, _LogicalReference):
            if value.shape:
                raise ArrayUnsupported("formal_range_value")
            return self._reference_at(value, value.start)
        if isinstance(value, _SourceColumn):
            if self.active is None:
                if value.array is None:
                    value.array = self.pack(value.rows)
                return value.array
            if value.array is not None:
                return self.read(value.array)
            return self.pack([value.rows[i] for i in self.active])
        return value if isinstance(value, self.np.ndarray) else self.read(value)

    def reference_argument(self, value, source_shape=None, *, preserve_vector=False):
        if isinstance(value, _LogicalReference):
            return value
        # Evaluated arguments already contain only the active rows.
        return _LogicalReference(value, (), (), block_storage=False)

    if_result = reference_value

    def binary(
        self, operation, left, right, *, epoch=None, legacy_concat=False, legacy_coercion=False
    ):
        if legacy_concat or legacy_coercion:
            raise ArrayUnsupported("legacy_coercion")
        a, b = self.reference_value(left()), self.reference_value(right())
        if operation in runtime.COMPARE_ORDERS:
            sign = {"=": "==", "<>": "!="}.get(operation, operation)
            logical = tuple(self.np.asarray(value).dtype.kind == "b" for value in (a, b))
            if logical[0] != logical[1]:
                # Excel ranks logical values after numbers.
                return super().binary(sign, *logical)
            return super().binary(sign, a, b)
        if operation == "^":
            return self.scalar(lambda x, y: self._checked(runtime.binary_values("^", x, y)), a, b)
        return super().binary(operation, a, b, excel=True)

    def unary(self, operation, value, *, legacy_coercion=False):
        if legacy_coercion:
            raise ArrayUnsupported("legacy_coercion")
        value = self.reference_value(value())
        if operation == "+":
            return value
        if operation == "-":
            result = self.np.negative(self.np.asarray(value, dtype=self.np.float64))
            self.array_operations += int(result.ndim > 0)
            return result if result.ndim else result.item()
        if operation == "%":
            return super().binary("/", value, 100, excel=True)
        raise ArrayUnsupported("formal_unary_" + operation)

    def excel_if(self, test, yes, no, *, hits=None, site=None, arm_shape=(1, 1), path=None):
        if arm_shape != (1, 1) or path is not None:
            raise ArrayUnsupported("formal_array_if")

        origins = set()

        def branch(arm):
            value = arm()
            origins.add(isinstance(value, _LogicalReference))
            return self.reference_value(value)

        def record(active, condition):
            lanes = range(self.width) if active is None else active
            for lane, selected in zip(lanes, condition, strict=True):
                runtime.record_branch_hit(self.hits[lane], site, 1 if selected else 2)

        result = self.choose(
            self.reference_value(test()),
            lambda: branch(yes),
            lambda: branch(no),
            record if hits is not None else None,
        )
        if len(origins) > 1:
            raise ArrayUnsupported("mixed_if_reference_origin")
        return self.reference_argument(result) if True in origins else result

    def excel_sum(self, *operands, legacy=False):
        if legacy:
            raise ArrayUnsupported("legacy_sum")
        total = 0.0
        for operand in operands:
            value = operand()
            reference = isinstance(value, _LogicalReference)
            items = (
                (self._reference_at(value, indices) for indices in value.coordinates())
                if reference
                else (self.reference_value(value),)
            )
            for number in items:
                if reference and self.np.asarray(number).dtype.kind == "b":
                    continue
                total = super().binary("+", total, number, excel=True)
        return total

    def excel_round(self, value, digits, *, metrics=None):
        rounded = self.scalar(
            lambda a, b: self._checked(runtime.round_values(a, b)),
            self.reference_value(value()),
            self.reference_value(digits()),
        )
        self.rounds += self.size
        return rounded

    @staticmethod
    def _checked(value):
        if isinstance(value, runtime.ExcelError):
            raise ArrayFault("active_excel_error")
        return value


def formal_memory(layout, request_count, workers, include_cells, cache_bytes, memory_bytes):
    # Include the validated input/override ledgers, result assembly, process copies and worker baselines.
    raw_slots = len(layout["raw_bindings"])
    formulas = len(layout["formula_cells"])
    targets = len(layout["target_bindings"])
    external_lengths = [binding["shape"][0] for binding in layout["external_bindings"]]
    external_vectors = sum(128 + selector_buffers(0, length)[0] for length in external_lengths)
    age_axis = (layout.get("external_capture") or {}).get("age_axis") or {}
    age_group = layout.get("adapter_metadata_groups", {}).get(age_axis.get("metadata_group"))
    ages = selector_buffers(0, age_group["length"])[0] if age_group is not None else 0
    branch_sites = len((layout.get("branch_catalog") or {}).get("sites", {}))
    contract = layout.get("variable_contract") or {}
    properties = contract.get("outputs", {}).get("properties", {})
    target_axes = sum(
        128 + selector_buffers(0, len(axis.get("keys") or ()))[0]
        for name, provenance in contract.get("output_provenance", {}).items()
        if provenance["selector"] in layout["target_bindings"]
        for axis in properties[name]["x-axes"]
    )
    raw_ledger = 256 * raw_slots + 1024
    checked = raw_ledger + external_vectors
    results = (
        512 * targets
        + raw_ledger
        + external_vectors
        + ages
        + 128 * branch_sites
        + target_axes
        + (768 * formulas if include_cells else 0)
    )
    processes = min(workers, request_count, 61)
    worker_reserve = (128 * 1024**2) * processes if processes > 1 else 0
    live_bytes = worker_reserve + (cache_bytes or 0) + request_count * (checked + 3 * results + 64)
    # Axis, leaf and policy validation holds temporary objects for one external vector at a time.
    validation_bytes = 512 * max(external_lengths, default=0)
    runtime_bytes = 192 * sum(math.prod(shape) for shape in layout["variable_shapes"].values())
    decision = require_memory(
        memory_budget(
            memory_snapshot(),
            memory_bytes=memory_bytes,
            pending_bytes=live_bytes,
            minimum_bytes=runtime_bytes + validation_bytes + selector_allocator_slack(),
        ),
        "formal batch",
    )
    return live_bytes, runtime_bytes, decision


def formal_arrays(np, jobs, original_values, run_pricing, bind, layout, assign):
    scope = _FormalArrays(np, len(jobs))

    def pack(columns, shape):
        if not shape:
            return _SourceColumn(columns)
        return [
            pack(tuple(row[position] for row in columns), shape[1:]) for position in range(shape[0])
        ]

    cases = [original_values(job) for job in jobs]
    values = {
        key: pack(tuple(case[key] for case in cases), shape)
        for key, shape in layout["variable_shapes"].items()
    }
    values["__numpy_source_values__"] = cases
    if "branch_catalog" in layout:
        values["__branches__"] = True
    with np.errstate(all="ignore"):
        run_pricing(values, bind(scope))
    if not scope.array_operations:
        raise ArrayUnsupported("no_array_operation")
    for item in layout["formula_cells"]:
        variable, indices = item["variable_id"], item["indices"]
        value = _LogicalReference(values[variable], indices, ()).at(indices)
        column = scope.column(scope.reference_value(value))
        for case, scalar in zip(cases, column, strict=True):
            assign(case, variable, indices, scalar)
    return scope, cases


def assemble_formal_arrays(
    settings,
    reservation,
    layout,
    jobs,
    order,
    stats,
    workers,
    include_cells,
    cache_bytes,
    bounded,
    track_periods,
    build,
    finish,
    scalar,
    assign,
    driver,
    bind,
):
    work, block_rows, memory_bytes, unsupported = settings
    live, working, decision = reservation
    if stats is not None:
        stats["resource_budget"] = decision
    if work is None:
        return None
    reason = (
        "full_evidence"
        if include_cells
        else "period_evidence"
        if bounded or track_periods
        else "multiple_workers"
        if workers > 1
        else "formula_cache"
        if cache_bytes
        else "small_batch"
        if len(jobs) < 2
        else unsupported
    )
    if reason is None and any(job[4].get("selected_variant") for job in jobs):
        reason = "exact_case_variant"
    if reason is not None:
        numpy_fallback(work, reason, len(jobs))
        return None

    width = min(block_rows, len(jobs))
    np, capacity, current, reason = numpy_admission(
        memory_snapshot,
        memory_budget,
        require_memory,
        memory_bytes,
        live,
        working,
        width,
        scalar_minimum_bytes=decision["minimum_bytes"],
        scalar_stage="formal batch",
    )
    work["resource_budget"] = current
    if reason is not None:
        if stats is not None:
            stats["resource_budget"] = current
        numpy_fallback(work, reason, len(jobs))
        return None
    work["numpy_version"] = np.__version__
    pricing, families = driver(), bind()
    rows = []
    reuses, operators, cache_peak = {}, {}, 0
    for chunk in numpy_blocks(jobs, capacity):
        try:
            scope, cases = formal_arrays(np, chunk, build, pricing, families, layout, assign)
        except ArrayUnsupported as exc:
            reason = str(exc)
        else:
            rows.extend(
                finish(job, values, hits)
                for job, values, hits in zip(chunk, cases, scope.hits, strict=True)
            )
            numpy_completed(work, scope)
            operators["rounds"] = operators.get("rounds", 0) + scope.rounds
            continue
        numpy_fallback(work, reason, len(chunk))
        current = numpy_scalar_admission(
            memory_snapshot,
            memory_budget,
            require_memory,
            memory_bytes,
            live,
            decision["minimum_bytes"],
            "formal batch",
        )
        if stats is not None:
            stats["resource_budget"] = current
        recovered, _, hits, peak, measured, _ = scalar(chunk)
        rows.extend(recovered)
        for combined, counts in ((reuses, hits), (operators, measured)):
            for key, count in counts.items():
                combined[key] = combined.get(key, 0) + count
        cache_peak = max(cache_peak, peak)
    if stats is not None:
        stats.update(
            worker_pids=[os.getpid()],
            workers_used=1,
            request_reuses=len(order) - len(jobs),
            formula_reuses=sum(reuses.values()),
            formula_reuses_by_axes=reuses,
            formula_cache_peak_bytes=cache_peak,
        )
        for field in ("rounds", "index_reads", "lookup_reuses", "interval_updates"):
            stats[field] = operators.get(field, 0) if cache_bytes == 0 else None
        stats.pop("period_work", None)
    return rows
