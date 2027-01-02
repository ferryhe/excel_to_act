"""NumPy adapter emitted after the standalone selector and its bound slots."""
# ruff: noqa: F821

from contextlib import nullcontext
from tempfile import TemporaryFile


def _numpy_selector_expression(node, scope, inputs, slots, tables):
    operation, *args = node

    def read(child):
        return _numpy_selector_expression(child, scope, inputs, slots, tables)

    if operation == "literal":
        return args[0]
    if operation == "input":
        return scope.read(inputs)
    if operation == "slot":
        return scope.read(slots[args[0]])
    if operation == "IF":
        return scope.choose(read(args[0]), lambda: read(args[1]), lambda: read(args[2]))
    if operation == "INDEX":
        table, *positions = args
        row, *column = map(read, positions)
        return scope.index(tables[table], row, column[0] if column else 1)
    if operation == "compare":
        sign, left, right = args
        compared = scope.binary(sign, read(left), read(right))
        return compared.astype(float) if isinstance(compared, scope.np.ndarray) else float(compared)
    if operation == "ROUND":
        return scope.scalar(lambda value: rounded(value, args[1]), read(args[0]))
    if operation == "checked_div":
        return scope.binary("/", read(args[0]), read(args[1]))
    if operation in ("^", "power_positive_exponent", "checked_mod"):
        left, right, address = args
        function = {"^": power, "power_positive_exponent": checked_power}.get(operation)
        if function is None:
            function = checked_mod
        return scope.scalar(
            lambda first, second: function(first, second, address), read(left), read(right)
        )
    if operation in ("MIN", "MAX", "MOD"):
        function = {"MIN": min, "MAX": max, "MOD": lambda a, b: a % b}[operation]
        return scope.scalar(function, *map(read, args))
    if operation == "negate":
        value = scope.np.negative(read(args[0]))
        scope.array_operations += int(value.ndim > 0)
        return value if value.ndim else value.item()
    if operation in ("SUM", "SUMPRODUCT", "product"):
        sign = "*" if operation == "product" else "+"
        values = iter(map(read, args))
        value = 0.0 if operation == "SUMPRODUCT" else next(values)
        for term in values:
            value = scope.binary(sign, value, term)
        return value
    return scope.binary(operation, *map(read, args))


def run_batch(selectors, *, research_variant=None, stats=None, memory_bytes=None, block_rows=256):
    """Return selector result rows in request order, using the opt-in numeric research variant."""
    if research_variant is not None:
        work = numpy_options(research_variant, block_rows, stats)
        if stats is not None:
            stats["numpy"] = work
    else:
        work = None
        if isinstance(stats, dict):
            stats.pop("numpy", None)
    with _ARRAY_LOCK, TemporaryFile(buffering=SELECTOR_BUFFER_BYTES) as spool:
        count, staged = stage_selector_requests(selectors, spool, *_NUMPY_SELECTOR_BOUNDS)
        row_bytes, scalar_work = selector_buffers(len(_NUMPY_STEPS), len(TARGETS))
        pending = count * (row_bytes + 32) + selector_allocator_slack()
        decision = require_memory(
            memory_budget(
                memory_snapshot(),
                memory_bytes=memory_bytes,
                pending_bytes=pending,
                minimum_bytes=scalar_work,
            ),
            "selector materialized result",
        )

        def scalar(rows, scope):
            if scope is not None:
                return list(scope.ordered_rows(rows))
            results = []
            for selector in rows:
                row = calculate(selector)
                if not all(map(math.isfinite, row)):
                    raise ValueError("non-finite output")
                results.append(row)
            return results

        np = None
        capacity = block_rows
        if work is not None:
            reason = "small_batch" if count < 2 else None
            if reason is None:
                fixed = _NUMPY_TABLE_BYTES + scalar_work
                lane_bytes = _NUMPY_LANE_BYTES + 2 * row_bytes
                np, capacity, decision, reason = numpy_admission(
                    memory_snapshot,
                    memory_budget,
                    require_memory,
                    memory_bytes,
                    pending,
                    lane_bytes,
                    min(block_rows, count),
                    scalar_minimum_bytes=scalar_work,
                    scalar_stage="selector materialized result",
                    fixed_bytes=fixed,
                )
            work["resource_budget"] = decision
            if reason is not None:
                numpy_fallback(work, reason, count)
            else:
                work["numpy_version"] = np.__version__

        scalar_scope = nullcontext()
        if _NUMPY_VERIFIED:
            # Reserve the already promised results in addition to the normal cache and working set.
            array_reserve = 0 if np is None else _NUMPY_TABLE_BYTES + capacity * lane_bytes
            scalar_scope = batch(memory_bytes=memory_bytes, _pending_bytes=pending + array_reserve)
        with scalar_scope as fallback:
            if np is None:
                return scalar(staged, fallback)
            tables = {name: np.asarray(data) for name, data in _NUMPY_TABLES.items()}
            results = []
            for requests in numpy_blocks(staged, capacity):
                try:
                    scope = ArrayBlock(np, len(requests))
                    inputs = scope.pack(requests)
                    slots = []
                    with np.errstate(all="ignore"):
                        for expression in _NUMPY_STEPS:
                            slots.append(
                                _numpy_selector_expression(expression, scope, inputs, slots, tables)
                            )
                        outputs = [
                            _numpy_selector_expression(expr, scope, inputs, slots, tables)
                            for expr in _NUMPY_OUTPUTS
                        ]
                    if not scope.array_operations:
                        raise ArrayUnsupported("no_array_operation")
                    rows = list(
                        map(list, zip(*(scope.column(col) for col in outputs), strict=True))
                    )
                except ArrayUnsupported as exc:
                    fault, reason = isinstance(exc, ArrayFault), str(exc)
                except (ArithmeticError, ValueError):
                    # The scalar helpers use the exact original error text. Replay in case order.
                    fault, reason = True, "active_scalar_error"
                else:
                    numpy_completed(work, scope)
                    results.extend(rows)
                    continue
                numpy_fallback(work, reason, len(requests), active_fault=fault)
                numpy_scalar_admission(
                    memory_snapshot,
                    memory_budget,
                    require_memory,
                    memory_bytes,
                    pending,
                    scalar_work,
                    "selector materialized result",
                )
                results.extend(scalar(requests, fallback))
                if fault and research_variant == "numpy-required":
                    raise ArrayUnsupported(f"NumPy research variant rejected: {reason}")
            return results
