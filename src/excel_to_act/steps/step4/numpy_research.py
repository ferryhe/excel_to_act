"""Small, detached NumPy runtime for independent requests."""

from importlib.util import find_spec
from itertools import islice
from threading import Lock
import sys


NUMPY_REQUIREMENT = "numpy>=2.3.3"
NUMPY_VARIANT_VERSION = "step5.python_numpy_research.v1"
_ARRAY_LOCK = Lock()
_INT_LIMIT = 2**53
_BINARY_UFUNCS = {
    "+": "add",
    "-": "subtract",
    "*": "multiply",
    "/": "true_divide",
    "==": "equal",
    "!=": "not_equal",
    "<": "less",
    "<=": "less_equal",
    ">": "greater",
    ">=": "greater_equal",
}


class ArrayUnsupported(ValueError):
    """The block has no equivalent implementation in the numeric subset."""


class ArrayFault(ArrayUnsupported):
    """An active calculation needs the original scalar error and evaluation order."""


def numpy_options(variant, block_rows, stats):
    if variant not in ("numpy", "numpy-required"):
        raise ValueError("research_variant must be 'numpy' or 'numpy-required'")
    if type(block_rows) is not int or not 2 <= block_rows <= 4096:
        raise ValueError("NumPy block_rows must be an integer in [2, 4096]")
    if stats is not None and not isinstance(stats, dict):
        raise ValueError("batch stats must be a dictionary")
    return {
        "version": NUMPY_VARIANT_VERSION,
        "variant": variant,
        "numpy_version": None,
        "array_rows": 0,
        "blocks": 0,
        "block_rows": [],
        "array_operations": 0,
        "scalar_operations": 0,
        "branch_rows": 0,
        "index_reads": 0,
        "fallback_rows": 0,
        "fallback_reasons": {},
    }


def numpy_dependency(np):
    if np is None:
        try:
            import numpy as np
        except ImportError as exc:
            raise ArrayUnsupported("numpy_unavailable") from exc
    if np.lib.NumpyVersion(np.__version__) < "2.3.3":
        raise ArrayUnsupported("numpy_version")
    return np


def numpy_fallback(stats, reason, rows, *, active_fault=False):
    if stats["variant"] == "numpy-required" and not active_fault:
        raise ArrayUnsupported(f"NumPy research variant rejected: {reason}")
    stats["fallback_rows"] += rows
    reasons = stats["fallback_reasons"]
    reasons[reason] = reasons.get(reason, 0) + rows


def numpy_blocks(requests, width):
    source = iter(requests)
    while items := list(islice(source, width)):
        yield items


def numpy_completed(stats, block):
    stats["array_rows"] += block.width
    stats["blocks"] += 1
    stats["block_rows"].append(block.width)
    for key in ("array_operations", "scalar_operations", "branch_rows", "index_reads"):
        stats[key] += getattr(block, key)


def _numpy_capacity(
    snapshot, budget, memory_bytes, pending_bytes, bytes_per_lane, width, fixed_bytes
):
    decision = budget(
        snapshot,
        memory_bytes=memory_bytes,
        pending_bytes=pending_bytes,
        minimum_bytes=fixed_bytes + bytes_per_lane,
    )
    if decision["reason"] != "admitted":
        return 0, decision
    return min(width, (decision["additional_bytes"] - fixed_bytes) // bytes_per_lane), decision


def numpy_scalar_admission(
    snapshot, budget, require, memory_bytes, pending_bytes, minimum_bytes, stage
):
    return require(
        budget(
            snapshot(),
            memory_bytes=memory_bytes,
            pending_bytes=pending_bytes,
            minimum_bytes=minimum_bytes,
        ),
        stage,
    )


def numpy_admission(
    snapshot,
    budget,
    require,
    memory_bytes,
    pending_bytes,
    bytes_per_lane,
    width,
    *,
    scalar_minimum_bytes,
    scalar_stage,
    fixed_bytes=0,
):
    initial = snapshot()
    module = sys.modules.get("numpy")
    loaded = None if getattr(getattr(module, "__spec__", None), "_initializing", False) else module
    linux_limited = sys.platform == "linux" and (
        memory_bytes is not None or "process_address_space" in initial["limits"]
    )
    if loaded is None and linux_limited:
        # A cold native import can reserve thread address space before it returns.
        reason = (
            "numpy_cold_import_requires_preload"
            if module is not None or find_spec("numpy") is not None
            else "numpy_unavailable"
        )
    else:
        reserve = 256 * 1024**2 if loaded is None else 0
        capacity, decision = _numpy_capacity(
            initial,
            budget,
            memory_bytes,
            pending_bytes,
            bytes_per_lane,
            width,
            fixed_bytes + reserve,
        )
        reason = "array_memory_budget"
        if capacity >= 2:
            try:
                np = numpy_dependency(loaded)
            except ArrayUnsupported as exc:
                reason = str(exc)
            else:
                if loaded is None:
                    capacity, decision = _numpy_capacity(
                        snapshot(),
                        budget,
                        memory_bytes,
                        pending_bytes,
                        bytes_per_lane,
                        width,
                        fixed_bytes,
                    )
                if capacity >= 2:
                    return np, capacity, decision, None

    # A failed import or capacity check cannot authorize scalar work against the earlier snapshot.
    decision = numpy_scalar_admission(
        snapshot, budget, require, memory_bytes, pending_bytes, scalar_minimum_bytes, scalar_stage
    )
    return None, 0, decision, reason


class ArrayBlock:
    def __init__(self, np, width):
        self.np, self.width = np, width
        self.active = None
        self.array_operations = self.scalar_operations = self.branch_rows = self.index_reads = 0

    @property
    def size(self):
        return self.width if self.active is None else len(self.active)

    def pack(self, values):
        kind = type(values[0])
        if kind not in (float, int, bool) or any(type(value) is not kind for value in values):
            raise ArrayUnsupported("numeric_type")
        if kind is int and max(map(abs, values)) > _INT_LIMIT:
            raise ArrayUnsupported("integer_precision")
        return self.finite(self.np.asarray(values))

    def finite(self, value):
        if not self.np.all(self.np.isfinite(value)):
            raise ArrayFault("nonfinite_numeric_result")
        return value

    def read(self, value):
        if isinstance(value, self.np.ndarray):
            return value if self.active is None else value[self.active]
        if type(value) not in (float, int, bool):
            raise ArrayUnsupported("numeric_value")
        if type(value) is int and abs(value) > _INT_LIMIT:
            raise ArrayUnsupported("integer_precision")
        return value

    def column(self, value):
        if isinstance(value, self.np.ndarray):
            if value.ndim != 1 or len(value) != self.width:
                raise ArrayUnsupported("result_shape")
            return value.tolist()
        return [self.read(value)] * self.width

    def binary(self, operation, left, right, *, excel=False):
        np = self.np
        function = _BINARY_UFUNCS.get(operation)
        if function is None:
            raise ArrayUnsupported("operator_" + operation)
        if operation in ("+", "-", "*", "/"):
            if excel:
                left, right = (
                    np.asarray(left, dtype=np.float64),
                    np.asarray(right, dtype=np.float64),
                )
            elif (
                operation == "*"
                and np.asarray(left).dtype.kind == np.asarray(right).dtype.kind == "i"
            ):
                if np.any(np.abs(left) * np.asarray(np.abs(right), dtype=np.float64) >= _INT_LIMIT):
                    raise ArrayUnsupported("integer_precision")
            if operation == "/" and np.any(np.asarray(right) == 0):
                raise ArrayFault("active_division_by_zero")
        result = getattr(np, function)(left, right)
        if result.dtype.kind == "i" and np.any(np.abs(result) > _INT_LIMIT):
            raise ArrayUnsupported("integer_precision")
        self.array_operations += int(result.ndim > 0)
        return self.finite(result) if result.ndim else self.finite(result).item()

    def scalar(self, function, *operands):
        # Keep scalar-only semantics such as decimal rounding and libm power in active lanes.
        if not any(isinstance(value, self.np.ndarray) for value in operands):
            self.scalar_operations += self.size
            return function(*operands)
        arrays = [self.np.broadcast_to(value, (self.size,)).tolist() for value in operands]
        self.scalar_operations += self.size
        return self.pack([function(*items) for items in zip(*arrays, strict=True)])

    def choose(self, condition, yes, no, record=None):
        np = self.np
        test = np.broadcast_to(condition, (self.size,)) != 0
        self.branch_rows += self.size
        if record is not None:
            record(self.active, test)
        if np.all(test):
            return yes()
        if not np.any(test):
            return no()
        parent = self.active
        lanes = np.arange(self.width) if parent is None else parent
        try:
            self.active = lanes[test]
            selected = yes()
            self.active = lanes[~test]
            rejected = no()
        finally:
            self.active = parent
        kind = np.asarray(selected).dtype
        if kind != np.asarray(rejected).dtype:
            raise ArrayUnsupported("mixed_branch_types")
        result = np.empty(len(lanes), dtype=kind)
        result[test], result[~test] = selected, rejected
        return result

    def index(self, table, row, column):
        np = self.np
        if np.any((row < 1) | (row >= table.shape[0] + 1)) or np.any(
            (column < 1) | (column >= table.shape[1] + 1)
        ):
            raise ArrayFault("active_index_out_of_bounds")
        result = table[np.asarray(row, dtype=np.intp) - 1, np.asarray(column, dtype=np.intp) - 1]
        indexed_lanes = result.size if result.ndim else 1
        self.index_reads += indexed_lanes
        self.array_operations += int(result.ndim > 0)
        return result if result.ndim else result.item()
