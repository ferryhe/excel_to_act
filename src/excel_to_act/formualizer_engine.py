"""Native, opt-in Formualizer workbook calls shared by discovery previews and research benchmarks."""

from importlib import import_module
from importlib.metadata import PackageNotFoundError, version
from itertools import starmap
import platform
import sys
from time import perf_counter

from openpyxl.utils.cell import coordinate_to_tuple


PIN = "0.18.0"
MODES = ("full", "targets")
ERROR_KINDS = {"Null": "#NULL!", "Div": "#DIV/0!", "Value": "#VALUE!", "Ref": "#REF!",
               "Name": "#NAME?", "Num": "#NUM!", "Na": "#N/A", "Spill": "#SPILL!", "Calc": "#CALC!",
               "Circ": "#CIRC!", "Error": "#ERROR!", "NImpl": "#N/IMPL!", "Cancelled": "#CANCELLED!"}


class Unavailable(NotImplementedError):
    """The pinned native workbook API cannot be used in this environment."""


class PinUnavailable(Unavailable):
    """The pinned release is absent or a different version is installed."""


class Rejected(OSError):
    """The native loader refused the workbook."""


class MissingTargets(ValueError):
    """The native result list does not cover the requested targets."""


def probe():
    system, machine = platform.system(), platform.machine().lower()
    supported = {"Windows": {"amd64", "x86_64"}, "Linux": {"x86_64", "aarch64"},
                 "Darwin": {"x86_64", "arm64"}}
    if (sys.implementation.name != "cpython" or sys.maxsize <= 2**32
            or machine not in supported.get(system, ())):
        raise Unavailable(f"No supported Formualizer {PIN} native wheel for {system} {machine} or this Python ABI")
    try:
        installed = version("formualizer")
    except PackageNotFoundError as exc:
        raise PinUnavailable(f"Formualizer {PIN} native wheel is not installed") from exc
    if installed != PIN:
        raise PinUnavailable(f"Requires Formualizer {PIN}, found {installed}")
    try:
        workbook = getattr(import_module("formualizer"), "Workbook", None)
    except (ImportError, OSError) as exc:
        raise Unavailable(f"Formualizer {PIN} native wheel could not load on {system} {machine}: {exc}") from exc
    methods = ("from_path", "set_values", "evaluate_all", "get_value", "evaluate_cells")
    missing = [name for name in methods if not callable(getattr(workbook, name, None))]
    if not hasattr(workbook, "sheet_names"):
        missing.append("sheet_names")
    if missing:
        raise Unavailable(f"Formualizer {PIN} Workbook is missing native members: {', '.join(missing)}")
    return workbook


def load(workbook_type, path):
    try:
        return workbook_type.from_path(str(path), backend="native")
    except OSError as exc:
        raise Rejected(str(exc)) from exc


def position(address):
    sheet, cell = address.rsplit("!", 1)
    return sheet, *coordinate_to_tuple(cell)


def evaluate(workbook, mode, targets, edits=()):
    if mode not in MODES:
        raise ValueError(f"Unknown Formualizer mode: {mode}")
    edits = list(edits)
    start = perf_counter()
    if edits:
        # set_values writes a dense rectangle. Only write cells supplied by the case.
        sheet, row, col = edits[0][0]
        width = max(address[2] for address, _ in edits) - col + 1
        if len(edits) % width or any(address != (sheet, row + i // width, col + i % width)
                                     for i, (address, _) in enumerate(edits)):
            raise NotImplementedError("Formualizer batch inputs must be one contiguous row-major rectangle")
        values = [value for _, value in edits]
        workbook.set_values(sheet, row, col, [values[i:i + width] for i in range(0, len(values), width)])
    edited = perf_counter()
    if mode == "full":
        workbook.evaluate_all()
        calculated = perf_counter()
        results = starmap(workbook.get_value, targets.values())
    else:
        results = workbook.evaluate_cells(list(targets.values()))
        calculated = perf_counter()
        if len(results) != len(targets):
            raise MissingTargets(f"evaluate_cells returned {len(results)} values for {len(targets)} targets")
    outputs = {}
    sheets = None
    for (key, address), value in zip(targets.items(), results, strict=True):
        if value is None:
            # The wheel returns None for both a real blank and an absent sheet.
            if sheets is None:
                sheets = set(workbook.sheet_names)
            if address[0] not in sheets:
                continue
        outputs[key] = value
    return outputs, {"edit_seconds": edited - start, "compute_api_seconds": calculated - edited,
                     "read_seconds": perf_counter() - calculated,
                     "set_values_calls": int(bool(edits)), "evaluate_all_calls": int(mode == "full"),
                     "evaluate_cells_calls": int(mode == "targets"),
                     "get_value_calls": len(targets) if mode == "full" else 0,
                     "sheet_names_calls": int(sheets is not None)}
