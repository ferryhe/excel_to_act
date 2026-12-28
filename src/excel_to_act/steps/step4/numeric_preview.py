"""Read-only, typed comparison against the pinned Formualizer numeric API."""

from datetime import date
from math import isfinite

from excel_to_act import __version__, formualizer_engine as native
from excel_to_act.steps.step3.calculation import ExcelError, _json_value, _matches_value


def preview_result():
    return {"schema_version": "step4.numeric_preview.v1", "tool": "step4.discover", "status": "blocked",
            "mode": "numeric_only", "trace_authority": "python",
            "requested_engine": "formualizer", "requested_version": native.PIN,
            "engine": None, "engine_version": None, "fallback": False}


def _native_value(value):
    if isinstance(value, list):
        return [_native_value(cell) for cell in value]
    if isinstance(value, dict) and value.get("type") == "Error":
        code = native.ERROR_KINDS[value["kind"]]
        if code == "#N/IMPL!":
            raise NotImplementedError("Formualizer returned #N/IMPL! for an approved target")
        return ExcelError(code)
    if (value is None or isinstance(value, (bool, int, str, date))
            or isinstance(value, float) and isfinite(value)):
        return value
    raise ValueError(f"Formualizer returned an unsupported {type(value).__name__} value")


def _equal(actual, expected):
    if isinstance(actual, list) or isinstance(expected, list):
        return (isinstance(actual, list) and isinstance(expected, list) and len(actual) == len(expected)
                and all(_equal(a, b) for a, b in zip(actual, expected, strict=True)))
    if type(actual) is type(expected) or type(actual) in (int, float) and type(expected) in (int, float):
        return _matches_value(_json_value(actual), _json_value(expected), abs_tol=1e-10, rel_tol=1e-9)
    return False


def compare_targets(source, target_values, preview_targets, external_overrides, sheet_names):
    targets = {key: {"selector": record["selector"], "python": record["value"]}
               for key, record in target_values.items()}
    try:
        positions = {}
        for reference, _ in preview_targets.values():
            if reference is None:
                raise NotImplementedError("Formualizer preview needs cell or range targets")
            sheet = sheet_names[reference.sheet.casefold()]
            for row in range(reference.min_row, reference.max_row + 1):
                for col in range(reference.min_col, reference.max_col + 1):
                    position = (sheet, row, col)
                    positions[position] = position
        book = native.load(native.probe(), source)
        for address, record in external_overrides.items():
            sheet, row, col = native.position(address)
            value = record["value"]
            if isinstance(value, dict):
                value = {"type": "Error", "kind": value["excel_error"]}
            book.set_value(sheet_names[sheet.casefold()], row, col, value)
        values, _ = native.evaluate(book, "targets", positions)
        if len(values) != len(positions):
            raise native.MissingTargets("Formualizer did not return every approved target cell")
        values = {key: _native_value(value) for key, value in values.items()}
    except Exception as exc:
        return {"status": "fallback", "engine": "python", "engine_version": __version__,
                "fallback": True, "reason": str(exc) or type(exc).__name__, "targets": targets}

    matched = True
    for key, (reference, expected) in preview_targets.items():
        sheet = sheet_names[reference.sheet.casefold()]
        rows = [[values[sheet, row, col] for col in range(reference.min_col, reference.max_col + 1)]
                for row in range(reference.min_row, reference.max_row + 1)]
        actual = rows[0][0] if reference.single else rows
        agrees = _equal(actual, expected)
        matched = matched and agrees
        targets[key].update(formualizer=_json_value(actual), matches=agrees)
    return {"status": "match" if matched else "mismatch", "engine": "formualizer",
            "engine_version": native.PIN, "targets": targets}
