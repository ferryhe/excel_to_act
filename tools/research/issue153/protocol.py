"""Ordered output checks shared by the local Issue #153 experiments."""

from collections.abc import Iterable
from hashlib import file_digest, sha256
from itertools import zip_longest
import json
import math


def _diagnostic_value(value):
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    if isinstance(value, dict):
        return {key: _diagnostic_value(item) for key, item in value.items()}
    if isinstance(value, list):
        return [_diagnostic_value(item) for item in value]
    if isinstance(value, tuple):
        return tuple(map(_diagnostic_value, value))
    return value


class Difference(ValueError):
    """First discrepant position, field and value in a frozen comparison."""

    def __init__(self, position, field, expected, actual):
        self.detail = {"position": position, "field": field,
                       "expected": _diagnostic_value(expected), "actual": _diagnostic_value(actual)}
        super().__init__(f"position {position}, {field}: expected {expected!r}, got {actual!r}")


def file_sha(path):
    with path.open("rb") as stream:
        return file_digest(stream, "sha256").hexdigest()


def json_line(value):
    return (json.dumps(value, ensure_ascii=False, separators=(",", ":"), allow_nan=False) + "\n").encode()


def write_rows(path, rows):
    with path.open("xb") as stream:
        for row in rows:
            stream.write(json_line(row))


def read_rows(path, *, digest=None):
    with path.open("rb") as stream:
        for position, line in enumerate(stream, 1):
            if digest is not None:
                digest.update(line)
            try:
                yield json.loads(line)
            except (ValueError, UnicodeError) as exc:
                raise Difference(position, "JSON row", "one JSON value", str(exc)) from exc


def select_policies(policies, scenarios, count) -> Iterable[int]:
    """Select the same leading policies from every scenario segment, in source order."""
    if any(type(n) is not int for n in (policies, scenarios, count)) or not (
            0 < count <= policies and scenarios > 0):
        raise ValueError("require 0 < sample count <= policies and at least one scenario")
    for scenario in range(scenarios):
        yield from range(scenario * policies + 1, scenario * policies + count + 1)


def _finite(value):
    try:
        return type(value) in (int, float) and math.isfinite(value)
    except OverflowError:
        return False


def compare_selector(actual, reference, order, contract, columns, *, project_ids=None):
    """Check each column and row in order, consuming only the current row."""
    names = contract["columns"]
    if list(columns) != names:
        raise Difference(0, "columns", names, list(columns))
    missing = object()
    count, maximum = 0, 0.0
    fingerprint = sha256()
    for position, (row, expected, selector) in enumerate(
            zip_longest(actual, reference, order, fillvalue=missing), 1):
        if any(value is missing for value in (row, expected, selector)):
            raise Difference(position, "rows", "one output and reference per request",
                             {"output": row is not missing, "reference": expected is not missing,
                              "request": selector is not missing})
        if not isinstance(row, list) or len(row) != len(names):
            raise Difference(position, "metric/identifier column count", len(names),
                             len(row) if isinstance(row, list) else type(row).__name__)
        if not isinstance(expected, (list, tuple)) or len(expected) != len(names):
            raise Difference(position, "reference columns", names, expected)
        if project_ids is not None:
            identifiers = tuple(project_ids(selector))
            observed = tuple(expected[:contract["id_columns"]])
            if observed != identifiers:
                raise Difference(position, "reference identifiers", identifiers, observed)
        elif contract["id_columns"] == 2:
            policy, scenario = (selector - 1) % contract["policies"] + 1, (
                selector - 1) // contract["policies"] + 1
            if not 1 <= scenario <= contract["scenarios"] or expected[:2] not in (
                    [policy, scenario], (policy, scenario)):
                raise Difference(position, "reference policy_id/scenario_id",
                                 [policy, scenario], expected[:2])
        elif expected[0] != selector:
            raise Difference(position, names[0], selector, expected[0])
        for index, (value, expected_value) in enumerate(zip(row, expected, strict=True)):
            name = names[index]
            if not _finite(value) or not _finite(expected_value):
                raise Difference(position, f"finite metric/identifier {name}",
                                 str(expected_value), str(value))
            if index < contract["id_columns"]:
                if value != expected_value:
                    raise Difference(position, name, expected_value, value)
                continue
            error = abs(value - expected_value)
            if error > contract["tolerance"]:
                raise Difference(position, f"metric {name}", expected_value, value)
            maximum = max(maximum, error)
            count += 1
        fingerprint.update(json_line(row))
    return {"checked": count, "maximum_absolute_error": maximum,
            "canonical_sha256": fingerprint.hexdigest()}


def compare_modular(actual, reference, order, contract):
    """Reconcile model cells, logical coordinates, errors, branches and supplied inputs."""
    missing = object()
    rows, count, maximum = 0, 0, 0.0

    def equal(left, right, path, values=False):
        nonlocal maximum
        label = ".".join(map(str, path))
        if isinstance(right, dict) and isinstance(left, dict):
            keys = list(right)
            if (set(left) != set(right)
                    or label in {"cells", "targets", "calculated_variables"} and list(left) != keys):
                raise Difference(rows, label, keys, list(left))
            for key in keys:
                equal(left[key], right[key], (*path, key), values or key == "value")
        elif isinstance(right, list) and isinstance(left, list):
            if len(left) != len(right):
                raise Difference(rows, label, len(right), len(left))
            for index, (a, b) in enumerate(zip(left, right, strict=True)):
                equal(a, b, (*path, index), values)
        elif values and _finite(left) and _finite(right):
            error = abs(left - right)
            maximum = max(maximum, error)
            if not math.isclose(left, right, abs_tol=contract["tolerance"], rel_tol=contract["tolerance"]):
                raise Difference(rows, label, right, left)
        elif type(left) is not type(right) or left != right:
            raise Difference(rows, label, right, left)

    for rows, (row, expected, request) in enumerate(
            zip_longest(actual, reference, order, fillvalue=missing), 1):
        if any(value is missing for value in (row, expected, request)):
            raise Difference(rows, "rows", "one output and reference per request",
                             {"output": row is not missing, "reference": expected is not missing,
                              "request": request is not missing})
        if not isinstance(row, dict) or row.get("case_id") != request["case_id"]:
            raise Difference(rows, "case_id", request["case_id"],
                             row.get("case_id") if isinstance(row, dict) else type(row).__name__)
        if list(expected["targets"]) != contract["targets"]:
            raise Difference(rows, "reference.targets", contract["targets"], list(expected["targets"]))
        for key, value in expected.items():
            if key not in row:
                raise Difference(rows, key, "present in full evidence", "missing")
            equal(row[key], value, (key,), key in {"cells", "targets"})
        count += len(expected["cells"])
    return {"checked": count, "maximum_absolute_error": maximum}


def validate_rounds(rows, context, scope, sides=("baseline", "candidate")):
    expected_count = len(sides) * 6
    if len(rows) > expected_count:
        raise Difference(0, f"{scope} round count", expected_count, len(rows))
    seen = {"baseline": [], "candidate": []}
    for position, row in enumerate(rows, 1):
        side = sides[(position - 1) % len(sides)]
        iteration = (position - 1) // len(sides) + 1
        if (row.get("side"), row.get("round"), row.get("scope")) != (side, iteration, scope):
            raise Difference(position, "round order", [side, iteration, scope],
                             [row.get("side"), row.get("round"), row.get("scope")])
        for field, value in context.items():
            if row.get("context", {}).get(field) != value:
                raise Difference(position, field, value, row.get("context", {}).get(field))
        if row.get("returncode") != 0:
            raise Difference(position, "returncode", 0, row.get("returncode"))
        timing = row.get("host_seconds")
        if not _finite(timing) or timing <= 0:
            raise Difference(position, "host_seconds", "positive finite", timing)
        pid = row.get("pid")
        preceding = seen["baseline"] + seen["candidate"]
        valid_pid = (pid not in preceding if scope == "cold" or iteration == 1
                     else pid == seen[side][0])
        if type(pid) is not int or pid <= 0 or not valid_pid:
            raise Difference(position, "fresh process" if scope == "cold" else "resident process",
                             "observed PID matching scope", pid)
        seen[side].append(pid)
        _validate_execution(row.get("execution", {}), position)
    if len(rows) != expected_count:
        raise Difference(0, f"{scope} round count", expected_count, len(rows))


def _validate_execution(run, position):
    fields = ("requested", "actual", "host_runtime", "processes", "device_rows",
              "device_targets", "failures", "driver", "shards")
    missing = [key for key in fields if key not in run]
    if missing:
        raise Difference(position, "execution fields", list(fields), missing)
    if type(run["processes"]) is not int or run["processes"] < 1 or run["failures"] != 0:
        raise Difference(position, "processes/failures", "positive process count and no failure",
                         [run["processes"], run["failures"]])
    if (run["actual"] not in {"hybrid", "cpu"} or run["host_runtime"] not in {"python", "rust"}
            or run["requested"] not in {"cpu", "auto", "require-device"}):
        raise Difference(position, "execution route", "supported observed route", run)
    device = run["driver"]
    shards = [row for row in run["shards"] if row.get("device") == "cuda"]
    if run["actual"] == "cpu":
        if (run["device_rows"] != 0 or run["device_targets"] or device or shards
                or run["requested"] == "require-device"):
            raise Difference(position, "device evidence", "CPU only or an observed device route", run)
        return
    if (run["requested"] == "cpu" or not device or device.get("observer") != "cuda.bindings.driver"
            or not shards or not run["device_targets"] or run["device_rows"] <= 0):
        raise Difference(position, "device evidence", "successful independent driver observations", run)
    launches = sum(row["kernel_count"] for row in shards)
    successful = sum(row["synchronized_round_trips"] for row in shards)
    downloads = sum(row["device_to_host_calls"] for row in shards)
    if launches <= 0 or not launches == successful == downloads == device.get("launch") == (
            device.get("sync")) == device.get("download"):
        raise Difference(position, "synchronized CUDA executions", launches, [successful, downloads, device])
    rows = sum(shard["rows"] for shard in shards)
    targets = sorted({index for shard in shards for index in shard["device_targets"]})
    if (device.get("lanes") != rows or run["device_rows"] != rows or run["device_targets"] != targets
            or device.get("download_bytes") != sum(shard["device_to_host_bytes"] for shard in shards)):
        raise Difference(position, "device contribution", [rows, targets], run)
