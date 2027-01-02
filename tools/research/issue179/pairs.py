"""Freeze and replay same-platform Issue #179 comparisons using the #161 rule."""

import argparse
from collections import deque
from hashlib import sha256
import json
from math import isfinite
from pathlib import Path
from random import Random
from runpy import run_path
from statistics import median

from excel_to_act.steps.step4.resource_budget import memory_budget
from tools.research.issue153.protocol import json_line, read_rows, write_rows

SCHEMA = "issue179.comparison.v1"
PLACEMENT = Path(__file__).resolve().parents[1] / "actuarial-series" / "placement.py"
RULE = run_path(str(PLACEMENT))
ARMS = ("cpu", "candidate")
NATIVE_BUILD_FIELDS = ("binary", "build", "plan")


def fingerprint(value):
    return sha256(
        json.dumps(value, sort_keys=True, allow_nan=False, separators=(",", ":")).encode()
    ).hexdigest()


def native_build(arm):
    return {key: arm[key] for key in (*NATIVE_BUILD_FIELDS, "math") if key in arm}


def _digest(value):
    return (
        isinstance(value, str) and len(value) == 64 and all(c in "0123456789abcdef" for c in value)
    )


def _numeric(value):
    return type(value) in (int, float) and isfinite(value)


def freeze(spec):
    """Validate the design before the first sample and bind it to the original placement rule."""
    purpose = spec["purpose"]
    count = spec["pairs"]
    if (
        type(count) is not int
        or purpose not in ("development", "confirmation")
        or purpose == "development"
        and count != 6
        or purpose == "confirmation"
        and count < 30
    ):
        raise ValueError(
            "development uses six rounds; independent confirmation requires at least 30 pairs"
        )
    if set(spec["arms"]) != set(ARMS):
        raise ValueError("declare exactly one CPU and one candidate")
    for arm in spec["arms"].values():
        if not all(_digest(arm.get(key)) for key in NATIVE_BUILD_FIELDS):
            raise ValueError("bind each arm's binary, build and plan")
        if "math" in arm and not _digest(arm["math"]):
            raise ValueError("bind the measured math provider to its digest")
    if (
        spec["arms"]["cpu"].get("mode") not in ("cpu", "legacy")
        or purpose == "confirmation"
        and spec["arms"]["candidate"].get("mode") != "require-device"
    ):
        raise ValueError("confirmation compares an eligible CPU arm with a forced-device candidate")
    profiles = spec["profiles"]
    if set(profiles) != {"development", "confirmation", "scoring"}:
        raise ValueError(
            "declare development, independent confirmation and final scoring identities"
        )
    for profile in profiles.values():
        if profile is None:
            continue
        if (
            not all(_digest(profile.get(key)) for key in ("id", "requests", "reference"))
            or type(profile.get("rows")) is not int
            or profile["rows"] <= 0
            or type(profile.get("identifier_columns")) is not int
            or profile["identifier_columns"] < 0
            or type(profile.get("amount_columns")) is not int
            or profile["amount_columns"] <= 0
            or not _numeric(profile.get("tolerance"))
            or profile["tolerance"] < 0
        ):
            raise ValueError(
                "bind each input identity, output coverage, ordered request file and reference"
            )
    for key in ("id", "requests", "reference"):
        identities = [entry[key] for entry in profiles.values() if entry is not None]
        if len(set(identities)) != len(identities):
            raise ValueError(f"development, confirmation and scoring must have distinct {key}")
    if not profiles[purpose] or purpose == "confirmation" and not profiles["development"]:
        raise ValueError(
            "independent confirmation requires distinct development and confirmation inputs"
        )
    if not isinstance(spec.get("synthetic"), bool):
        raise ValueError("identify simulated versus hardware evidence")
    if purpose == "confirmation":
        if not spec["synthetic"]:
            candidate = spec["arms"]["candidate"]
            cpu = spec["arms"]["cpu"]
            if cpu["mode"] == "cpu" and native_build(cpu) != native_build(candidate):
                raise ValueError(
                    "same-host confirmation requires the same native binary, build and plan"
                )
            options = candidate.get("options", {})
            if (
                candidate.get("combined") is not True
                or candidate.get("variant") != "reuse-segmented"
                or options.get("layout") != "combined"
                or options.get("pipeline") is not True
            ):
                raise ValueError("live confirmation requires the explicit combined CUDA strategy")
            windows = []
            for profile in profiles.values():
                if profile is None:
                    continue
                window = profile.get("selector_window", [])
                if (
                    not isinstance(window, list)
                    or len(window) != 2
                    or any(type(value) is not int or value < 1 for value in window)
                    or window[0] > window[1]
                ):
                    raise ValueError("record verified bounds for each supplied input domain")
                windows.append(window)
            windows.sort()
            if any(left[1] >= right[0] for left, right in zip(windows, windows[1:])):
                raise ValueError("the supplied selector domains are not independently held out")
            estimate = spec.get("budget_plan", {})
            fields = (
                "cpu_session_seconds",
                "candidate_session_seconds",
                "pair_reset_and_check_seconds",
                "build_and_stage_seconds",
            )
            if not all(_numeric(estimate.get(field)) and estimate[field] >= 0 for field in fields):
                raise ValueError(
                    "record two complete-session estimates, reset/check and separate build costs"
                )
            planned = (count + spec["replacement_budget"]) * sum(
                estimate[field] for field in fields[:3]
            )
            if not 0 < planned <= spec["machine_limit_seconds"]:
                raise ValueError(
                    "fixed confirmation and replacement estimates exceed the machine budget"
                )
            scope = spec.get("runtime_scope", {})
            if set(scope) != set(ARMS):
                raise ValueError("freeze measured work envelopes of both confirmation arms")
            for side, envelope in scope.items():
                required_fields = (
                    {"processes"}
                    if spec["arms"][side]["mode"] == "legacy"
                    else {"workers", "block_rows", "in_flight", "cache_growth_bytes"}
                )
                if set(envelope) != required_fields or any(
                    not isinstance(bounds, list)
                    or len(bounds) != 2
                    or any(type(item) is not int or item < 0 for item in bounds)
                    or bounds[0] > bounds[1]
                    for bounds in envelope.values()
                ):
                    raise ValueError("invalid runtime envelope for confirmation arm")
        required = {"screen", "candidate", "fastest_cpu", "objective"}
        selection = spec["selection"]
        if (
            set(selection) != required
            or not all(_digest(selection[key]) for key in required - {"objective"})
            or selection["candidate"] != fingerprint(spec["arms"]["candidate"])
            or selection["objective"] != "typical_session"
        ):
            raise ValueError(
                "bind the completed screen, selected candidate, fastest CPU and primary objective"
            )
    limits = spec["limits"]
    if (
        not limits["cpu_ids"]
        or sorted(set(limits["cpu_ids"])) != limits["cpu_ids"]
        or any(type(cpu) is not int or cpu < 0 for cpu in limits["cpu_ids"])
        or any(
            type(limits[key]) is not int or limits[key] <= 0
            for key in ("memory_bytes", "temp_bytes")
        )
        or type(spec["batches"]) is not int
        or spec["batches"] < 1
    ):
        raise ValueError("freeze CPU affinity, memory, temporary bytes and the session batch count")
    if not _digest(spec["contract"]) or not all(
        spec["environment"].get(key) for key in ("host", "system", "filesystem")
    ):
        raise ValueError("bind the output contract, host, operating system and filesystem")
    disturbances = spec["disturbances"]
    if (
        not _numeric(disturbances["max_background_cpu_pct"])
        or not 0 <= disturbances["max_background_cpu_pct"] <= 100
        or type(disturbances["min_available_bytes"]) is not int
        or disturbances["min_available_bytes"] < 0
        or type(spec["replacement_budget"]) is not int
        or spec["replacement_budget"] < 0
        or type(spec["seed"]) is not int
        or not _numeric(spec["machine_limit_seconds"])
        or spec["machine_limit_seconds"] <= 0
    ):
        raise ValueError("freeze objective disturbances, replacement order and machine budget")
    if limits.get("memory_accounting") == "sampled_process_tree_rss":
        ceilings = _cgroup_ceilings(spec["environment"].get("cgroup_levels"))
        if not ceilings or min(ceilings.values()) != limits.get("cgroup_memory_max"):
            raise ValueError("freeze the effective cgroup members and memory ceilings")
    if spec["cache_state"] not in ("first-observed", "warm"):
        raise ValueError("declare how each session starts")
    random = Random(spec["seed"])
    orders = [
        list(
            ARMS
            if (random.randrange(2) if purpose == "confirmation" else index % 2 == 0)
            else ARMS[::-1]
        )
        for index in range(count + spec["replacement_budget"])
    ]
    policy = {
        "schema": SCHEMA,
        "spec": spec,
        "orders": orders,
        "placement_sha256": sha256(PLACEMENT.read_text(encoding="utf-8").encode()).hexdigest(),
    }
    return {**policy, "registration_id": fingerprint(policy)}


def _cgroup_ceilings(levels):
    ceilings = {}
    if not isinstance(levels, list):
        return ceilings
    for level in levels:
        if not isinstance(level, dict) or not isinstance(level.get("path"), str):
            return {}
        limit = level.get("memory_max")
        if limit not in (None, "max"):
            if not isinstance(limit, str) or not limit.isascii() or not limit.isdecimal():
                return {}
            ceilings[level["path"]] = int(limit)
    return ceilings


def cgroup_observation_problem(probe, spec, *, starting=False, compact=False):
    limits = spec["limits"]
    if limits.get("memory_accounting") != "sampled_process_tree_rss":
        return None
    if not isinstance(probe, dict) or probe.get("cgroup_observation_error", "absent") is not None:
        return "cgroup_observation_missing"
    levels = spec["environment"].get("cgroup_levels")
    ceilings = _cgroup_ceilings(levels)
    if not ceilings or min(ceilings.values()) != limits.get("cgroup_memory_max"):
        return "cgroup_scope_mismatch"
    used, member_used = probe.get("cgroup_used_bytes"), probe.get("cgroup_member_used_bytes")
    usage = probe.get("cgroup_memory_usage")
    if compact and len(levels) == 1 and not {"cgroup_levels", "cgroup_memory_usage"} & probe.keys():
        # Original development receipts kept both readings for a single bound cgroup.
        usage = {levels[0]["path"]: used}
    else:
        if not isinstance(probe.get("cgroup_levels"), list) or not isinstance(usage, dict):
            return "cgroup_observation_missing"
        if probe["cgroup_levels"] != levels:
            return "cgroup_scope_mismatch"
    if set(usage) != set(ceilings) or any(
        type(used) is not int or used < 0 for used in usage.values()
    ):
        return "cgroup_observation_missing"
    governing = min(ceilings, key=ceilings.get)
    if (
        type(used) is not int
        or used != usage[governing]
        or type(member_used) is not int
        or member_used < 0
    ):
        return "cgroup_observation_missing"
    if levels[0]["path"] in usage and member_used != usage[levels[0]["path"]]:
        return "cgroup_observation_missing"
    headroom = min(limit - usage[path] for path, limit in ceilings.items())
    if headroom < 0:
        return "cgroup_memory_limit_exceeded"
    minimum = spec.get("disturbances", {}).get("min_available_bytes", 0)
    if starting:
        minimum = max(minimum, limits["memory_bytes"])
    return "cgroup_headroom_below_floor" if headroom < minimum else None


def process_memory_problem(probe, spec):
    limits = spec["limits"]
    accounting = limits.get("memory_accounting")
    if (
        spec["synthetic"]
        or spec["purpose"] != "confirmation"
        or accounting == "sampled_process_tree_rss"
    ):
        return None
    receipt = probe.get("process_memory")
    if not isinstance(receipt, dict):
        return "process_memory_observation_missing"
    try:
        decision = memory_budget({**receipt, "limits": receipt["scope_limits"]})
    except (KeyError, TypeError, ValueError):
        return "process_memory_observation_invalid"
    if receipt != decision:
        return "process_memory_observation_invalid"
    if decision["reason"] != "admitted":
        return "process_memory_budget_unavailable"
    expected = {
        "sampled_process_tree_private_commit": "process_private_commit",
        "sampled_process_tree_address_space": "process_address_space",
    }.get(accounting)
    if decision["accounting"] != expected:
        return "process_memory_scope_mismatch"
    if decision["additional_bytes"] < limits["memory_bytes"]:
        return "process_memory_below_frozen_allowance"
    return None


def _observation(row, spec):
    observation = row.get("observation", {})
    if not isinstance(observation, dict):
        return "missing_environment_observation"
    if observation.get("cache_state") != spec["cache_state"]:
        return "cache_state_mismatch"
    before, after = observation.get("before"), observation.get("after")
    if not isinstance(before, dict) or not isinstance(after, dict):
        return "missing_environment_observation"
    if any(
        probe.get("background_cpu_ids") != spec["limits"]["cpu_ids"] for probe in (before, after)
    ):
        return "cpu_observation_scope_mismatch"
    keys = ("background_cpu_pct", "available_bytes")
    if any(not _numeric(probe.get(key)) for probe in (before, after) for key in keys):
        return "missing_environment_observation"
    if problem := process_memory_problem(before, spec):
        return problem
    limits = spec["disturbances"]
    cpu_disturbance = any(
        probe["background_cpu_pct"] > limits["max_background_cpu_pct"] for probe in (before, after)
    )
    memory_problems = (
        cgroup_observation_problem(before, spec, starting=True),
        cgroup_observation_problem(after, spec),
    )
    for problem in memory_problems:
        if problem and not (problem == "cgroup_headroom_below_floor" and cpu_disturbance):
            return problem
    if cpu_disturbance or before["available_bytes"] < limits["min_available_bytes"]:
        return "external_disturbance"
    if after["available_bytes"] < limits["min_available_bytes"]:
        return "host_memory_cause_unverified"
    return None


def output_proof(checks, binding, context):
    """Bind every ordered file's measurement to the arm and its frozen input and output scope."""
    proof = {"arm": binding, "context": context, "checks": checks}
    return {**proof, "id": fingerprint(proof)}


def checked_output_chain(checks, profile, expected=None):
    """Validate a complete receipt chain against one independent positional result."""
    for check in checks:
        if not isinstance(check, dict):
            return None
        full = check.get("method") == "independent_full"
        shards = check.get("shards")
        if (
            not isinstance(shards, list)
            or not shards
            or any(
                not isinstance(shard, dict)
                or not _digest(shard.get("sha256"))
                or type(shard.get("rows")) is not int
                or shard["rows"] <= 0
                for shard in shards
            )
            or sum(shard["rows"] for shard in shards) != profile["rows"]
            or type(check.get("bytes")) is not int
            or check["bytes"] <= 0
        ):
            return None
        if (
            check.get("digest")
            != fingerprint({key: check[key] for key in ("rows", "bytes", "shards")})
            or check.get("rows") != profile["rows"]
            or check.get("checked") != profile["rows"] * profile["amount_columns"]
            or check.get("identifiers_checked") != profile["rows"] * profile["identifier_columns"]
            or not _digest(check.get("canonical_sha256"))
            or not _numeric(check.get("maximum_absolute_error"))
            or not 0 <= check["maximum_absolute_error"] <= profile["tolerance"]
        ):
            return None
        observed = tuple(
            check[field]
            for field in (
                "digest",
                "rows",
                "checked",
                "identifiers_checked",
                "canonical_sha256",
                "maximum_absolute_error",
            )
        )
        if expected is None and full:
            expected = observed
        if observed != expected or not (full or check.get("method") == "verified_shard_digest"):
            return None
    return expected


def _check_output_proof(row, spec, verified):
    proof = row.get("output_proof")
    if not isinstance(proof, dict) or not isinstance(proof.get("checks"), list):
        return False
    checks = proof["checks"]
    if len(checks) != spec["batches"]:
        return False
    key = (row["binding"], row["context"])
    profile = spec["profiles"][spec["purpose"]]
    expected = checked_output_chain(checks, profile, verified.get(key))
    if (
        expected is None
        or proof != output_proof(checks, row["binding"], row["context"])
        or row.get("output_digest") != fingerprint([check["digest"] for check in checks])
    ):
        return False
    verified[key] = expected
    return True


def resource_evidence_matches(row, limits):
    for name in ("resources", "session_process_tree"):
        sample = row.get(name)
        if (
            not isinstance(sample, dict)
            or sample.get("observation_error", "missing") is not None
            or sample.get("affinity_matches") is not True
            or type(sample.get("accounted_bytes")) is not int
            or sample["accounted_bytes"] <= 0
        ):
            return False
    # The coordinator-inclusive tree is also sampled, with a separate reporting scope.
    return row["resources"]["accounted_bytes"] <= limits["memory_bytes"]


def measured_configuration(row):
    if row["execution"]["mode"] == "legacy":
        return [{"processes": row["processes_spawned"]}]
    return [
        state
        for stats in row["native"]
        for state in [
            stats["initial_config"],
            *(change["after"] for change in stats["adjustments"]),
        ]
    ]


def _inside_envelope(row, scope):
    try:
        configurations = measured_configuration(row)
        return bool(configurations) and all(
            low <= actual[key] <= high
            for actual in configurations
            for key, (low, high) in scope.items()
        )
    except (KeyError, TypeError):
        return False


def combined_work(stats):
    """Read the actual native counters for the five jointly exercised optimizations."""
    return (
        stats.get("variant") == "reuse-segmented"
        and stats.get("cache_hits", 0) > 0
        and stats.get("omitted_segment_periods", 0) > 0
        and stats.get("reordered_rows", 0) > 0
        and stats.get("layout") == "combined"
        and stats.get("pipeline_requested") is True
        and stats.get("rows", 0) > 0
        and stats.get("writeback_rows") == stats.get("written_rows") == stats["rows"]
        and stats.get("peak_in_flight", 0) > 1
    )


def cpu_optimization_problem(variant, native, batches):
    """Check the recorded CPU optimizations on every batch of a scored session."""
    required = []
    if variant in ("reuse", "reuse-segmented"):
        required.append(("cache_hits", "reuse"))
    if variant in ("segmented", "reuse-segmented"):
        required.append(("omitted_segment_periods", "truncation"))
    for field, name in required:
        if len(native) != batches or any(type(stats.get(field)) is not int for stats in native):
            return f"{name}_evidence_missing"
        if any(stats[field] <= 0 for stats in native):
            return f"{name}_not_observed"
    return None


def native_execution_matches(native, arm, rows, batches):
    """Check the recorded work on each native batch without requiring the generation directory."""
    if not isinstance(native, list) or len(native) != batches:
        return False
    mode = arm["mode"]
    device = mode == "require-device"
    for stats in native:
        if (
            not isinstance(stats, dict)
            or stats.get("requested") != mode
            or stats.get("variant") != arm["variant"]
            or stats.get("actual") != ("hybrid" if device else "cpu")
            or stats.get("processes") != 1
            or stats.get("failures") != 0
            or stats.get("fallbacks") != 0
            or rows <= 0
            or stats.get("rows") != rows
            or stats.get("written_rows") != rows
        ):
            return False
        counters = (
            "device_rows",
            "kernel_count",
            "synchronized_round_trips",
            "device_to_host_calls",
            "host_to_device_calls",
            "writeback_rows",
            "writeback_cells",
        )
        if not device:
            if (
                stats.get("device")
                or stats.get("device_targets") != []
                or any(stats.get(key) != 0 for key in counters)
            ):
                return False
            continue
        launches, targets = stats.get("kernel_count"), stats.get("device_targets")
        if (
            not isinstance(stats.get("device"), str)
            or not stats["device"]
            or not isinstance(targets, list)
            or not targets
            or type(launches) is not int
            or not 0 < launches <= rows
            or any(stats.get(key) != rows for key in ("device_rows", "writeback_rows"))
            or any(
                stats.get(key) != launches
                for key in (
                    "shards",
                    "synchronized_round_trips",
                    "device_to_host_calls",
                    "host_to_device_calls",
                )
            )
            or stats.get("writeback_cells") != rows * len(targets)
        ):
            return False
    return True


def _arm_result(row, spec, side, verified):
    if row["status"] != "reconciled":
        return f"{side}:{row.get('failure', 'execution_failed')}"
    if row.get("within_budget") is not True or (
        not spec["synthetic"] and not resource_evidence_matches(row, spec["limits"])
    ):
        return f"{side}:resource_budget"
    if not _check_output_proof(row, spec, verified):
        return f"{side}:summary_mismatch"
    execution = row.get("execution", {})
    if execution.get("batches") != spec["batches"]:
        return f"{side}:session_length"
    arm = spec["arms"][side]
    if execution.get("variant") != arm.get("variant") or execution.get("mode") != arm["mode"]:
        return f"{side}:actual_variant"
    if arm["mode"] == "require-device" and execution.get("device_verified") is not True:
        return f"{side}:device_contribution"
    if not spec["synthetic"] and spec["purpose"] == "confirmation" and arm["mode"] != "legacy":
        native = row.get("native", [])
        rows = spec["profiles"]["confirmation"]["rows"]
        if not native_execution_matches(native, arm, rows, spec["batches"]):
            reason = (
                "device_contribution"
                if arm["mode"] == "require-device"
                else "native_execution_mismatch"
            )
            return f"{side}:{reason}"
        if arm["mode"] == "cpu":
            if execution.get("device_verified") is not False:
                return f"{side}:native_execution_mismatch"
            if problem := cpu_optimization_problem(arm["variant"], native, spec["batches"]):
                return f"{side}:{problem}"
    if arm.get("combined", False):
        if execution.get("combined_verified") is not True:
            return f"{side}:combined_contribution"
        if not spec["synthetic"] and spec["purpose"] == "confirmation":
            native = row.get("native", [])
            if len(native) != spec["batches"] or not all(combined_work(stats) for stats in native):
                return f"{side}:combined_contribution"
    if (
        execution.get("configuration_in_scope") is not True
        or not spec["synthetic"]
        and spec["purpose"] == "confirmation"
        and not _inside_envelope(row, spec["runtime_scope"][side])
    ):
        return f"{side}:configuration_out_of_scope"
    adjustments = execution.get("adjustments")
    if (
        arm["mode"] == "legacy"
        and adjustments != "not_applicable"
        or arm["mode"] != "legacy"
        and not isinstance(adjustments, list)
    ):
        return f"{side}:adjustment_evidence_missing"
    if isinstance(adjustments, list) and any(
        adjustment.get("cause") not in ("external", "implementation") for adjustment in adjustments
    ):
        return f"{side}:adjustment_cause_unknown"
    return None


def replay(registration, attempts):
    """Replay an append-only pair log without adding samples or cherry-picking outcomes."""
    spec = registration["spec"]
    if registration != freeze(spec):
        raise ValueError("registration or placement rule changed")
    sessions, windows, excluded, accepted, failures = set(), [], [], [], []
    verified = {}
    queue = deque((slot, None) for slot in range(1, spec["pairs"] + 1))
    replacements = spec["replacement_budget"]
    charged = 0
    interrupted = False
    for ordinal, attempt in enumerate(attempts, 1):
        if interrupted or not queue or ordinal > len(registration["orders"]):
            raise ValueError("unregistered attempts cannot enter this comparison")
        slot, replaces = queue.popleft()
        order = registration["orders"][ordinal - 1]
        interruption = attempt.get("interruption")
        if interruption not in (None, "machine_budget_exhausted", "arm_preflight_failed"):
            raise ValueError("unknown comparison interruption")
        interrupted = interruption is not None
        observed_order = [row["arm"] for row in attempt["sessions"]]
        expected_order = order[: len(observed_order)] if interrupted else order
        preflight = attempt.get("preflight_failure")
        if interruption == "arm_preflight_failed" and (
            len(observed_order) >= len(order)
            or not isinstance(preflight, dict)
            or preflight.get("arm") != order[len(observed_order)]
            or preflight.get("stage")
            not in ("disk_space", "ordered_requests", "frozen_artifacts", "environment_observation")
            or not isinstance(preflight.get("reason"), str)
            or not preflight["reason"]
        ):
            raise ValueError(
                "preflight failure does not identify the next registered arm and reason"
            )
        if (
            attempt["slot"] != slot
            or attempt["replaces"] != replaces
            or attempt["attempt"] != ordinal
            or attempt["registration_id"] != registration["registration_id"]
            or observed_order != expected_order
        ):
            raise ValueError("attempt differs from the frozen order or replacement slot")
        by_arm, faults, disturbed = {}, [], []
        overhead = attempt.get("overhead_ns", 0)
        if type(overhead) is not int or overhead < 0:
            faults.append("invalid_overhead")
        else:
            charged += overhead
        if interruption:
            faults.append(interruption)
        if (
            charged >= spec["machine_limit_seconds"] * 1e9
            and "machine_budget_exhausted" not in faults
        ):
            faults.append("machine_budget_exhausted")
        for row in attempt["sessions"]:
            side = row["arm"]
            by_arm[side] = row
            if row["binding"] != fingerprint(spec["arms"][side]) or row["context"] != fingerprint(
                {
                    "profile": spec["profiles"][spec["purpose"]],
                    "limits": spec["limits"],
                    "environment": spec["environment"],
                    "contract": spec["contract"],
                }
            ):
                faults.append(f"{side}:frozen_identity_mismatch")
            if (
                not isinstance(row["session_id"], str)
                or not row["session_id"]
                or row["session_id"] in sessions
            ):
                faults.append(f"{side}:duplicate_session")
            sessions.add(row["session_id"])
            start, end, wall = row["start_ns"], row["end_ns"], row["wall_ns"]
            if (
                any(type(value) is not int for value in (start, end, wall))
                or start < 0
                or wall <= 0
                or end - start != wall
            ):
                faults.append(f"{side}:invalid_duration")
            else:
                if windows and start < windows[-1][1]:
                    faults.append(f"{side}:overlapping_or_out_of_order_session")
                windows.append((start, end))
                charged += wall
            result = _arm_result(row, spec, side, verified)
            observation = _observation(row, spec)
            adjustments = row.get("execution", {}).get("adjustments", [])
            independently_observed_adjustment = (
                observation == "external_disturbance"
                and isinstance(adjustments, list)
                and bool(adjustments)
                and all(change.get("cause") == "external" for change in adjustments)
            )
            if result and not (
                result.endswith(":configuration_out_of_scope") and independently_observed_adjustment
            ):
                faults.append(result)
            if observation == "external_disturbance":
                disturbed.append(side)
            elif observation:
                faults.append(f"{side}:{observation}")
            elif isinstance(row.get("execution", {}).get("adjustments"), list) and any(
                change.get("cause") == "external" for change in row["execution"]["adjustments"]
            ):
                faults.append(f"{side}:external_adjustment_without_observation")
        if (
            charged > spec["machine_limit_seconds"] * 1e9
            and "machine_budget_exhausted" not in faults
        ):
            faults.append("machine_budget_exhausted")
        if faults:
            failures.append(
                {
                    "attempt": ordinal,
                    "slot": slot,
                    "replaces": replaces,
                    "reasons": faults,
                    "external_observation": disturbed,
                    "executed_arms": observed_order,
                    **(
                        {"preflight_failure": preflight}
                        if interruption == "arm_preflight_failed"
                        else {}
                    ),
                }
            )
        elif disturbed:
            excluded.append(
                {
                    "attempt": ordinal,
                    "slot": slot,
                    "replaces": replaces,
                    "arms": disturbed,
                    "reason": "external_disturbance",
                }
            )
            if replacements:
                queue.append((slot, ordinal))
                replacements -= 1
        else:
            accepted.append(
                {
                    "slot": slot,
                    "attempt": ordinal,
                    "replaces": replaces,
                    "order": order,
                    "cpu_ns": by_arm["cpu"]["wall_ns"],
                    "candidate_ns": by_arm["candidate"]["wall_ns"],
                    "clock_ns": [
                        attempt["sessions"][0]["start_ns"],
                        attempt["sessions"][-1]["end_ns"],
                    ],
                    "observations": {side: row["observation"] for side, row in by_arm.items()},
                }
            )
    accepted.sort(key=lambda result: result["slot"])
    timings = tuple((row["cpu_ns"], row["candidate_ns"]) for row in accepted)
    ratios = [candidate / cpu for cpu, candidate in timings]
    selection, reason = None, "incomplete"
    if failures:
        reason = "invalid_evidence"
    elif len(accepted) == spec["pairs"]:
        if spec["purpose"] == "confirmation":
            selection, reason = RULE["recommend"](
                RULE["Evidence"](True, True, True, True, True, timings)
            )
        else:
            reason = "development_only"
    strata = {
        "/".join(order): [
            ratios[i] for i, row in enumerate(accepted) if row["order"] == list(order)
        ]
        for order in (ARMS, ARMS[::-1])
    }
    chronological = [
        row["candidate_ns"] / row["cpu_ns"]
        for row in sorted(accepted, key=lambda row: row["attempt"])
    ]
    halves = {
        "earlier": chronological[: len(ratios) // 2],
        "later": chronological[len(ratios) // 2 :],
    }
    tails = (
        {
            side: sorted(row[f"{side}_ns"] for row in accepted)[
                (95 * len(accepted) + 99) // 100 - 1
            ]
            for side in ARMS
        }
        if accepted
        else None
    )
    return {
        "schema": SCHEMA,
        "registration_id": registration["registration_id"],
        "reason": reason,
        "recommendation": selection,
        "hardware_recommendation": None,
        "synthetic": spec["synthetic"],
        "required_pairs": spec["pairs"],
        "valid_pairs": len(accepted),
        "pairs": accepted,
        "ratios": ratios,
        "order_strata": strata,
        "time_strata": halves,
        "sample_p95_ns": tails,
        "cumulative_ratio": sum(candidate for _, candidate in timings)
        / sum(cpu for cpu, _ in timings)
        if timings
        else None,
        "median": median(ratios) if ratios else None,
        "upper_95": RULE["upper_median"](ratios) if len(ratios) >= 5 else None,
        "excluded": excluded,
        "failures": failures,
        "charged_ns": charged,
        "pending": [] if interrupted else list(queue),
    }


def aliases(studies):
    """Deduplicate names only when both the frozen design and independent log are identical."""
    groups = {}
    cohort_sessions = set()
    for name, (registration, attempts) in studies.items():
        attempts = list(attempts)
        key = (registration["registration_id"], fingerprint(attempts))
        if key in groups:
            groups[key]["aliases"].append(name)
            continue
        ids = {row["session_id"] for pair in attempts for row in pair["sessions"]}
        if ids & cohort_sessions:
            raise ValueError("one or both arms were reused by a different comparison")
        cohort_sessions.update(ids)
        groups[key] = {"aliases": [name], "report": replay(registration, attempts)}
    return list(groups.values())


def _load(path):
    return json.loads(path.read_bytes())


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    register = sub.add_parser("freeze")
    register.add_argument("spec", type=Path)
    register.add_argument("registration", type=Path)
    review = sub.add_parser("replay")
    review.add_argument("registration", type=Path)
    review.add_argument("records", type=Path)
    args = parser.parse_args()
    if args.command == "freeze":
        write_rows(args.registration, (freeze(_load(args.spec)),))
    else:
        print(json_line(replay(_load(args.registration), read_rows(args.records))).decode(), end="")


if __name__ == "__main__":
    main()
