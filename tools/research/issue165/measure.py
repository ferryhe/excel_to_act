"""Run fresh and resident pairs with identical ordered inputs and resource budgets."""

from hashlib import sha256
import os
import platform
import signal
from statistics import median
import subprocess
from threading import Timer
from time import perf_counter_ns

from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION
from tools.research.issue153.protocol import Difference, file_sha, json_line
from tools.research.issue165.replay import (
    check_contract,
    checked_plan,
    math_environment,
    read_json,
    require_references,
    verify_attempt,
)


def _wait_for_process(command, log, timeout, *, env=None):
    started = perf_counter_ns()
    expired = False
    with subprocess.Popen(command, stdout=log, stderr=log, env=env) as process:

        def stop():
            nonlocal expired
            if process.poll() is None:
                expired = True
                process.kill()

        remaining = max(0, timeout - (perf_counter_ns() - started) / 1e9)
        timer = Timer(remaining, stop)
        timer.start()
        try:
            # The timed wait path in subprocess polls, which distorts short cold trials.
            code = process.wait()
            elapsed = perf_counter_ns() - started
        except BaseException:
            process.kill()
            raise
        finally:
            timer.cancel()
            timer.join()
    return code, elapsed, expired and code == -signal.SIGKILL


def _summarize(records, mode, name):
    first, following = [], []
    for row in records:
        if row["scope"] == mode and row["arm"] == name:
            duration = row["wall_ns"] if mode == "cold" else row["execution"]["api_ns"]
            (first if row["round"] == 1 else following).append(duration)
    if not first:
        return None
    return {"first_ns": first[0], "session_first_ns": first, "following_count": len(following),
            "following_median_ns": median(following) if following else None,
            "following_range_ns": [min(following), max(following)] if following else None}


def _frozen_failure(frozen):
    changed, errors = [], {}
    for path, expected in frozen.items():
        try:
            if file_sha(path) != expected:
                changed.append(str(path))
        except OSError as error:
            changed.append(str(path))
            errors[str(path)] = {"error": type(error).__name__, "errno": error.errno, "message": str(error)}
    if changed:
        return {"reason": "requests_or_reference_changed", "paths": changed, "read_errors": errors}
    return None


def _retain_failed_execution(attempt, record):
    complete, quarantine = attempt / "complete", attempt / "quarantine"
    try:
        if complete.is_dir():
            complete.rename(quarantine)
        receipt = quarantine / "stats.json" if quarantine.is_dir() else attempt / "failure.json"
        if receipt.is_file():
            record["execution"] = read_json(receipt)
    except (OSError, ValueError) as error:
        record["failure"]["retention_error"] = str(error)


def run_pairs(bundle, binary, root, requests, contract, references, *, cpu_ids,
              memory_bytes=None, temp_bytes, candidate_mode="require-device", baseline_variant="full",
              candidate_variant="full", rounds=6, resident_rounds=6, resident_sessions=1, timeout=1800):
    """Keep every attempted sample. Only summarize timing when both arms reconcile."""
    require_references(references)
    if not hasattr(os, "sched_getaffinity"):
        raise ValueError("paired trials require Linux CPU affinity")
    if (min(rounds, resident_rounds, resident_sessions, temp_bytes, timeout) <= 0
            or memory_bytes is not None and memory_bytes <= 0):
        raise ValueError("expected positive sampling and resource parameters")
    cpu_ids = sorted(set(cpu_ids))
    if not cpu_ids or not set(cpu_ids) <= os.sched_getaffinity(0):
        raise ValueError("choose CPU IDs from the current process affinity")
    bundle, binary = bundle.resolve(), binary.resolve()
    plan = checked_plan(bundle)
    check_contract(contract, plan)
    build = read_json(binary.with_suffix(".build.json"))
    if build["plan_sha256"] != file_sha(bundle / "plan.json") or build["binary_sha256"] != file_sha(binary):
        raise ValueError("selector binary and plan must match the compilation receipt")
    automatic_memory = memory_bytes is None
    arms = {
        "baseline": ("cpu", baseline_variant),
        "candidate": (candidate_mode, candidate_variant),
    }
    for mode, variant in arms.values():
        if variant not in plan["variants"].get(mode, ()):
            raise ValueError(f"variant {variant} is excluded for {mode}")
    frozen = {path: file_sha(path) for path in [requests, *references.values()]}
    root.mkdir()
    config = {
        "schema_version": "issue165.paired_native.v1", "purpose": "engineering_experiment",
        "build": build, "platform": platform.platform(), "affinity": cpu_ids,
        "requested_device_budget": 1 if candidate_mode == "require-device" else 0,
        "cpu_budget": len(cpu_ids), "memory_peak_budget_bytes": memory_bytes,
        "temporary_bytes_per_attempt": temp_bytes,
        "request_sha256": frozen[requests], "reference_sha256": {name: frozen[path] for name, path in references.items()},
        "contract_sha256": sha256(json_line(contract)).hexdigest(), "output_contract": contract,
        "cold_rounds": rounds, "resident_rounds": resident_rounds,
        "resident_sessions": resident_sessions, "timeout_seconds": timeout, "arms": arms,
        "cold_boundary": "start to exit with complete staging and publication",
        "resident_boundary": "preflight to successful row file sync; receipt and publication excluded",
        "readback_boundary": "after process exit; excluded from cold and resident times",
        "vram_measurement": "controlled GPU buffers and global workspace; driver and context peak unobserved",
    }
    (root / "comparison.json").write_bytes(json_line(config))
    records = []

    def session(scope, arm, index, repeats):
        mode, variant = arms[arm]
        directory = root / f"{scope}-{index}-{arm}"
        command = ["taskset", "-c", ",".join(map(str, cpu_ids)), str(binary), mode, variant,
                   str(directory), str(repeats), str(temp_bytes), str(requests.resolve())]
        log = directory.with_suffix(".log")
        launch_error = None
        with log.open("xb") as stream:
            try:
                launch = {"env": math_environment(bundle, binary)} if "cpu_math" in plan else {}
                exit_status, wall, expired = _wait_for_process(command, stream, timeout, **launch)
            except (OSError, ValueError) as error:
                exit_status, wall, expired = None, None, False
                launch_error = str(error)
                stream.write(f"{launch_error}\n".encode())
        frozen_failure = _frozen_failure(frozen)
        for i in range(1, repeats + 1):
            attempt = directory / str(i)
            record = {"scope": scope, "arm": arm, "round": index if scope == "cold" else i,
                      "session": index, "wall_ns": wall if scope == "cold" else None, "session_wall_ns": wall,
                      "status": "failed", "exit_status": exit_status, "timed_out": expired, "log": log.name,
                      "attempt": attempt.relative_to(root).as_posix()}
            if launch_error is not None:
                record["failure"] = {"reason": "launch_error", "message": launch_error}
            elif frozen_failure is not None:
                record["failure"] = frozen_failure.copy()
                _retain_failed_execution(attempt, record)
            elif (attempt / "failure.json").exists():
                record["failure"] = read_json(attempt / "failure.json")
            elif (attempt / "complete").exists():
                try:
                    record.update(
                        verify_attempt(
                            bundle,
                            attempt,
                            requests,
                            contract,
                            references,
                            frozen=frozen,
                            binary=binary,
                        )
                    )
                    execution = record["execution"]
                    peak = execution.get("peak_rss_bytes")
                    observed = execution["cpu_affinity"]
                    budget = execution.get("resource_budget")
                    if automatic_memory and (not isinstance(budget, dict)
                            or budget.get("version") != BUDGET_VERSION or budget.get("reason") != "admitted"
                            or budget.get("unit") != "bytes" or budget.get("accounting") != "process_address_space"
                            or not isinstance(budget.get("scope_limits"), dict) or "user" in budget["scope_limits"]
                            or type(budget.get("effective_bytes")) is not int or budget["effective_bytes"] < 0):
                        record["failure"] = {"reason": "automatic_memory_budget_unverified"}
                    elif ((not automatic_memory and (type(peak) is not int or not 0 <= peak <= memory_bytes))
                            or _expand_cpus(observed) != cpu_ids):
                        record["failure"] = {"reason": "resource_budget", "peak_rss_bytes": peak,
                                             "observed_affinity": observed}
                    elif exit_status != 0:
                        record["failure"] = {"reason": "timeout" if expired else "process_exit"}
                    else:
                        if automatic_memory:
                            effective = budget["effective_bytes"]
                            address_peak = execution.get("peak_address_space_bytes")
                            if type(address_peak) is not int or address_peak < 0:
                                address_peak = None
                            record["memory_assessment"] = {
                                "kind": "controlled_work_forecast", "accounting": "process_address_space",
                                "effective_bytes": effective, "observed_peak_bytes": address_peak,
                                "peak_minus_effective_bytes": (address_peak - effective
                                                               if address_peak is not None else None),
                            }
                        record["status"] = "reconciled"
                except Difference as error:
                    record["failure"] = {"reason": "first_difference", **error.detail}
                    _retain_failed_execution(attempt, record)
            else:
                record["failure"] = {"reason": "timeout" if expired else "missing_attempt"}
            with (root / "rounds.jsonl").open("ab") as stream:
                stream.write(json_line(record))
            records.append(record)

    for i in range(1, rounds + 1):
        order = arms if i % 2 else reversed(arms)
        for arm in order:
            session("cold", arm, i, 1)
    for i in range(1, resident_sessions + 1):
        order = arms if i % 2 else reversed(arms)
        for arm in order:
            session("resident", arm, i, resident_rounds)
    passed = all(row["status"] == "reconciled" for row in records)
    report = {"all_reconciled": passed,
              "all_reconciled_within_budget": None if automatic_memory else passed,
              "failed_attempts": sum(row["status"] != "reconciled" for row in records),
              "timings": {scope: {arm: _summarize(records, scope, arm) for arm in arms}
                          for scope in ("cold", "resident")} if passed else None,
              "gpu_selection_qualified": False}
    (root / "report.json").write_bytes(json_line(report))
    return report


def _expand_cpus(cpus):
    result = []
    for segment in (cpus or "").split(","):
        if segment:
            start, _, finish = segment.partition("-")
            result.extend(range(int(start), int(finish or start) + 1))
    return sorted(result)
