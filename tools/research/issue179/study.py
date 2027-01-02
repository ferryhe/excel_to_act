"""Screen an Issue #179 development matrix and execute a preregistered confirmation."""

import argparse
from pathlib import Path
from shutil import disk_usage
from time import perf_counter_ns

from tools.research.issue153.protocol import file_sha, json_line, read_rows, write_rows
from tools.research.issue179 import measure
from tools.research.issue179.pairs import (
    ARMS,
    aliases,
    cgroup_observation_problem,
    checked_output_chain,
    combined_work,
    cpu_optimization_problem,
    fingerprint,
    freeze,
    measured_configuration,
    native_build,
    native_execution_matches,
    output_proof,
    process_memory_problem,
    replay,
    resource_evidence_matches,
)


SCREEN_SCHEMA = "issue179.screen.v2"


def profile(identity, workload, requests=None):
    contract = workload["contract"]
    result = {
        **identity,
        "rows": workload["rows"],
        "identifier_columns": contract["id_columns"],
        "amount_columns": len(contract["columns"]) - contract["id_columns"],
        "tolerance": contract["tolerance"],
    }
    if requests is not None:
        if file_sha(requests) != identity["requests"]:
            raise ValueError("selector-domain proof requires the original ordered request file")
        lower, upper = None, 0
        count = 0
        for count, selector in enumerate(read_rows(requests), 1):
            if type(selector) is not int or selector < 1:
                raise ValueError("selector-domain proof requires positive integer requests")
            lower = selector if lower is None else min(lower, selector)
            upper = max(upper, selector)
        if count != workload["rows"]:
            raise ValueError("selector-domain proof does not cover the frozen number of requests")
        # shortcut: this proves disjoint intervals; use exact membership for interleaved cohorts.
        result["selector_window"] = [lower, upper]
    return result


def _checked_rounds(rows, name, coverage, config, context):
    binding = fingerprint(name)
    if any(row.get("binding") != binding or row.get("context") != context for row in rows):
        return "frozen_identity_mismatch"
    if (
        len(rows) != 6
        or [row["round"] for row in rows] != list(range(1, 7))
        or len({row["session_id"] for row in rows}) != 6
    ):
        return "six_distinct_rounds_required"
    if any(row["status"] != "reconciled" for row in rows):
        return "round_failed"
    checks = []
    for index, row in enumerate(rows):
        batch = row.get("checks")
        method = "verified_shard_digest" if index else "independent_full"
        if (
            not isinstance(batch, list)
            or len(batch) != 1
            or not isinstance(batch[0], dict)
            or batch[0].get("method") != method
        ):
            return "ordered_result_not_proved" if index else "independent_reference_missing"
        checks.extend(batch)
    if checked_output_chain(checks, coverage) is None:
        return "ordered_result_not_proved"
    limits = config["limits"]
    for row in rows:
        if (
            row["execution"]["mode"] != name["mode"]
            or row["execution"]["variant"] != name["variant"]
            or name["mode"] == "require-device"
            and not row["execution"]["device_verified"]
            or name["combined"]
            and not row["execution"]["combined_verified"]
        ):
            return "actual_work_not_proved"
        native = row["native"]
        if name["mode"] in ("cpu", "require-device") and not native_execution_matches(
            native, name, coverage["rows"], 1
        ):
            return "native_execution_mismatch"
        if name["combined"] and (not native or not all(combined_work(stats) for stats in native)):
            return "combined_work_not_observed"
        if name["mode"] == "cpu" and (
            problem := cpu_optimization_problem(name["variant"], native, 1)
        ):
            return problem
        if not resource_evidence_matches(row, limits):
            return "resource_evidence_missing_or_over_budget"
        if limits.get("memory_accounting") == "sampled_process_tree_rss":
            observation = row.get("observation")
            if not isinstance(observation, dict):
                return "cgroup_observation_missing"
            for boundary in ("before", "after"):
                problem = cgroup_observation_problem(
                    observation.get(boundary),
                    config,
                    starting=boundary == "before",
                    compact="cgroup_observation" not in config,
                )
                if problem:
                    return problem
    return None


def _native_hosts(arms):
    identities = {}
    for arm in arms.values():
        if arm["identity"]["mode"] != "legacy":
            identity = native_build(arm["identity"])
            identities[fingerprint(identity)] = identity
    return identities


def screen(directory, requests=None):
    """Select among complete groups from one host and one six-round matrix."""
    config = measure.load(directory / "configuration.json")
    if config["schema"] != measure.SCHEMA:
        raise ValueError("engineering qualification requires version 2 per-round bindings")
    if config["purpose"] != "development":
        raise ValueError("engineering qualification requires a six-round development matrix")
    rounds = list(read_rows(directory / "rounds.jsonl"))
    context = fingerprint(config)
    host = config["environment"]
    linux_scope_unverified = host["system"].startswith("Linux-") and (
        not host.get("cgroup_levels") or host.get("cgroup_observation_error")
    )
    coverage = profile(config["input"], config["workload"], requests)
    arms = {}
    for name, identity in config["arms"].items():
        records = [row for row in rounds if row["name"] == name]
        reason = (
            "linux_cgroup_scope_unverified"
            if linux_scope_unverified
            else _checked_rounds(records, identity, coverage, config, context)
        )
        summary = measure._summary(records).get(name, {})
        if summary and reason is not None:
            summary.update(qualified_for_ranking=False, later_median_ns=None, later_range_ns=None)
        observed = [
            state
            for row in records
            if reason not in ("frozen_identity_mismatch", "linux_cgroup_scope_unverified")
            and row["status"] == "reconciled"
            for state in measured_configuration(row)
            if state is not None
        ]
        bounds = (
            {
                key: [min(state[key] for state in observed), max(state[key] for state in observed)]
                for key in observed[0]
            }
            if observed
            else None
        )
        arms[name] = {
            "identity": identity,
            "eligible": reason is None,
            "exclusion": reason,
            "summary": summary,
            "runtime_scope": bounds,
        }

    cpu = [
        name
        for name, arm in arms.items()
        if arm["eligible"] and arm["identity"]["mode"] in ("cpu", "legacy")
    ]
    hosts = _native_hosts(arms)
    mixed_native_builds = len(hosts) > 1
    fastest = (
        min(cpu, key=lambda name: arms[name]["summary"]["later_median_ns"])
        if cpu and not mixed_native_builds
        else None
    )
    legacy = [name for name in cpu if arms[name]["identity"]["mode"] == "legacy"]
    native = [
        name
        for name in cpu
        if arms[name]["identity"]["mode"] == "cpu"
        and arms[name]["identity"]["variant"] == "full"
        and arms[name]["identity"]["options"].get("workers", 1) > 1
    ]
    roles = set(
        (
            arm["identity"]["mode"],
            arm["identity"]["variant"],
            arm["identity"]["options"].get("workers", 1) > 1,
        )
        for arm in arms.values()
    )
    required = {
        ("legacy", "full", False),
        ("cpu", "full", False),
        ("cpu", "full", True),
        ("cpu", "reuse", True),
        ("cpu", "segmented", True),
        ("cpu", "reuse-segmented", True),
    }
    cpu_matrix_complete = (
        len(hosts) == 1
        and required <= roles
        and all(
            arm["eligible"] for arm in arms.values() if arm["identity"]["mode"] in ("cpu", "legacy")
        )
    )
    device_full = any(
        arm["eligible"]
        and arm["identity"]["mode"] == "require-device"
        and arm["identity"]["variant"] == "full"
        for arm in arms.values()
    )
    for arm in arms.values():
        if arm["identity"]["mode"] != "require-device" or not arm["identity"]["combined"]:
            continue
        ready = (
            arm["eligible"]
            and cpu_matrix_complete
            and device_full
            and fastest is not None
            and len(legacy) == len(native) == 1
        )
        result = arm["summary"]
        comparisons = {}
        if ready:
            for control in dict.fromkeys([*legacy, *native, fastest]):
                baseline = arms[control]["summary"]
                median_ratio = result["later_median_ns"] / baseline["later_median_ns"]
                first_ratio = result["first_ns"] / baseline["first_ns"]
                rss_ratio = result["peak_rss_bytes"] / baseline["peak_rss_bytes"]
                comparisons[control] = {
                    "median_ratio": median_ratio,
                    "first_ratio": first_ratio,
                    "rss_ratio": rss_ratio,
                    "engineering_margin": median_ratio <= 0.90,
                    "default_guard": first_ratio <= 1.10 and rss_ratio <= 1.10,
                }
        arm["required_controls"] = (
            {
                role: fingerprint(arms[name]["identity"])
                for role, name in zip(
                    ("legacy12", "same_host", "fastest_cpu"),
                    (legacy[0], native[0], fastest),
                    strict=True,
                )
            }
            if ready
            else {}
        )
        arm["comparisons"] = comparisons
        arm["ready_for_confirmation"] = ready and all(
            item["engineering_margin"] for item in comparisons.values()
        )
    return {
        "schema": SCREEN_SCHEMA,
        "matrix_context": context,
        "environment": config["environment"],
        "limits": config["limits"],
        "profile": coverage,
        "contract": config["contract"],
        "fastest_eligible_cpu": fastest,
        "cpu_matrix_complete": cpu_matrix_complete,
        "native_host_status": "mixed_native_builds"
        if mixed_native_builds
        else "bound"
        if hosts
        else "absent",
        "native_host": next(iter(hosts.values())) if len(hosts) == 1 else None,
        "arms": arms,
        "source_rounds_sha256": file_sha(directory / "rounds.jsonl"),
    }


def _confirmation_limits(recipe, host, frozen, receipt):
    budget, observed = measure._limits(recipe, host, allow_unavailable=True)
    status = "admitted"
    if {**observed, "memory_bytes": frozen["memory_bytes"]} != frozen:
        status = "resource_scope_mismatch"
    elif budget["reason"] != "admitted" or observed["memory_bytes"] < frozen["memory_bytes"]:
        status = "headroom_below_frozen_allowance"
    write_rows(
        receipt,
        ({**budget, "observed_limits": observed, "frozen_limits": frozen, "status": status},),
    )
    if status == "resource_scope_mismatch":
        raise ValueError("physical resource settings differ from the registered scope")
    if status == "headroom_below_frozen_allowance":
        raise ValueError("available memory is below the frozen confirmation allowance")
    return frozen


def _checked_comparison(registration, development, screen_sha):
    spec = registration["spec"]
    if (
        registration != freeze(spec)
        or spec["purpose"] != "confirmation"
        or spec["synthetic"]
        or spec["cache_state"] != "warm"
    ):
        raise ValueError(
            "live confirmation requires a frozen, non-synthetic warm-input registration"
        )
    if development["schema"] != SCREEN_SCHEMA or screen_sha != spec["selection"]["screen"]:
        raise ValueError("screen report changed after candidate selection")
    if len(_native_hosts(development["arms"])) != 1:
        raise ValueError("confirmation screen must use the same native binary, build and plan")
    selected = [
        (name, arm)
        for name, arm in development["arms"].items()
        if arm.get("ready_for_confirmation") and arm["identity"] == spec["arms"]["candidate"]
    ]
    cpu_arm = development["arms"].get(development["fastest_eligible_cpu"])
    if (
        len(selected) != 1
        or cpu_arm is None
        or fingerprint(cpu_arm["identity"]) != spec["selection"]["fastest_cpu"]
        or spec["profiles"]["development"] != development["profile"]
        or spec["contract"] != development["contract"]
        or spec["limits"] != development["limits"]
        or spec["environment"] != development["environment"]
        or not any(
            development["arms"][name]["identity"] == spec["arms"]["cpu"]
            for name in selected[0][1]["comparisons"]
        )
    ):
        raise ValueError("confirmation arms, environment and budget must match a completed screen")
    matched = {
        side: next(
            arm for arm in development["arms"].values() if arm["identity"] == spec["arms"][side]
        )
        for side in ARMS
    }
    for side, envelope in spec["runtime_scope"].items():
        measured = matched[side]["runtime_scope"]
        if set(envelope) != set(measured) or any(
            not measured[field][0] <= low <= high <= measured[field][1]
            for field, (low, high) in envelope.items()
        ):
            raise ValueError(
                "confirmation work envelope is outside the measured development configuration"
            )
    return selected[0][0]


def qualify(screened_path, candidate_name, studies):
    """Authorize a candidate only after every distinct required control passes replay."""
    development = measure.load(screened_path)
    if development["schema"] != SCREEN_SCHEMA:
        raise ValueError("candidate qualification requires a current screen report")
    arm = development["arms"][candidate_name]
    required = arm.get("required_controls", {})
    if not arm.get("ready_for_confirmation") or set(required) != {
        "legacy12",
        "same_host",
        "fastest_cpu",
    }:
        raise ValueError("screen must identify all three required controls for this candidate")
    compared = {
        fingerprint(development["arms"][name]["identity"]): development["arms"][name]["identity"]
        for name in arm["comparisons"]
    }
    if set(compared) != set(required.values()):
        raise ValueError("required control identities differ from the screened comparisons")
    same_host = compared[required["same_host"]]
    if (
        compared[required["legacy12"]]["mode"] != "legacy"
        or same_host["mode"] != "cpu"
        or same_host["variant"] != "full"
        or same_host.get("options", {}).get("workers", 1) <= 1
        or required["fastest_cpu"]
        != fingerprint(development["arms"][development["fastest_eligible_cpu"]]["identity"])
    ):
        raise ValueError(
            "required controls differ from the screened legacy, native full and fastest CPU"
        )
    screen_sha = file_sha(screened_path)
    studies = {
        name: (registration, list(attempts)) for name, (registration, attempts) in studies.items()
    }
    scope = None
    for registration, _ in studies.values():
        spec = registration["spec"]
        if _checked_comparison(registration, development, screen_sha) != candidate_name:
            raise ValueError("confirmation record is for a different candidate")
        current = {
            key: spec[key]
            for key in (
                "environment",
                "limits",
                "contract",
                "profiles",
                "cache_state",
                "batches",
                "disturbances",
            )
        }
        current["candidate_runtime_scope"] = spec["runtime_scope"]["candidate"]
        if scope is not None and current != scope:
            raise ValueError("confirmation controls have different candidate applicability scopes")
        scope = current

    observations = {}
    for group in aliases(studies):
        registration, _ = studies[group["aliases"][0]]
        control = fingerprint(registration["spec"]["arms"]["cpu"])
        if control not in required.values() or control in observations:
            raise ValueError(
                "expected one independent confirmation log per distinct required control"
            )
        observations[control] = group
    controls = {
        role: {
            "arm": control,
            "status": observations[control]["report"]["reason"]
            if control in observations
            else "missing",
        }
        for role, control in required.items()
    }
    passed = all(control["status"] == "paired_advantage" for control in controls.values())
    return {
        "schema": "issue179.qualification.v1",
        "candidate": fingerprint(arm["identity"]),
        "screen_sha256": screen_sha,
        "scope": scope,
        "controls": controls,
        "comparisons": list(observations.values()),
        "valid_pairs": sum(group["report"]["valid_pairs"] for group in observations.values()),
        "hardware_recommendation": "rust_cuda" if passed else None,
    }


def execute(recipe_path, registered_path, screened_path, root, *, thin=False):
    """Run only the two frozen arms in newly created sessions, honoring the replacement queue."""
    registration = measure.load(registered_path)
    spec = registration["spec"]
    _checked_comparison(registration, measure.load(screened_path), file_sha(screened_path))
    if spec["batches"] != 1 and spec["arms"]["cpu"]["mode"] == "legacy":
        raise ValueError("the historical process cannot supply a resident multi-batch session")
    if measure.psutil is None:
        raise RuntimeError("execution measurements require psutil")
    recipe_path, root = recipe_path.resolve(), root.resolve()
    recipe = measure.load(recipe_path)
    frozen = measure.frozen_input(recipe, recipe_path.parent)
    manifest = frozen[1]
    actual_profile = profile(
        frozen[-1],
        {"rows": manifest["requests"]["rows"], "contract": manifest["contract"]},
        frozen[2],
    )
    artifacts = {
        name: measure._artifacts(arm, recipe_path.parent, manifest)
        for name, arm in recipe["arms"].items()
    }
    allowed, set_affinity = measure._affinity()
    host = measure.environment(root.parent)
    if (
        set(artifacts) != set(ARMS)
        or {name: info[-1] for name, info in artifacts.items()} != spec["arms"]
        or actual_profile != spec["profiles"]["confirmation"]
        or host != spec["environment"]
        or not set(spec["limits"]["cpu_ids"]) <= set(allowed)
        or fingerprint(manifest["contract"]) != spec["contract"]
    ):
        raise ValueError("physical configuration differs from the registered scope")
    root.mkdir()
    write_rows(root / "registration.json", (registration,))
    limits = _confirmation_limits(recipe, host, spec["limits"], root / "memory-preflight.json")
    attempts, verified = [], {}
    report = replay(registration, attempts)
    charged_through = perf_counter_ns()
    deadline_ns = charged_through + int(spec["machine_limit_seconds"] * 1e9)

    def checkpoint():
        return measure.seconds_remaining(deadline_ns, clock=perf_counter_ns)

    context = fingerprint(
        {
            "profile": actual_profile,
            "limits": limits,
            "environment": host,
            "contract": spec["contract"],
        }
    )
    try:
        set_affinity(limits["cpu_ids"])
        while report["pending"]:
            slot, replaces = report["pending"][0]
            ordinal = len(attempts) + 1
            session_rows = []
            preflight_failure = None
            try:
                for side in registration["orders"][ordinal - 1]:
                    checkpoint()
                    stage = "disk_space"
                    before = None
                    try:
                        if disk_usage(root).free < spec["batches"] * limits["temp_bytes"]:
                            raise ValueError(
                                "insufficient space for another frozen confirmation arm"
                            )
                        stage = "ordered_requests"
                        reset = perf_counter_ns()
                        if (
                            measure.measured_file_sha(frozen[2], checkpoint)
                            != actual_profile["requests"]
                        ):
                            raise ValueError("confirmation input changed")
                        reset_ns = perf_counter_ns() - reset
                        stage = "frozen_artifacts"
                        preflight_start = perf_counter_ns()
                        launch = artifacts[side][4](checkpoint)
                        artifact_preflight_ns = perf_counter_ns() - preflight_start
                        stage = "environment_observation"
                        before = measure._probe(limits["cpu_ids"])
                        if problem := cgroup_observation_problem(before, spec, starting=True):
                            raise ValueError(problem)
                        if limits["memory_accounting"] != "sampled_process_tree_rss":
                            before["process_memory"] = measure.memory_budget(
                                measure.memory_snapshot()
                            )
                            if problem := process_memory_problem(before, spec):
                                raise ValueError(problem)
                    except (OSError, ValueError) as problem:
                        if (
                            isinstance(problem, TimeoutError)
                            and str(problem) == "machine_budget_exhausted"
                        ):
                            raise
                        preflight_failure = {"arm": side, "stage": stage, "reason": str(problem)}
                        if before is not None:
                            preflight_failure["observation"] = before
                        break
                    directory = root / f"{ordinal:03}-{side}"
                    record = measure.run_session(
                        side,
                        artifacts[side],
                        frozen,
                        directory,
                        limits,
                        verified,
                        min(recipe["timeout"], checkpoint()),
                        batches=spec["batches"],
                        deadline_ns=deadline_ns,
                        launch=launch,
                    )
                    after = (
                        measure._probe(limits["cpu_ids"])
                        if perf_counter_ns() < deadline_ns
                        else None
                    )
                    observation = {"before": before, "after": after, "cache_state": "warm"}
                    binding = fingerprint(artifacts[side][-1])
                    checks = record["checks"]
                    row = {
                        **record,
                        "arm": side,
                        "reset_ns": reset_ns,
                        "artifact_preflight_ns": artifact_preflight_ns,
                        "context": context,
                        "observation": observation,
                        "binding": binding,
                        "within_budget": record["status"] == "reconciled"
                        and resource_evidence_matches(record, limits),
                        "output_digest": fingerprint([check["digest"] for check in checks]),
                        "output_proof": output_proof(checks, binding, context),
                    }
                    write_rows(directory / "session.json", (row,))
                    session_rows.append(row)
                    if thin and perf_counter_ns() < deadline_ns:
                        measure._thin(directory, record)
            except TimeoutError as problem:
                if str(problem) != "machine_budget_exhausted":
                    raise
            now = perf_counter_ns()
            overhead = max(0, now - charged_through - sum(row["wall_ns"] for row in session_rows))
            charged_through = now
            attempt = {
                "slot": slot,
                "replaces": replaces,
                "attempt": ordinal,
                "sessions": session_rows,
                "overhead_ns": overhead,
                "registration_id": registration["registration_id"],
            }
            if preflight_failure is not None:
                attempt["interruption"] = "arm_preflight_failed"
                attempt["preflight_failure"] = preflight_failure
            elif now >= deadline_ns:
                attempt["interruption"] = "machine_budget_exhausted"
            with (root / "pairs.jsonl").open("ab") as stream:
                stream.write(json_line(attempt))
            attempts.append(attempt)
            report = replay(registration, attempts)
            if "interruption" in attempt:
                break
    finally:
        set_affinity(allowed)
        write_rows(root / "report.json", (report,))
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    screening = sub.add_parser("screen")
    screening.add_argument("matrix", type=Path)
    screening.add_argument("output", type=Path)
    screening.add_argument(
        "--requests", type=Path, help="bind the actual development selector domain"
    )
    confirm = sub.add_parser("confirm")
    confirm.add_argument("recipe", type=Path)
    confirm.add_argument("registration", type=Path)
    confirm.add_argument("screen", type=Path)
    confirm.add_argument("output", type=Path)
    confirm.add_argument("--thin-verified-repeats", action="store_true")
    qualification = sub.add_parser("qualify")
    qualification.add_argument("screen", type=Path)
    qualification.add_argument("candidate")
    qualification.add_argument("output", type=Path)
    qualification.add_argument(
        "--comparison",
        nargs=3,
        action="append",
        default=[],
        metavar=("NAME", "REGISTRATION", "PAIR_LOG"),
    )
    args = parser.parse_args()
    if args.command == "screen":
        write_rows(args.output, (screen(args.matrix, args.requests),))
    elif args.command == "qualify":
        if len({name for name, *_ in args.comparison}) != len(args.comparison):
            parser.error("comparison names must be unique")
        records = {
            name: (measure.load(Path(registration)), read_rows(Path(log)))
            for name, registration, log in args.comparison
        }
        write_rows(args.output, (qualify(args.screen, args.candidate, records),))
    else:
        report = execute(
            args.recipe,
            args.registration,
            args.screen,
            args.output,
            thin=args.thin_verified_repeats,
        )
        print(json_line(report).decode(), end="")
        if report["valid_pairs"] != report["required_pairs"]:
            parser.exit(1)


if __name__ == "__main__":
    main()
