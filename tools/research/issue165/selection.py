"""Opt-in #161 selector decisions and isolated native runs."""

from dataclasses import dataclass, replace
from hashlib import sha256
import json
from pathlib import Path
import shutil
import subprocess
from time import perf_counter_ns

from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step4.execution_plan import constraint_digest
from excel_to_act.steps.step4.selection import Candidate, SelectionRequest, Timing, select_execution
from tools.research.issue153.protocol import file_sha, json_line
from tools.research.issue165.math_build import math_implementation
from tools.research.issue165.replay import (
    _read_selector,
    check_contract,
    checked_plan,
    read_json,
    verify_attempt,
)

VERIFICATION = "step5.selector_verification.v1"
PREFLIGHT = "step5.selector_preflight.v1"
RECEIPT = "step5.selection_execution.v1"
OBSERVATION = "step5.selector_observation.v1"
_OPTION_NAMES = {
    "workers",
    "block-rows",
    "in-flight",
    "cache-entries",
    "device-bytes",
    "device-ordinal",
    "layout",
    "pipeline",
}
_HARD_LIMITS = ("cpu_workers", "memory_bytes", "device_bytes", "device_ordinal", "temp_bytes")
_FEATURES = {
    "independent_axes",
    "repeat_ratio",
    "effective_length_distribution",
    "length_confidence",
    "sparsity",
    "aggregation_barriers",
}


@dataclass(frozen=True)
class Workload:
    """Inputs and pinned saved observations for one independently measured class."""

    requests: Path
    references: dict
    constraints: dict
    observations: dict
    environment: dict
    batches: int = 1
    cache_state: str = "warm"
    cpu_ids: list[int] | None = None


@dataclass
class _SessionStorage:
    root: Path
    limit: int | None
    retained: int = 0
    observed_peak: int = 0

    def refresh(self):
        self.retained = sum(path.stat().st_size for path in self.root.rglob("*") if path.is_file())
        self.observed_peak = max(self.observed_peak, self.retained)

    def room(self):
        free = shutil.disk_usage(self.root.parent).free
        return free if self.limit is None else min(free, max(0, self.limit - self.retained))

    def track_failure(self, attempt, stats, native_retained):
        if (observed := stats.get("observed_temp_bytes")) is not None:
            retained_attempt = sum(
                path.stat().st_size for path in attempt.rglob("*") if path.is_file()
            )
            self.observed_peak = max(
                self.observed_peak, native_retained - retained_attempt + observed
            )

    def record(self):
        self.refresh()
        return {
            "original_limit_bytes": self.limit,
            "retained_bytes": self.retained,
            "observed_peak_bytes": self.observed_peak,
        }


def _content(path):
    raw = path.read_bytes()
    return json.loads(raw), sha256(raw).hexdigest()


def _read_verified(path, digest):
    data, actual = _content(path)
    if actual != digest:
        raise ValueError("approved verification manifest changed")
    if (
        data.get("schema_version") != VERIFICATION
        or data.get("evidence_kind") != "independent_reconciliation"
    ):
        raise ValueError("expected independent research verification")
    return data


def _stamp(path):
    sample = path.stat()
    return sample.st_dev, sample.st_ino, sample.st_size, sample.st_mtime_ns, sample.st_ctime_ns


def _request_summary(path, lower, upper, *, paths=()):
    digest = sha256()
    count, minimum, maximum = 0, upper, lower
    with path.open("rb") as stream:
        for raw in iter(lambda: stream.readline(65), b""):
            digest.update(raw)
            count += 1
            number = _read_selector(raw)
            if number is None or not lower <= number <= upper:
                raise ValueError(f"invalid integer selector or outside plan bounds at row {count}")
            minimum, maximum = min(minimum, number), max(maximum, number)
    if count == 0:
        raise ValueError("empty selector batch")
    return {
        "sha256": digest.hexdigest(),
        "count": count,
        "selector_window": [minimum, maximum],
        "reference_sha256": {name: file_sha(path) for name, path in sorted(dict(paths).items())},
    }


def _options(candidate):
    options = candidate.options
    if not options.keys() <= _OPTION_NAMES:
        raise ValueError("unrecognized native selector option")
    if candidate.mode not in {"cpu", "require-device"}:
        raise ValueError("expected a concrete native selector mode")
    if candidate.mode == "cpu" and {"layout", "device-ordinal", "device-bytes"} & options.keys():
        raise ValueError("CPU candidate cannot specify a CUDA option")
    if candidate.layout != options.get("layout", "original"):
        raise ValueError("candidate layout differs from native option")
    items = []
    for name, value in sorted(options.items()):
        if name == "pipeline" and value is True:
            items.append("--pipeline")
        elif (
            name == "layout"
            and isinstance(value, str)
            or (
                name not in {"layout", "pipeline"}
                and type(value) is int
                and (value > 0 or value == 0 and name in {"cache-entries", "device-ordinal"})
            )
        ):
            items.extend((f"--{name}", str(value)))
        else:
            raise ValueError(f"invalid native option {name}")
    return items


def _effective_candidate(candidate, limits):
    options = candidate.options.copy()
    if (workers := limits["cpu_workers"]) is not None:
        if "workers" in options or options.get("pipeline"):
            options["workers"] = min(options.get("workers", workers), workers)
    if candidate.mode == "require-device" and (memory := limits["device_bytes"]) is not None:
        options["device-bytes"] = min(options.get("device-bytes", memory), memory)
    return replace(candidate, options=options)


def _probe_reason(task, candidate, evidence, probe):
    ordinal = task.constraints["device_ordinal"]
    if (
        candidate.mode == "require-device"
        and ordinal is not None
        and candidate.options.get("device-ordinal", 0) != ordinal
    ):
        return "device_ordinal_conflict"
    if probe and probe["reason"] == "admitted":
        if any(
            probe.get(field) != evidence.get(field) for field in ("device", "device_verification")
        ):
            return "device_identity_changed"
        if probe.get("active_kernel_sha256") != evidence.get("kernel"):
            return "kernel_identity_changed"
    return probe["reason"] if probe else None


def _observation_binding(task, candidate, environment):
    return {
        "schema_version": OBSERVATION,
        "variant": candidate.id,
        "package": task.binding,
        "requests": task.request_set_digest,
        "references": task.features["reference_sha256"],
        "environment": None if environment is None else constraint_digest(environment),
        "rows": task.features["rows"],
        "selector_window": task.features["selector_window"],
        "evidence": task.evidence,
        "output": task.output,
        "batches": task.batches,
        "build_state": task.build_state,
        "cache_state": task.cache_state,
        "limits": task.constraints,
        "launch_options": _effective_candidate(candidate, task.constraints).options,
    }


def _seal_observation(task, candidate, sample, environment):
    observation = sample | {
        "observation_binding": _observation_binding(task, candidate, environment)
    }
    return observation | {"observation_digest": constraint_digest(observation)}


class NativePackage:
    """Open one explicit package. Existing native trial entry points retain their defaults."""

    def __init__(self, source, bundle, binary, *, expected_binary, contract):
        self.source, self.bundle, self.binary = map(Path, (source, bundle, binary))
        self.receipt = self.binary.with_suffix(".build.json")
        self.contract = contract
        self.expected_binary = expected_binary
        self.binding, self.plan, self.env = self._check()

    def _check(self):
        package = file_sha(self.bundle / "plan.json")
        plan = checked_plan(self.bundle)
        build, build_digest = _content(self.receipt)
        binary = file_sha(self.binary)
        if (
            plan["schema_version"] != "step5.selector_native_research.v1"
            or plan["qualification"] != "research_only"
            or plan.get("selection_preflight") != PREFLIGHT
            or plan["operator_semantics_version"] != OPERATOR_SEMANTICS_VERSION
            or file_sha(self.source) != plan["source_sha256"]
            or file_sha(self.bundle / "plan.json") != package
            or build["plan_sha256"] != package
            or build["binary_sha256"] != binary
            or binary != self.expected_binary
        ):
            raise ValueError("stale or unapproved source, package or binary")
        check_contract(self.contract, plan)
        math, env = math_implementation(self.bundle, self.binary, plan, build)
        return (
            {
                "source": plan["source_sha256"],
                "plan": plan["ordered_sha256"],
                "package": package,
                "binary": binary,
                "build": build_digest,
                "math": math,
            },
            plan,
            env,
        )

    def recheck(self):
        if self._check()[0] != self.binding:
            raise ValueError("native package identity or math provider changed")

    def candidate(self, spec):
        if set(spec) != {"mode", "variant", "options"}:
            raise ValueError("expected a concrete variant specification")
        mode, variant, options = spec["mode"], spec["variant"], spec["options"]
        layout = options.get("layout", "original")
        if (
            variant not in self.plan["variants"].get(mode, ())
            or "layout" in options
            and layout not in self.plan["device_layouts"]["names"]
        ):
            raise ValueError("variant or layout is absent from the current package")
        identity = constraint_digest({"package": self.binding["package"], **spec})
        candidate = Candidate(identity, self.binding["package"], mode, variant, layout, options)
        _options(candidate)
        return candidate

    def command(self, candidate, requests, root, batches, constraints):
        candidate = _effective_candidate(candidate, constraints)
        temp = constraints["temp_bytes"]
        if type(temp) is not int or temp <= 0:
            raise ValueError("positive per-batch temporary byte ceiling required")
        command = [
            self.binary.resolve(),
            candidate.mode,
            candidate.variant,
            root,
            str(batches),
            str(temp),
            *_options(candidate),
        ]
        if (memory := constraints["memory_bytes"]) is not None:
            command.extend(("--memory-bytes", str(memory)))
        return [*command, requests]

    def preflight(
        self, candidate, requests, facts, root, batches, constraints, *, timeout, retained_bytes=0
    ):
        if batches < 1:
            raise ValueError("positive session length required")
        free = shutil.disk_usage(root.parent).free
        original = constraints["temp_bytes"]
        remaining = free if original is None else min(free, max(0, original - retained_bytes))
        temp = remaining // batches
        temporary = {
            "available_bytes": free,
            "original_limit_bytes": original,
            "retained_bytes": retained_bytes,
            "remaining_session_bytes": remaining,
            "effective_bytes": temp,
        }
        if not temp:
            return {"reason": "temporary_budget", "temporary": temporary}
        command = self.command(
            candidate, requests, root, batches, constraints | {"temp_bytes": temp}
        )
        try:
            result = subprocess.run(
                [command[0], "--selection-preflight", str(facts["count"]), *command[1:]],
                capture_output=True,
                text=True,
                env=self.env,
                check=True,
                timeout=timeout,
            )
        except (subprocess.CalledProcessError, subprocess.TimeoutExpired) as error:
            message = getattr(error, "stderr", None) or str(error)
            if isinstance(message, bytes):
                message = message.decode(errors="replace")
            return {"reason": "preflight_failed", "error": message.strip()}
        probe = json.loads(result.stdout)
        if (
            probe.get("schema_version") != PREFLIGHT
            or probe.get("native_contract_sha256") != self.plan["native_contract_sha256"]
            or any(
                type(probe.get(key)) is not int or probe[key] <= 0
                for key in ("temp_upper_bytes", "receipt_upper_bytes")
            )
        ):
            raise ValueError("preflight did not come from the bound native contract")
        probe["launch_options"] = _effective_candidate(candidate, constraints).options
        probe["layout"] = candidate.layout
        references = facts["reference_sha256"]
        # The Python receipt embeds native stats and fixed per-reference checks.
        reconciliation = (
            probe["receipt_upper_bytes"]
            + 4096
            + 512 * len(references)
            + 2 * len(json_line(references))
        )
        required = probe["temp_upper_bytes"] + reconciliation
        probe["temporary"] = temporary | {
            "native_required_bytes": probe["temp_upper_bytes"],
            "reconciliation_required_bytes": reconciliation,
            "required_bytes": required,
            "session_required_bytes": retained_bytes + required * batches,
        }
        if probe["reason"] == "admitted" and temp < required:
            probe["reason"] = "temporary_budget"
        return probe

    def _launch(
        self,
        candidate,
        requests,
        facts,
        root,
        references,
        batches,
        constraints,
        timeout,
        calibration=None,
        storage=None,
        temporary=None,
    ):
        command = self.command(candidate, requests, root, batches, constraints)
        if storage is not None:
            command[-1:-1] = ["--bounded-failure-receipt"]
        if calibration:
            keys = (
                "config",
                "cache",
                "launch_host",
                "initial_host",
                "live_host",
                "device",
                "live_device",
            )
            limits = ":".join(str(value) for key in keys for value in calibration[key])
            command[-1:-1] = ["--selection-limits", limits]
        self.recheck()
        inputs = [
            self.source,
            self.bundle / "plan.json",
            self.binary,
            self.receipt,
            requests,
            *references.values(),
        ]
        stamps = {path: _stamp(path) for path in inputs}
        if _request_summary(requests, *self.plan["bounds"], paths=references) != facts:
            raise ValueError("ordered request or independent reference changed")
        if any(_stamp(path) != stamp for path, stamp in stamps.items()):
            raise ValueError("verified file changed at launch")
        if storage is not None:
            storage.refresh()
            committed = constraints["temp_bytes"] * batches
            if (
                (storage.limit is not None and storage.retained + committed > storage.limit)
                or temporary is not None
                and temporary["required_bytes"] * batches > storage.room()
            ):
                return [], {"phase": "preflight", "message": "temporary_budget"}, 0
        before = perf_counter_ns()
        process = subprocess.run(
            command,
            env=self.env,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
        wall_ns = perf_counter_ns() - before
        if storage is not None:
            storage.refresh()
            native_retained = storage.retained
        reports = []
        frozen = {
            requests: facts["sha256"],
            **{path: facts["reference_sha256"][name] for name, path in references.items()},
        }
        for index in range(1, batches + 1):
            attempt = root / str(index)
            failed = attempt / "failure.json"
            if failed.is_file():
                stats = read_json(failed)
                if storage is not None:
                    storage.track_failure(attempt, stats, native_retained)
                return (
                    reports,
                    {"phase": stats["failure_phase"], "message": stats["error"], "native": stats},
                    wall_ns,
                )
            if not (attempt / "complete").is_dir():
                if storage is not None and process.returncode and process.stdout:
                    stats = json.loads(process.stdout)
                    storage.track_failure(attempt, stats, native_retained)
                    return (
                        reports,
                        {
                            "phase": stats["failure_phase"],
                            "message": stats["error"],
                            "native": stats,
                        },
                        wall_ns,
                    )
                return (
                    reports,
                    {
                        "phase": "launch",
                        "message": process.stderr.strip()
                        or "native process did not produce a complete attempt",
                    },
                    wall_ns,
                )
            raw_stats = None
            try:
                raw_stats = read_json(attempt / "complete" / "stats.json")
                remaining = storage.room() if storage is not None else None
                report = verify_attempt(
                    self.bundle,
                    attempt,
                    requests,
                    self.contract,
                    references,
                    frozen=frozen,
                    binary=self.binary,
                    receipt_budget=remaining,
                )
                if storage is not None:
                    storage.retained += (attempt / "reconciliation.json").stat().st_size
                    storage.observed_peak = max(storage.observed_peak, storage.retained)
                actual = report["execution"]
                if actual["variant"] != candidate.variant or actual["requested"] != candidate.mode:
                    raise ValueError("actual mode or variant differs from selected candidate")
                if actual.get("layout") != candidate.options.get("layout"):
                    raise ValueError("actual layout differs from selected candidate")
                reports.append(report)
            except (OSError, ValueError) as error:
                return (
                    reports,
                    {"phase": "validation", "message": str(error), "native": raw_stats},
                    wall_ns,
                )
        try:
            if process.returncode or any(_stamp(path) != stamp for path, stamp in stamps.items()):
                raise ValueError("execution or file binding changed")
            self.recheck()
        except (OSError, ValueError) as error:
            return reports, {"phase": "validation", "message": str(error)}, wall_ns
        return reports, None, wall_ns


def _constraints(constraints):
    if not constraints.keys() <= set(_HARD_LIMITS):
        raise ValueError("unknown selector hard limit")
    limits = dict.fromkeys(_HARD_LIMITS) | constraints
    for name, value in limits.items():
        if value is not None and (
            type(value) is not int or not (0 if name == "device_ordinal" else 1) <= value < 2**63
        ):
            raise ValueError(f"invalid hard limit {name}")
    return limits


def verify_candidate(package, spec, requests, references, root, *, constraints, timeout=120):
    """Run one explicitly named experiment and independently reconcile it for a trusted ledger."""
    constraints = _constraints(constraints)
    candidate = package.candidate(spec)
    requests, root = Path(requests), Path(root)
    references = {name: Path(path) for name, path in references.items()}
    if not references:
        raise ValueError("verification requires independently produced reference rows")
    facts = _request_summary(requests, *package.plan["bounds"], paths=references)
    if (
        candidate.mode == "require-device"
        and constraints["device_ordinal"] is not None
        and constraints["device_ordinal"] != candidate.options.get("device-ordinal", 0)
    ):
        raise ValueError("candidate device ordinal conflicts with the hard constraint")
    storage = _SessionStorage(root, constraints["temp_bytes"])
    runs, failure, _ = package._launch(
        candidate,
        requests,
        facts,
        root,
        references,
        1,
        constraints | {"temp_bytes": storage.room()},
        timeout,
        storage=storage,
    )
    if failure:
        raise ValueError(
            f"research verification failed in {failure['phase']}: {failure['message']}"
        )
    result = runs[0]
    actual = result["execution"]
    return {
        "variant": spec,
        "package": package.binding,
        "contract": constraint_digest(package.contract),
        "scope": facts,
        "reconciliation": result["reconciliation_id"],
        "device": actual["device"],
        "device_verification": actual.get("device_verification"),
        "kernel": actual.get("active_kernel_sha256"),
        "native_receipt": result["execution_receipt_sha256"],
        "actual": actual["actual"],
        "math": package.binding["math"],
    }


def _inventory(package, ledger, facts):
    candidates = {}
    for entry in ledger["variants"]:
        candidate = package.candidate(entry["variant"])
        verified = (
            entry["package"] == package.binding
            and entry["math"] == package.binding["math"]
            and entry["contract"] == constraint_digest(package.contract)
            and entry["scope"] == facts
            and (candidate.mode != "require-device" or bool(entry.get("device_verification")))
            and (candidate.mode, entry["actual"], bool(entry["device"]))
            in {("cpu", "cpu", False), ("require-device", "hybrid", True)}
        )
        known = candidates.get(candidate.id)
        if known and known[0].verification:
            if verified:
                raise ValueError("duplicate verification for the same variant and workload")
            continue
        candidates[candidate.id] = (
            replace(candidate, verification=entry["reconciliation"] if verified else None),
            entry,
        )
    for mode in ("cpu", "require-device"):
        for variant in package.plan["variants"].get(mode, ()):
            candidate = package.candidate({"mode": mode, "variant": variant, "options": {}})
            candidates.setdefault(candidate.id, (candidate, {}))
    return candidates


def _comparison_scope(calibration, candidate, incumbent, task):
    """Check frozen inputs before examining live hardware or its budgets."""
    if calibration["candidate"] != candidate.id or calibration["incumbent"] != incumbent.id:
        return "comparison_variant_mismatch"
    spec = calibration["registration"]["spec"]
    limits = spec["limits"]
    profile = spec["profiles"][spec["purpose"]]
    if (
        spec["synthetic"]
        or spec["batches"] != task.batches
        or (spec["cache_state"], task.cache_state) != ("warm", "warm")
        or task.build_state != "prebuilt"
        or spec["contract"] != task.output["contract"]
        or profile["requests"] != task.request_set_digest
        or profile["rows"] != task.features["rows"]
        or profile.get("selector_window") != task.features["selector_window"]
        or profile["reference"] not in task.features["reference_sha256"].values()
        or task.constraints["memory_bytes"]
        != limits.get("requested_memory_bytes", limits["memory_bytes"])
        or (
            task.constraints["temp_bytes"] is not None
            and task.constraints["temp_bytes"] // task.batches < limits["temp_bytes"]
        )
    ):
        return "comparison_scope_mismatch"
    for side, variant in (("cpu", incumbent), ("candidate", candidate)):
        arm = spec["arms"][side]
        if arm.get("math") != task.binding["math"]:
            return "comparison_math_unverified" if "math" not in arm else "comparison_math_changed"
        if arm != {
            "mode": variant.mode,
            "variant": variant.variant,
            "options": _effective_candidate(variant, task.constraints).options,
            "binary": task.binding["binary"],
            "build": task.binding["build"],
            "plan": task.binding["package"],
            "math": task.binding["math"],
            "combined": arm.get("combined", False),
        }:
            return "comparison_build_or_options_mismatch"
    return None


def _candidate_timing(calibration, candidate, incumbent, task, probes, environment):
    spec = calibration["registration"]["spec"]
    if reason := _comparison_scope(calibration, candidate, incumbent, task):
        return None, reason
    if spec["environment"] != environment or spec["limits"]["cpu_ids"] != task.features["cpu_ids"]:
        return None, "comparison_environment_mismatch"
    cpu_probe = probes.get(incumbent.id)
    candidate_probe = probes.get(candidate.id)
    if any(
        not probe
        or probe.get("temporary", {}).get("effective_bytes") != spec["limits"]["temp_bytes"]
        for probe in (cpu_probe, candidate_probe)
    ):
        return None, "comparison_resource_out_of_range"
    if not _calibrated_resources(calibration, "cpu", cpu_probe):
        return None, "comparison_resource_out_of_range"
    launch = _calibrated_resources(calibration, "candidate", candidate_probe)
    if not launch:
        return None, "comparison_resource_out_of_range"
    report = calibration["report"]
    return Timing(
        incumbent.id,
        candidate.id,
        tuple(pair["cpu_ns"] for pair in report["pairs"]),
        tuple(pair["candidate_ns"] for pair in report["pairs"]),
        calibration["workload"],
        "comparable" if spec["purpose"] == "development" else report["reason"],
        calibration["evidence"],
        spec["profiles"][spec["purpose"]]["id"],
        calibration["sessions"],
        launch,
    ), None


def _window(run):
    initial = run["initial_config"]
    return (
        initial["block_rows"],
        initial["in_flight"],
        initial["workers"],
        run["capacity"],
        run.get("layout") or "original",
    )


def _accepted_sessions(attempts, report):
    accepted = {pair["attempt"] for pair in report["pairs"]}
    return [
        session
        for number, pair in enumerate(attempts, 1)
        if number in accepted
        for session in pair["sessions"]
    ]


def _calibrated_resources(calibration, side, probe):
    """Derive bounds only from admitted samples with the same discrete execution window."""
    spec = calibration["registration"]["spec"]
    if not probe or probe["reason"] != "admitted":
        return None
    device = spec["arms"][side]["mode"] == "require-device"
    sessions = [
        session["native"]
        for session in _accepted_sessions(calibration["attempts"], calibration["report"])
        if session["arm"] == side
    ]
    if not sessions or any(len(runs) != spec.get("batches", 1) for runs in sessions):
        return None
    native = [run for runs in sessions for run in runs]
    window = _window(probe)
    # Timing applies to the complete accepted cohort. Discarding nonmatching
    # sessions here would give a post-hoc proof an independently frozen label.
    if any(
        _window(run) != window
        or spec.get("limits", {}).get("temp_bytes") is not None
        and run.get("temp_limit_bytes") != spec["limits"]["temp_bytes"]
        or any(
            (after["block_rows"], after["in_flight"], after["workers"]) != window[:3]
            for after in (adjustment["after"] for adjustment in run.get("adjustments", ()))
        )
        or device
        and (
            run["device"] != probe["device"]
            or run.get("device_verification") != probe.get("device_verification")
        )
        for run in native
    ):
        return None
    limits = {"config": list(_window(probe)[:4]), "device": [0, 0], "live_device": [0, 0]}
    fields = [("resource_budget", "launch_host"), ("initial_budget", "initial_host")]
    if device:
        fields.append(("device_budget", "device"))
    for field, key in fields:
        if not probe.get(field) or any(not run.get(field) for run in native):
            return None
        observed = [run[field]["effective_bytes"] for run in native]
        low, high = min(observed), max(observed)
        if not low <= probe[field]["effective_bytes"] <= high:
            return None
        limits[key] = [low, high]
    cache = [run["initial_config"]["cache_growth_bytes"] for run in native]
    cache.extend(
        adjustment["after"]["cache_growth_bytes"]
        for run in native
        for adjustment in run.get("adjustments", ())
    )
    if not min(cache) <= probe["initial_config"]["cache_growth_bytes"] <= max(cache):
        return None
    limits["cache"] = [min(cache), max(cache)]
    if device:
        if any(not run.get("device_live_effective_bytes") for run in native):
            return None
        live = [run["device_live_effective_bytes"] for run in native]
        limits["live_device"] = [
            min(values[0] for values in live),
            max(values[-1] for values in live),
        ]
    # Initial and drained native checks use the same pipeline budget. An interval
    # comes from observed effective bytes of this exact joint window.
    limits["live_host"] = limits["initial_host"]
    return limits


def physical_calibration(screen, name, studies, *, incumbent, candidate, workload):
    """Read and qualify a physical #179 campaign once in the trusted research setup."""
    from tools.research.issue179.pairs import fingerprint
    from tools.research.issue179.study import qualify

    development = read_json(screen)
    from tools.research.issue179.study import SCREEN_SCHEMA

    if development.get("schema") != SCREEN_SCHEMA:
        raise ValueError("expected a current #179 screening record")
    if not development["arms"][name]["ready_for_confirmation"]:
        return {"candidate": candidate, "incumbent": incumbent, "status": "development_only"}
    studies = {
        key: (registration, list(attempts)) for key, (registration, attempts) in studies.items()
    }
    checked = qualify(screen, name, studies)
    if checked["hardware_recommendation"] != "rust_cuda":
        return {
            "candidate": candidate,
            "incumbent": incumbent,
            "status": "confirmation_incomplete",
            "controls": checked["controls"],
        }
    fastest = checked["controls"]["fastest_cpu"]["arm"]
    group = next(
        group
        for group in checked["comparisons"]
        if fingerprint(studies[group["aliases"][0]][0]["spec"]["arms"]["cpu"]) == fastest
    )
    registration, attempts = studies[group["aliases"][0]]
    return _calibration(
        registration,
        attempts,
        group["report"],
        incumbent=incumbent,
        candidate=candidate,
        workload=workload,
    )


def cpu_calibration(registration, attempts, *, incumbent, candidate, workload):
    """Replay a frozen same-package CPU paired study without running it again."""
    from tools.research.issue179.pairs import native_execution_matches, replay

    spec = registration["spec"]
    if (
        spec["synthetic"]
        or spec["purpose"] != "development"
        or any(arm["mode"] != "cpu" for arm in spec["arms"].values())
    ):
        raise ValueError("expected physical, preregistered CPU development pairs")
    attempts = list(attempts)
    report = replay(registration, attempts)
    if report["reason"] != "development_only":
        return {"candidate": candidate, "incumbent": incumbent, "status": report["reason"]}
    rows = spec["profiles"]["development"]["rows"]
    for session in _accepted_sessions(attempts, report):
        side = session["arm"]
        if not native_execution_matches(
            session.get("native"), spec["arms"][side], rows, spec["batches"]
        ):
            return {
                "candidate": candidate,
                "incumbent": incumbent,
                "status": "native_execution_mismatch",
            }
    return _calibration(
        registration, attempts, report, incumbent=incumbent, candidate=candidate, workload=workload
    )


def _calibration(registration, attempts, report, *, incumbent, candidate, workload):
    from tools.research.issue179.pairs import fingerprint

    return {
        "candidate": candidate,
        "incumbent": incumbent,
        "status": "qualified",
        "registration": registration,
        "attempts": attempts,
        "workload": workload,
        "report": report,
        "evidence": fingerprint([registration["registration_id"], fingerprint(attempts)]),
        "sessions": tuple(
            sorted(session["session_id"] for session in _accepted_sessions(attempts, report))
        ),
    }


class ResearchSelection:
    """The application supplies the independently reviewed ledger, separate from request fields."""

    def __init__(
        self,
        package,
        verification,
        expected_verification,
        *,
        calibrations=(),
        observation_digests=(),
    ):
        self.package = package
        self.verification = Path(verification)
        self.expected_verification = expected_verification
        _read_verified(self.verification, expected_verification)
        self.calibrations = tuple(calibrations)
        self.observation_digests = frozenset(observation_digests)

    def _prepare(
        self,
        requests,
        references,
        mode,
        requested_variant,
        objective,
        batches,
        cache_state,
        constraints,
        frequencies,
        cpu_ids,
    ):
        if cache_state not in {"cold", "warm", "resident"}:
            raise ValueError("invalid cache starting state")
        self.package.recheck()
        ledger = _read_verified(self.verification, self.expected_verification)
        facts = _request_summary(requests, *self.package.plan["bounds"], paths=references)
        inventory = _inventory(self.package, ledger, facts)
        limits = _constraints(constraints)
        if mode == "cpu" and limits["device_ordinal"] is not None:
            raise ValueError("forced CPU mode conflicts with a specified device ordinal")
        constraint = constraint_digest(self.package.contract)
        features = dict.fromkeys(_FEATURES) | {
            "rows": facts["count"],
            "selector_window": facts["selector_window"],
            "cpu_ids": cpu_ids,
            "upstream_order": ledger.get("upstream_order"),
            "output_width": len(self.package.plan["targets"]),
            "reference_sha256": facts["reference_sha256"],
        }
        task = SelectionRequest(
            facts["sha256"],
            self.package.binding,
            "finite_numeric",
            {
                "mode": "complete",
                "contract": constraint,
                "width": features["output_width"],
                "precision": "binary64",
                "tolerance": self.package.contract["tolerance"],
                "identifier_columns": self.package.contract["id_columns"],
            },
            objective,
            batches,
            "prebuilt",
            cache_state,
            mode,
            requested_variant,
            limits,
            features,
            frequencies or {},
        )
        return facts, inventory, ledger["incumbent"], task

    def _saved_observations(self, task, inventory, observations, environment):
        checked = {}
        for ident, observation in (observations or {}).items():
            if ident not in inventory or not isinstance(observation, dict):
                continue
            digest = observation.get("observation_digest")
            if not isinstance(digest, str) or digest not in self.observation_digests:
                continue
            candidate = inventory[ident][0]
            if observation.get("observation_binding") != _observation_binding(
                task, candidate, environment
            ):
                continue
            payload = {
                key: value for key, value in observation.items() if key != "observation_digest"
            }
            if constraint_digest(payload) != digest:
                continue
            if (cpu_ids := task.features["cpu_ids"]) is not None and observation.get(
                "reason"
            ) == "admitted":
                from tools.research.issue165.measure import _expand_cpus

                if (
                    not observation.get("cpu_affinity")
                    or _expand_cpus(observation["cpu_affinity"]) != cpu_ids
                ):
                    continue
            checked[ident] = observation
        return checked

    def _probe(self, task, candidate, requests, facts, root, environment, *, timeout, retained=0):
        probe = self.package.preflight(
            candidate,
            requests,
            facts,
            root,
            task.batches,
            task.constraints,
            timeout=timeout,
            retained_bytes=retained,
        )
        return _seal_observation(task, candidate, probe, environment)

    def _comparisons(self, inventory, incumbent, task, probes, environment, workload=None):
        timing, exclusions = [], {}
        for item in self.calibrations:
            ident = item["candidate"]
            if workload is not None and item.get("workload") != workload:
                continue
            if incumbent not in inventory or ident not in inventory:
                continue
            if not inventory[incumbent][0].verification or not inventory[ident][0].verification:
                continue
            if item["status"] != "qualified":
                exclusions[ident] = item["status"]
                continue
            if any(
                _probe_reason(task, *inventory[key], probes.get(key)) != "admitted"
                for key in (incumbent, ident)
            ):
                continue
            measured, reason = _candidate_timing(
                item,
                inventory[ident][0],
                inventory[incumbent][0],
                task,
                probes,
                environment,
            )
            if measured:
                timing.append(measured)
            else:
                exclusions[ident] = reason
        return timing, exclusions

    def _portfolio(self, workloads, task, incumbent, environment):
        if task.objective != "cumulative" or not workloads.keys() <= task.frequencies.keys():
            raise ValueError("portfolio labels must belong to the cumulative frequency schedule")
        comparisons, evaluated = [], {}
        for label, item in sorted(workloads.items()):
            if not isinstance(item, Workload):
                raise ValueError("portfolio classes require checked workload inputs")
            _, inventory, preferred, scope = self._prepare(
                item.requests,
                item.references,
                "auto",
                None,
                "typical_session",
                item.batches,
                item.cache_state,
                item.constraints,
                None,
                item.cpu_ids,
            )
            probes = self._saved_observations(scope, inventory, item.observations, item.environment)
            methods, _ = self._comparisons(
                inventory, preferred, scope, probes, item.environment, label
            )
            if preferred != incumbent or item.environment != environment:
                methods = []
            comparisons.extend(replace(method, launch_limits=None) for method in methods)
            evaluated[label] = {
                "request_set_digest": scope.request_set_digest,
                "references": scope.features["reference_sha256"],
                "batches": scope.batches,
                "cache_state": scope.cache_state,
                "constraints": scope.constraints,
                "status": "comparable" if methods else "comparison_unavailable",
                "candidates": sorted({method.candidate for method in methods}),
            }
        return comparisons, evaluated

    def _decide(self, inventory, incumbent, task, probes, environment, portfolio=None):
        timing, exclusions = self._comparisons(inventory, incumbent, task, probes, environment)
        portfolio_fields = None
        if portfolio is not None:
            comparisons, portfolio_fields = portfolio
            # The launch needs its own evidence for these exact current inputs
            # and fresh resources. Other class measurements inform costs only.
            local = {(item.candidate, item.workload, item.evidence): item for item in timing}
            proved = {
                item.candidate
                for item in comparisons
                if (item.candidate, item.workload, item.evidence) in local
            }
            timing = [
                local.get((item.candidate, item.workload, item.evidence), item)
                for item in comparisons
                if item.candidate in proved
            ]
        paths = []
        for ident, (candidate, evidence) in inventory.items():
            probe = probes.get(ident)
            reason = _probe_reason(task, candidate, evidence, probe)
            if (
                reason is None
                and candidate.verification
                and candidate.mode == "require-device"
                and task.mode == "auto"
                and task.requested_variant is None
            ):
                reason = exclusions.get(ident, "device_selection_unqualified")
            if reason is not None and (probe is None or reason != probe["reason"]):
                probe = (probe or {}) | {"reason": reason}
            paths.append(replace(candidate, resource=probe))
        decision = select_execution(
            task, paths, incumbent=incumbent, timings=timing, exclusions=exclusions
        )
        if portfolio_fields is not None:
            decision["task"]["portfolio"] = portfolio_fields
            decision["task_digest"] = constraint_digest(decision["task"])
        return decision

    def observe(
        self,
        requests,
        references,
        output_parent,
        *,
        variant,
        constraints,
        batches=1,
        cache_state="warm",
        timeout=120,
    ):
        """Capture one authorised native preflight without running calculations."""
        from tools.research.issue179 import measure

        requests = Path(requests)
        root = Path(output_parent) / "preflight"
        cpu_ids = measure.current_cpu_ids()
        facts, inventory, _, task = self._prepare(
            requests,
            references,
            "auto",
            variant,
            "typical_session",
            batches,
            cache_state,
            constraints,
            None,
            cpu_ids,
        )
        if variant not in inventory or not inventory[variant][0].verification:
            raise ValueError("the requested preflight variant is outside the verified workload")
        candidate, evidence = inventory[variant]
        reason = _probe_reason(task, candidate, evidence, None)
        if reason is not None:
            raise ValueError(reason)
        environment = measure.environment(root.parent)
        observation = self._probe(
            task, candidate, requests, facts, root, environment, timeout=timeout
        )
        return {"environment": environment, "cpu_ids": cpu_ids, "observation": observation}

    def suggest(
        self,
        requests,
        references,
        *,
        constraints,
        mode="auto",
        requested_variant=None,
        objective="typical_session",
        batches=1,
        cache_state="cold",
        frequencies=None,
        cpu_ids=None,
        observations=None,
        environment=None,
        workloads=None,
    ):
        """Read checked artifacts and saved observations. Launches no selector and writes no files."""
        _, inventory, incumbent, task = self._prepare(
            Path(requests),
            references,
            mode,
            requested_variant,
            objective,
            batches,
            cache_state,
            constraints,
            frequencies,
            cpu_ids,
        )
        probes = self._saved_observations(task, inventory, observations, environment)
        portfolio = (
            self._portfolio(workloads, task, incumbent, environment)
            if workloads is not None
            else None
        )
        return self._decide(inventory, incumbent, task, probes, environment, portfolio)

    def run(
        self,
        requests,
        references,
        root,
        *,
        constraints,
        mode="auto",
        requested_variant=None,
        objective="typical_session",
        batches=1,
        cache_state="cold",
        frequencies=None,
        timeout=120,
        workloads=None,
    ):
        """Run explicitly inside the research workflow. Recheck inputs and live constraints."""
        if not references:
            raise ValueError("research selection requires independent reference rows")
        requests, root = Path(requests), Path(root)
        references = {name: Path(path) for name, path in references.items()}
        if root.exists():
            raise FileExistsError("use a fresh research output directory")
        started = perf_counter_ns()
        environment = None
        facts, inventory, incumbent, task = self._prepare(
            requests,
            references,
            mode,
            requested_variant,
            objective,
            batches,
            cache_state,
            constraints,
            frequencies,
            None,
        )
        constraints = task.constraints
        storage = _SessionStorage(root, constraints["temp_bytes"])
        probes = {}
        calibrated = set()
        if (
            incumbent in inventory
            and inventory[incumbent][0].verification
            and task.mode == "auto"
            and task.requested_variant is None
        ):
            plausible = [
                item
                for item in self.calibrations
                if item["status"] == "qualified"
                and item["candidate"] in inventory
                and inventory[item["candidate"]][0].verification
                and _comparison_scope(
                    item, inventory[item["candidate"]][0], inventory[incumbent][0], task
                )
                is None
            ]
            if plausible:
                from tools.research.issue179 import measure

                try:
                    cpu_ids = measure.current_cpu_ids()
                    environment = measure.environment(root.parent)
                except (OSError, ValueError):
                    pass
                else:
                    task = replace(task, features=task.features | {"cpu_ids": cpu_ids})
                    calibrated = {
                        item["candidate"]
                        for item in plausible
                        if item["registration"]["spec"]["environment"] == environment
                        and item["registration"]["spec"]["limits"]["cpu_ids"] == cpu_ids
                    }
        for ident, (candidate, _) in sorted(
            inventory.items(), key=lambda item: (item[1][0].mode, item[0])
        ):
            if (
                candidate.verification is None
                or mode != "auto"
                and candidate.mode != mode
                or requested_variant is not None
                and requested_variant != ident
                or mode == "auto"
                and requested_variant is None
                and candidate.mode == "require-device"
                and (
                    ident not in calibrated or probes.get(incumbent, {}).get("reason") != "admitted"
                )
            ):
                continue
            ordinal = task.constraints["device_ordinal"]
            if (
                candidate.mode == "require-device"
                and ordinal is not None
                and candidate.options.get("device-ordinal", 0) != ordinal
            ):
                continue
            probes[ident] = self._probe(
                task, candidate, requests, facts, root, environment, timeout=timeout
            )
        portfolio = (
            self._portfolio(workloads, task, incumbent, environment)
            if workloads is not None
            else None
        )
        decision = self._decide(inventory, incumbent, task, probes, environment, portfolio)
        selected = decision["selected"]
        receipt = {
            "schema_version": RECEIPT,
            "decision": decision,
            "status": "blocked",
            "acceptance": {"status": "unverified"},
            "actual_candidate": None,
            "fallback": None,
            "native": [],
            "failure": None,
            "selection_ns": perf_counter_ns() - started,
            "execution_wall_ns": None,
            "temporary": storage.record(),
        }
        if selected is None:
            return receipt
        candidate = inventory[selected][0]
        probe, live_decision = probes[selected], decision
        if fallback := decision["fallback"]:
            probe = self._probe(
                task, candidate, requests, facts, root, environment, timeout=timeout
            )
            live_decision = self._decide(
                inventory,
                incumbent,
                task,
                probes | {selected: probe},
                environment,
                portfolio,
            )
            if live_decision["selected"] != selected:
                if live_decision["selected"] != fallback["candidate"]:
                    return receipt | {
                        "failure": {"phase": "preflight", "message": live_decision["reason"]},
                        "live_decision": live_decision,
                    }
                prior, selected = selected, fallback["candidate"]
                alternate_probe = probe
                candidate = inventory[selected][0]
                probe = self._probe(
                    task, candidate, requests, facts, root, environment, timeout=timeout
                )
                if probe["reason"] == "admitted":
                    receipt["fallback"] = {
                        "from": prior,
                        "to": selected,
                        "phase": "preflight",
                        "basis": live_decision["candidates"][prior],
                        "temporary": probe["temporary"],
                    }
                else:
                    live_decision = self._decide(
                        inventory,
                        incumbent,
                        task,
                        {prior: alternate_probe, selected: probe},
                        environment,
                        portfolio,
                    )
        receipt["live_decision"] = live_decision
        receipt["selection_ns"] = perf_counter_ns() - started
        if probe["reason"] != "admitted":
            return receipt | {
                "failure": {
                    "phase": "preflight",
                    "reason": probe["reason"],
                    "message": probe.get("error") or probe["reason"],
                }
            }
        # A calibrated route carries its exact observed configuration and resource ranges.
        calibration = live_decision["candidates"][selected].get("launch_limits")
        try:
            launch_limits = constraints | {"temp_bytes": probe["temporary"]["effective_bytes"]}
            runs, failure, wall_ns = self.package._launch(
                candidate,
                requests,
                facts,
                root,
                references,
                batches,
                launch_limits,
                timeout,
                calibration=calibration,
                storage=storage,
                temporary=probe["temporary"],
            )
            fallback = decision["fallback"]
            execution_root = root
            if (
                fallback
                and selected != fallback["candidate"]
                and not runs
                and failure
                and failure["phase"] == "selection_preflight"
                and failure["native"]["written_rows"] == failure["native"]["kernel_count"] == 0
            ):
                prior, alternate = selected, fallback["candidate"]
                cpu = inventory[alternate][0]
                storage.refresh()
                cpu_probe = self._probe(
                    task,
                    cpu,
                    requests,
                    facts,
                    root,
                    environment,
                    timeout=timeout,
                    retained=storage.retained,
                )
                cpu_decision = self._decide(
                    inventory,
                    incumbent,
                    replace(task, requested_variant=alternate),
                    {alternate: cpu_probe},
                    environment,
                )
                if cpu_decision["selected"] == alternate:
                    selected, execution_root = alternate, root / "fallback"
                    receipt["fallback"] = {
                        "from": prior,
                        "to": selected,
                        "basis": failure,
                        "phase": "preflight",
                        "temporary": cpu_probe["temporary"],
                    }
                    launch_limits = constraints | {
                        "temp_bytes": cpu_probe["temporary"]["effective_bytes"]
                    }
                    runs, failure, fallback_ns = self.package._launch(
                        cpu,
                        requests,
                        facts,
                        execution_root,
                        references,
                        batches,
                        launch_limits,
                        timeout,
                        storage=storage,
                        temporary=cpu_probe["temporary"],
                    )
                    wall_ns += fallback_ns
        except subprocess.TimeoutExpired as error:
            return receipt | {
                "status": "failed",
                "acceptance": {"status": "failed"},
                "actual_candidate": selected,
                "temporary": storage.record(),
                "failure": {"phase": "execution_timeout", "message": str(error)},
            }
        except (OSError, ValueError) as error:
            return receipt | {
                "status": "failed",
                "acceptance": {"status": "failed"},
                "temporary": storage.record(),
                "failure": {"phase": "preflight", "message": str(error)},
            }
        return receipt | {
            "status": "failed" if failure else "executed",
            "actual_candidate": selected,
            "result_directory": str(execution_root),
            "execution_wall_ns": wall_ns,
            "failure": failure,
            "temporary": storage.record(),
            "native": [report["execution"] for report in runs],
            "reconciliations": [report["reconciliation_id"] for report in runs],
            "acceptance": {
                "status": "failed"
                if failure
                else "fallback"
                if receipt["fallback"]
                else "research_only",
                "evidence_profile": "ordered_full",
                "checks": [report["checks"] for report in runs],
            },
        }
