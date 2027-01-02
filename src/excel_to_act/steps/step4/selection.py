"""Step 5 policy for checked plans, package variants and complete-session evidence."""

from dataclasses import asdict, dataclass, field
from math import isfinite
from pathlib import Path
from statistics import mean, median

from excel_to_act.steps.step4.execution_plan import constraint_digest
from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION

DECISION_SCHEMA = "step5.selection_decision.v1"
BASIS = {"policy": "ordered_session_v1", "host_budget": BUDGET_VERSION}


@dataclass(frozen=True)
class SelectionRequest:
    request_set_digest: str
    binding: dict
    evidence: str
    output: dict
    objective: str
    batches: int
    build_state: str
    cache_state: str
    mode: str
    requested_variant: str | None
    constraints: dict
    features: dict = field(default_factory=dict)
    frequencies: dict = field(default_factory=dict)


@dataclass(frozen=True)
class Candidate:
    id: str
    package: str
    mode: str
    variant: str
    layout: str
    options: dict = field(default_factory=dict)
    verification: str | None = None
    resource: dict | None = None


@dataclass(frozen=True)
class Timing:
    incumbent: str
    candidate: str
    incumbent_ns: tuple[int, ...]
    candidate_ns: tuple[int, ...]
    workload: str
    reason: str
    evidence: str | None = None
    profile: str | None = None
    sessions: tuple[str, ...] = ()
    launch_limits: dict | None = None


def _record(stage, task, candidates):
    return {
        "schema_version": DECISION_SCHEMA,
        "stage": stage,
        "basis": BASIS.copy(),
        "task": task,
        "task_digest": constraint_digest(task),
        "candidates": candidates,
        "status": "blocked",
        "selected": None,
        "fallback": None,
    }


def generation_selection(
    workflow_dir,
    *,
    targets,
    workflow="formal_module",
    backends=None,
    evidence="approved",
    permitted_dependencies=(),
    selector=None,
    bounds=None,
):
    """List potential generators using the current preflight and bound source capabilities."""
    from excel_to_act.references import a1_reference
    from excel_to_act.report.capabilities import capability_report
    from excel_to_act.steps.step3.calculation import CalculationBlocked
    from excel_to_act.steps.step4.implementation import load_current_implementation_plan
    from excel_to_act.steps.step5.exact_case_trial import (
        external_producer_refusal,
        rust_partition_refusal,
        scalar_output_refusal,
    )

    catalogs = {
        "formal_module": {"modular_python": "python", "formal_rust_scalar": "rust"},
        "research_selector": {
            "selector_python": "python",
            "selector_rust": "rust",
            "research_native_selector": "rust",
        },
        "research_hybrid": {"research_native_cuda": "cuda"},
        "external_comparison": {
            "formualizer": "external",
            "lifelib": "external",
            "fixed_input": "external",
        },
    }
    if workflow not in catalogs or evidence not in {"approved", "research"}:
        raise ValueError("invalid workflow or evidence grade")
    catalog = catalogs[workflow]
    task = {
        "workflow": workflow,
        "evidence": evidence,
        "backends": sorted(set(catalog.values() if backends is None else backends)),
        "permitted_dependencies": sorted(set(permitted_dependencies)),
        "targets": list(targets),
        "selector": selector,
        "bounds": list(bounds) if bounds is not None else None,
    }
    try:
        plan, _, digest, validated = load_current_implementation_plan(Path(workflow_dir))
    except (CalculationBlocked, FileNotFoundError):
        decision = _record("generation", task, {})
        decision["reason"] = "stale_or_missing_plan"
        return decision
    workbook = validated["source_path"]
    task["binding"] = {"source": plan["source_sha256"], "plan": digest}
    approved_targets = _approved_outputs(validated)
    references = [
        a1_reference(target, "") if isinstance(target, str) else None for target in task["targets"]
    ]
    if not references or not all(
        ref and ref[0].single and ref[0].address.casefold() in approved_targets
        for ref in references
    ):
        decision = _record("generation", task, {})
        decision["reason"] = "unapproved_targets"
        return decision
    if workflow in {"research_selector", "research_hybrid"} and not _approved_selector(
        validated, selector, bounds
    ):
        decision = _record("generation", task, {})
        decision["reason"] = "unapproved_selector_domain"
        return decision
    report = capability_report(
        workbook,
        targets=task["targets"],
        selector=selector,
        bounds=bounds,
        expected_sha256=plan["source_sha256"],
    )
    screened = report["recommendation"]["candidates"]
    capabilities = {
        "modular_python": "python_modular",
        "formal_rust_scalar": "rust_generic",
        "selector_python": "python_selector",
        "selector_rust": "rust_selector",
        "research_native_selector": "rust_selector",
        "research_native_cuda": "rust_selector",
    }
    entries = {}
    for name, backend in catalog.items():
        requirements = {"cuda"} if backend == "cuda" else set()
        reasons = []
        detail = None
        if backend not in task["backends"]:
            reasons.append("backend_not_requested")
        if not requirements <= set(permitted_dependencies):
            reasons.append("dependency_not_permitted")
        if backend == "external":
            reasons.append("comparison_only")
        elif name != "modular_python" and capabilities[name] not in screened:
            reasons.append("capability_unverified_or_unsupported")
        if name == "formal_rust_scalar" and not reasons:
            stage3 = validated["stage3"]
            design = stage3["design"]
            domain = (design.get("tool_interface") or {}).get("support_domain", {})
            approved_plan = stage3.get("execution_plan") or {}
            if domain.get("status") != "exact_cases":
                reasons.append("exact_case_contract_required")
            elif approved_plan.get("schema_version") != "step3.execution_plan.v1":
                reasons.append("formal_rust_plan_unverified")
            elif rust_partition_refusal(approved_plan):
                reasons.append("formal_rust_requires_cpu_plan")
            elif detail := external_producer_refusal("Rust", domain.get("external_policy")):
                reasons.append("formal_rust_external_producers_unsupported")
            elif detail := scalar_output_refusal("Rust", design["targets"]):
                reasons.append("formal_rust_requires_scalar_output")
        if evidence == "approved" and workflow != "formal_module":
            reasons.append("research_only")
        if name == "research_native_cuda" and not reasons:
            if reason := _device_partition(
                workbook, plan["source_sha256"], selector, task["targets"], bounds
            ):
                reasons.append(reason)
        entries[name] = {
            "backend": backend,
            "status": "allow_generation"
            if not reasons
            else (
                "research_only"
                if set(reasons) <= {"research_only", "comparison_only"}
                else "blocked"
            ),
            "reasons": reasons,
            "capability": capabilities.get(name),
        }
        if detail:
            entries[name]["detail"] = detail
    decision = _record("generation", task, entries)
    decision["basis"].update(
        capability_report=report["schema_version"],
        operator_semantics=report["operator_semantics_version"],
    )
    decision["status"] = (
        "suggested"
        if any(item["status"] == "allow_generation" for item in entries.values())
        else "blocked"
    )
    return decision


def _device_partition(workbook, expected_source, selector, targets, bounds):
    from excel_to_act.steps.conversion_workflow import hash_file
    from excel_to_act.steps.step4.selector_hybrid import native_partition
    from excel_to_act.steps.step4.selector_model import _selector_binding

    try:
        bound, constraints, _ = _selector_binding(workbook, selector, targets, *bounds, None)
        _, (_, _, _, device_targets, _) = native_partition(bound, constraints)
    except (ValueError, OSError):
        return "device_partition_unverified"
    if hash_file(workbook) != expected_source:
        return "stale_or_missing_plan"
    return None if device_targets else "no_device_targets"


def _approved_outputs(validated):
    from excel_to_act.references import a1_reference

    def addresses(targets):
        return {
            ref[0].address.casefold()
            for item in targets
            for address in item.get("start_cells", ())
            if (ref := a1_reference(address, "")) and ref[0].sheet and ref[0].single
        }

    catalog = validated["context"]["catalog"]["target_selection"]
    design = validated["stage3"]["design"]
    return addresses(catalog.get("targets", ())) & addresses(design["targets"])


def _approved_selector(validated, selector, bounds):
    from excel_to_act.references import a1_reference
    from excel_to_act.steps.step3.input_boundary import _catalog_selector_domains

    if (
        not isinstance(selector, str)
        or not isinstance(bounds, (tuple, list))
        or len(bounds) != 2
        or any(type(value) is not int for value in bounds)
        or not 1 <= bounds[0] <= bounds[1] < 2**53
    ):
        return False
    address = a1_reference(selector, "")
    if not address or not address[0].sheet or not address[0].single:
        return False
    catalog = validated["context"]["catalog"]
    key = address[0].address.casefold()
    for domain in _catalog_selector_domains(catalog).values():
        if domain["source_ref"].casefold() == key:
            inside = [
                value for value in domain["selector_values"] if bounds[0] <= value <= bounds[1]
            ]
            return len(inside) == bounds[1] - bounds[0] + 1
    return False


def _eligibility(request, candidate):
    if request.mode != "auto" and candidate.mode != request.mode:
        return "mode_conflict"
    if request.requested_variant is not None and request.requested_variant != candidate.id:
        return "variant_not_requested"
    if candidate.package != request.binding.get("package"):
        return "different_package"
    if not candidate.verification:
        return "unverified_variant"
    if candidate.resource is None:
        return "working_set_unknown"
    if candidate.resource["reason"] != "admitted":
        return candidate.resource["reason"]
    return None


def _cost(request, candidate, incumbent, timings):
    comparisons = {}
    evidence_classes = {}
    for timing in timings:
        if timing.incumbent != incumbent or timing.candidate != candidate.id:
            continue
        proof_keys = [
            (kind, value)
            for kind, value in (
                ("log", timing.evidence),
                ("profile", timing.profile),
                *(("session", session) for session in timing.sessions),
            )
            if value is not None
        ]
        if any(
            evidence_classes.setdefault(key, timing.workload) != timing.workload
            for key in proof_keys
        ):
            return None, None, "duplicate_workload_evidence", []
        prior = comparisons.setdefault(timing.workload, timing)
        if prior != timing:
            return None, None, "comparison_conflict", []
    if not comparisons:
        return None, None, "comparison_unavailable", []
    for item in comparisons.values():
        if item.reason not in {"comparable", "paired_advantage"}:
            return None, None, item.reason, []
        if candidate.mode == "require-device" and item.reason != "paired_advantage":
            return None, None, "unconfirmed_device_advantage", []
        if (
            not item.incumbent_ns
            or len(item.incumbent_ns) != len(item.candidate_ns)
            or any(
                type(ns) is not int or ns <= 0 for ns in (*item.incumbent_ns, *item.candidate_ns)
            )
        ):
            raise ValueError("timings must be positive complete-session wall-clock nanoseconds")
    if request.objective == "cumulative":
        if set(comparisons) != request.frequencies.keys():
            return None, None, "workload_frequencies_uncovered", []

        def cost(field):
            return sum(
                request.frequencies[key] * mean(getattr(comparisons[key], field))
                for key in sorted(request.frequencies)
            )
    else:
        if len(comparisons) != 1:
            return None, None, "one_workload_required", []
        item = next(iter(comparisons.values()))

        def cost(field):
            return median(getattr(item, field))

    return (
        cost("incumbent_ns"),
        cost("candidate_ns"),
        None,
        [item.evidence for _, item in sorted(comparisons.items()) if item.evidence is not None],
    )


def select_execution(request, candidates, *, incumbent, timings=(), exclusions=None):
    """Rank checked observations. This read-only result grants no permission to execute."""
    if (
        request.mode not in {"cpu", "auto", "require-device"}
        or request.objective not in {"typical_session", "cumulative"}
        or type(request.batches) is not int
        or request.batches < 1
    ):
        raise ValueError("invalid mode, objective or session length")
    if request.objective == "cumulative" and (
        not request.frequencies
        or any(
            type(weight) not in (int, float) or not isfinite(weight) or weight <= 0
            for weight in request.frequencies.values()
        )
    ):
        raise ValueError("cumulative selection requires positive frozen business frequencies")
    timings = tuple(timings)
    entries = {}
    eligible = {}
    exclusions = exclusions or {}
    for candidate in sorted(candidates, key=lambda item: item.id):
        if candidate.id in entries:
            raise ValueError("duplicate candidate identity")
        reason = _eligibility(request, candidate)
        entries[candidate.id] = {
            **asdict(candidate),
            "status": "blocked" if reason else "allow_execution",
            "reasons": [reason] if reason else [],
            "estimated_cost_ns": None,
            "basis_reason": reason or exclusions.get(candidate.id, "comparison_unavailable"),
            "timing_evidence": [],
        }
        if reason is None:
            eligible[candidate.id] = candidate
    decision = _record("runtime", asdict(request), entries)
    chosen = incumbent if incumbent in eligible else None
    if chosen is None:
        replacements = [
            key
            for key, candidate in eligible.items()
            if (
                request.mode != "auto"
                or request.requested_variant is not None
                or candidate.mode == "cpu"
            )
        ]
        if len(replacements) == 1:
            chosen = replacements[0]
    if request.requested_variant is not None and request.requested_variant not in entries:
        decision["reason"] = "variant_not_in_current_package"
    elif chosen is None:
        decision["reason"] = "no_qualified_incumbent" if eligible else "no_eligible_candidate"
    else:
        reason = (
            "explicit_constraint"
            if request.mode != "auto" or request.requested_variant
            else "retain_incumbent"
        )
        if request.mode == "auto" and request.requested_variant is None and chosen != incumbent:
            reason = "verified_cpu_alternative"
        if request.mode == "auto" and request.requested_variant is None and chosen == incumbent:
            ranks = {}
            for key, candidate in eligible.items():
                if key == incumbent:
                    continue
                base, estimate, excluded, evidence = _cost(request, candidate, incumbent, timings)
                row = entries[key]
                if excluded:
                    if excluded != "comparison_unavailable" or key not in exclusions:
                        row["basis_reason"] = excluded
                    continue
                row.update(
                    estimated_cost_ns=estimate,
                    basis_reason="complete_session",
                    timing_evidence=evidence,
                )
                limits = [
                    item.launch_limits
                    for item in timings
                    if item.candidate == key
                    and item.incumbent == incumbent
                    and item.launch_limits is not None
                ]
                if limits:
                    row["launch_limits"] = limits[0]
                    if any(bound != limits[0] for bound in limits):
                        row.update(
                            estimated_cost_ns=None, basis_reason="comparison_limits_conflict"
                        )
                        continue
                ranks[key] = (base, estimate)
            if ranks and len({base for base, _ in ranks.values()}) == 1:
                base = next(iter(ranks.values()))[0]
                entries[incumbent].update(estimated_cost_ns=base, basis_reason="complete_session")
                best = min(cost for _, cost in ranks.values())
                winners = [key for key, (_, cost) in ranks.items() if cost == best]
                if best < base and len(winners) == 1:
                    chosen, reason = winners[0], "lower_measured_cost"
            elif ranks:
                reason = "incomparable_incumbent_costs"
        decision.update(status="suggested", selected=chosen, reason=reason)
        if (
            chosen != incumbent
            and reason == "lower_measured_cost"
            and eligible[incumbent].mode == "cpu"
        ):
            decision["fallback"] = {"candidate": incumbent, "phase": "preflight"}
    decision["unknown"] = sorted(key for key, value in request.features.items() if value is None)
    return decision
