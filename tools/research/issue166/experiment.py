"""Freeze three-arm products and score them once in the independent verifier's workspace."""

import argparse
from collections import Counter
import json
from math import fsum, isfinite
from pathlib import Path
import re

from excel_to_act.steps.conversion_workflow import hash_bytes, json_bytes, read_json

_ARMS = ("A", "B", "C")
_COMPARISONS = ("first", "proposal", "final")
_STATUSES = {
    "pass",
    "silent_error",
    "refusal",
    "outside_domain_refusal",
    "timeout",
    "abandoned",
    "missing",
    "exception",
    "regression",
    "major_error",
}
_REFERENCE = {"complete", "missing", "conflict"}
_VERSION = "issue166.three-arm.v1"


def _is_digest(value):
    return isinstance(value, str) and re.fullmatch(r"[0-9a-f]{64}", value) is not None


def _digest(value):
    return hash_bytes(json_bytes(value))


def stage_arms(initial, rule, candidate, *, adopt_rule, adopt_candidate):
    if (
        not _is_digest(initial)
        or any(value is not None and not _is_digest(value) for value in (rule, candidate))
        or type(adopt_rule) is not bool
        or type(adopt_candidate) is not bool
        or (adopt_rule and rule is None)
        or (adopt_candidate and candidate is None)
    ):
        raise ValueError("invalid frozen arm product")
    if candidate is not None and candidate in (initial, rule):
        raise ValueError("duplicate C proposal matches the original or rule product")
    rule_fallback = rule if adopt_rule else initial
    return {
        "A": {"first": initial, "proposal": None, "final": initial},
        "B": {"first": initial, "proposal": rule, "final": rule_fallback},
        "C": {
            "first": rule or initial,
            "proposal": candidate,
            "final": candidate if adopt_candidate else rule_fallback,
        },
    }


def _registered(registration):
    if (
        registration.get("mode") != "synthetic"
        or not _is_digest(registration.get("registration_sha256"))
        or type(registration.get("source_limit")) is not int
    ):
        raise ValueError("an independently registered synthetic protocol is required")
    location = Path(registration["scoring_directory"])
    policy = registration["policy"]
    budget = policy["budget"]
    if (
        not location.is_absolute()
        or location.resolve() != location
        or policy.keys()
        != {"converter", "rules", "projection", "offline_proposer", "budget", "fallback"}
        or not all(
            _is_digest(policy[name])
            for name in ("converter", "rules", "projection", "offline_proposer")
        )
        or policy["fallback"] != "B-to-A,C-to-B"
        or budget != {"rounds": 2, "seconds": 120, "memory_bytes": 1_610_612_736, "paid_calls": 0}
    ):
        raise ValueError("invalid preregistered lifecycle or frozen policy")
    if not 0 < len(registration["rows"]) <= registration["source_limit"]:
        raise ValueError("registered sample exceeds its frozen limit")
    rows = {}
    clusters = {}
    for row in registration["rows"]:
        key, cluster = row["id"], row["cluster"]
        split = row.get("split", "holdout")
        if (
            not isinstance(key, str)
            or not key
            or key in rows
            or not isinstance(cluster, str)
            or not cluster
            or sorted(row["order"]) != list(_ARMS)
            or split not in {"holdout", "development"}
            or clusters.get(cluster, split) != split
        ):
            raise ValueError("invalid sample identity, cross-split cluster, or arm order")
        clusters[cluster] = split
        if "weight" in row and (
            type(row["weight"]) not in (int, float)
            or not isfinite(row["weight"])
            or row["weight"] <= 0
        ):
            raise ValueError("invalid preregistered sample weight")
        rows[key] = row
    if any("weight" in row for row in rows.values()) and not all(
        "weight" in row for row in rows.values()
    ):
        raise ValueError("weights must be preregistered for the complete sample")
    return rows


def seal(registration, arms):
    rows = _registered(registration)
    expected = {key for key, row in rows.items() if row.get("split") != "development"}
    if arms.keys() != expected:
        raise ValueError("arm products must cover the preregistered holdout")
    for group in arms.values():
        a, b, c = (group[arm] for arm in _ARMS)
        if group != stage_arms(
            a["first"],
            b["proposal"],
            c["proposal"],
            adopt_rule=b["proposal"] is not None and b["final"] == b["proposal"],
            adopt_candidate=c["proposal"] is not None and c["final"] == c["proposal"],
        ):
            raise ValueError("unsealed arm selection or changed fallback")
    content = {"version": _VERSION, "registration": _digest(registration), "arms": arms}
    return content | {"sha256": _digest(content)}


def _apply_arm_budget(status, over_budget):
    if over_budget and status not in {None, "outside_domain_refusal"}:
        return "timeout"
    return status


def _transition(rows, baseline, variant, phase):
    cells = dict.fromkeys(("pass_pass", "pass_fail", "fail_pass", "fail_fail"), 0)
    costs = {"baseline": 0.0, "variant": 0.0}
    clusters = set()
    weighted_net = 0.0
    total_weight = 0.0
    for row in rows:
        if phase == "final":
            for label, arm in (("baseline", baseline), ("variant", variant)):
                costs[label] += row["costs"][arm]
        if row["reference"] != "complete":
            continue
        if phase == "final":
            old, new = row["final_decisions"][baseline], row["final_decisions"][variant]
        else:
            old, new = (
                _apply_arm_budget(row["phases"][arm][phase], row["over_budget"][arm])
                for arm in (baseline, variant)
            )
        if old is None or new is None or "outside_domain_refusal" in (old, new):
            continue
        old_pass, new_pass = old == "pass", new == "pass"
        cells[f"{'pass' if old_pass else 'fail'}_{'pass' if new_pass else 'fail'}"] += 1
        clusters.add(row["cluster"])
        if "weight" in row:
            weighted_net += row["weight"] * (new_pass - old_pass)
            total_weight += row["weight"]
    paired = sum(cells.values())
    unpaired = len(rows) - paired
    net = cells["fail_pass"] - cells["pass_fail"]
    cost_delta = costs["variant"] - costs["baseline"]
    return {
        "cells": cells,
        "paired": paired,
        "unpaired": unpaired,
        "clusters": len(clusters),
        "net_percentage_points": 100 * net / paired if paired else None,
        "finite_sample_bounds": [
            100 * (net - unpaired) / len(rows),
            100 * (net + unpaired) / len(rows),
        ]
        if rows
        else None,
        "weighted_net_percentage_points": 100 * weighted_net / total_weight
        if total_weight
        else None,
        "paired_weight": total_weight or None,
        "weighted_scope": "eligible_complete_pairs" if total_weight else None,
        "cost": costs if phase == "final" else None,
        "cost_per_net_repair": cost_delta / net if phase == "final" and net > 0 else None,
    }


def _valid_cost(value):
    return type(value) in (int, float) and isfinite(value) and value >= 0


def _is_regression(status, original_status):
    return status == "regression" or (status == "silent_error" and original_status == "pass")


def _score_rows(rows, arms, results, budget_seconds):
    if arms.keys() != results.keys():
        raise ValueError("one verifier result is required for every frozen sample")
    for key in sorted(arms):
        result, group = results[key], arms[key]
        reference = result["reference"]
        if reference not in _REFERENCE:
            raise ValueError("unknown reference status")
        outcomes = result["outcomes"]
        expected_arms = set(_ARMS) if reference == "complete" else set()
        if not isinstance(outcomes, dict) or outcomes.keys() != expected_arms:
            raise ValueError("outcomes must cover each sealed arm with complete references")

        costs = result.get("costs")
        if costs is not None and (
            not isinstance(costs, dict)
            or costs.keys() != set(_ARMS)
            or not all(_valid_cost(value) for value in costs.values())
        ):
            raise ValueError("invalid verifier arm costs")
        if reference != "complete" and costs is None:
            raise ValueError(
                "reference gaps still require actual arm costs, including explicit zero"
            )

        phases, major, final_decisions = {}, {}, {}
        elapsed, over_budget = {}, {}
        for arm in _ARMS:
            sealed = group[arm]
            reports = outcomes.get(arm, {})
            expected = (
                {phase for phase, artifact in sealed.items() if artifact}
                if reference == "complete"
                else set()
            )
            if not isinstance(reports, dict) or reports.keys() != expected:
                raise ValueError("outcomes must cover each sealed phase within its arm")
            phases[arm], major[arm] = {}, {}
            measured_phases = []
            measurements, disqualified = {}, {}
            for phase, artifact in sealed.items():
                outcome = reports.get(phase)
                if outcome is None and phase not in expected:
                    phases[arm][phase], major[arm][phase] = None, False
                    continue
                if not isinstance(outcome, dict) or outcome.get("artifact") != artifact:
                    raise ValueError("outcome differs from the sealed arm artifact")
                status, severe, cost = outcome["status"], outcome["major"], outcome["cost"]
                if (
                    status not in _STATUSES
                    or type(severe) is not bool
                    or (cost is None and costs is None)
                    or (cost is not None and not _valid_cost(cost))
                ):
                    raise ValueError("invalid verifier outcome or unmeasured arm cost")
                if (
                    cost in (0, None)
                    and artifact in measurements
                    and measurements[artifact] != (status, severe)
                ):
                    raise ValueError("reused phase outcome differs from its same-arm measurement")
                measurements[artifact] = (status, severe)
                if severe or status == "major_error":
                    disqualified[artifact] = "major_error"
                elif _is_regression(status, final_decisions.get("A")):
                    disqualified.setdefault(artifact, "regression")
                if cost is not None:
                    measured_phases.append(cost)
                major[arm][phase] = severe
                phases[arm][phase] = "major_error" if status == "pass" and severe else status
            measured = fsum(measured_phases)
            elapsed[arm] = measured if costs is None else costs[arm]
            if elapsed[arm] < measured:
                raise ValueError("verifier arm cost is below its measured phases")
            over_budget[arm] = elapsed[arm] > budget_seconds
            final = phases[arm]["final"]
            if final == "pass":
                final = disqualified.get(sealed["final"], final)
            final_decisions[arm] = _apply_arm_budget(final, over_budget[arm])
        yield rows[key] | {
            "reference": reference,
            "phases": phases,
            "major": major,
            "final_decisions": final_decisions,
            "costs": elapsed,
            "over_budget": over_budget,
        }


def score(registration, frozen, results, output, *, leakage=False):
    if seal(registration, frozen["arms"]) != frozen:
        raise ValueError("seal mismatch")
    output = Path(output).resolve()
    if output != Path(registration["scoring_directory"]):
        raise ValueError("the seal is bound to its registered scoring directory")
    invalid = output / "invalidated.json"
    report_path = output / "report.json"
    if leakage:
        output.mkdir(exist_ok=True)
        receipt = {
            "status": "invalidated",
            "seal": frozen["sha256"],
            "reason": "holdout exposure",
            "requires": "new unseen source clusters",
        }
        if invalid.exists():
            if read_json(invalid) != receipt:
                raise ValueError("output already belongs to another study")
        else:
            with invalid.open("xb") as handle:
                handle.write(json_bytes(receipt))
        return receipt
    if invalid.exists():
        raise ValueError("study is invalidated")
    if output.exists():
        raise ValueError("study already revealed or output already reserved")
    budget_seconds = registration["policy"]["budget"]["seconds"]
    rows = list(_score_rows(_registered(registration), frozen["arms"], results, budget_seconds))
    comparisons = {"C_vs_B": ("B", "C"), "C_vs_A": ("A", "C")}
    report = {
        "status": "flow_validation_only",
        "seal": frozen["sha256"],
        "registered": len(rows),
        "reference": dict(Counter(row["reference"] for row in rows)),
        "signoff": {
            arm: {
                "passed": sum(row["final_decisions"][arm] == "pass" for row in rows),
                "registered": len(rows),
            }
            for arm in _ARMS
        },
        "final_decisions": {
            arm: dict(Counter(row["final_decisions"][arm] or "unavailable" for row in rows))
            for arm in _ARMS
        },
        "comparisons": {
            name: _transition(rows, *arms, "final") for name, arms in comparisons.items()
        },
        "attempt_comparisons": {
            phase: {name: _transition(rows, *arms, phase) for name, arms in comparisons.items()}
            for phase in _COMPARISONS[:-1]
        },
        "outcomes": {
            arm: {
                phase: dict(Counter(row["phases"][arm][phase] or "unavailable" for row in rows))
                for phase in _COMPARISONS
            }
            for arm in _ARMS
        },
        "proposal_rejections": {
            "regression": sum(
                _is_regression(row["phases"]["C"]["proposal"], row["final_decisions"]["A"])
                for row in rows
            ),
            "major_error": sum(
                row["major"]["C"]["proposal"] or row["phases"]["C"]["proposal"] == "major_error"
                for row in rows
            ),
        },
        "arm_budget_seconds": budget_seconds,
        "over_budget": {arm: sum(row["over_budget"][arm] for row in rows) for arm in _ARMS},
        "cost_unit": "seconds",
        "total_arm_costs": {arm: sum(row["costs"][arm] for row in rows) for arm in _ARMS},
        "uncertainty": "finite_sample_bounds_only",
    }
    output.mkdir()
    with report_path.open("xb") as handle:
        handle.write(json_bytes(report))
    if invalid.exists():
        raise ValueError("study is invalidated")
    return report


def read_score(output):
    output = Path(output)
    return read_json(
        output / ("invalidated.json" if (output / "invalidated.json").exists() else "report.json")
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--registration", type=Path, required=True)
    parser.add_argument("--seal", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    options = parser.add_mutually_exclusive_group(required=True)
    options.add_argument("--results", type=Path)
    options.add_argument("--invalidate", action="store_true")
    args = parser.parse_args()
    try:
        registration = read_json(args.registration)
        frozen = read_json(args.seal)
        results = read_json(args.results) if args.results else {}
        result = score(registration, frozen, results, args.out, leakage=args.invalidate)
    except (KeyError, OSError, TypeError, ValueError):
        parser.exit(
            2, "Study scoring stopped before export. Verify the private seal and result ledger.\n"
        )
    print(json.dumps({"status": result["status"], "seal": result["seal"]}))


if __name__ == "__main__":
    main()
