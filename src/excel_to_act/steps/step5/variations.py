"""Measure the approved input changes independently of receipt order and case labels."""

from __future__ import annotations

from typing import Any

from excel_to_act.steps.conversion_workflow import read_json
from excel_to_act.steps.step3.exact_cases import _public_digest, _ref


def _value_key(value: Any) -> Any:
    # Excel reads 1 and 1.0 identically. A checkbox value is distinct from either.
    if isinstance(value, bool):
        return ("boolean", value)
    if isinstance(value, list):
        return tuple(_value_key(v) for v in value)
    if isinstance(value, dict):
        return tuple((k, _value_key(v)) for k, v in sorted(value.items()))
    return value


def _values(records: dict) -> dict:
    return {name: _value_key(item["values"]) for name, item in records.items()}


def approved_cases(cases, verified):
    """Verify identities and hashes independently of formal variation coverage."""
    identifiers = set()
    for index, (case, variant) in enumerate(zip(cases, verified, strict=True)):
        trace = read_json(_ref(case["trace"], f"approved case {index + 1} trace")[0])
        case_id = trace.get("case_id")
        if not isinstance(case_id, str) or not case_id or case_id in identifiers:
            raise ValueError("Missing or duplicate variation case ID")
        identifiers.add(case_id)
        public = read_json(_ref(case["public_request"], f"{case_id} approved public request")[0])
        if (set(public) != {"inputs", "external_data"}
                or variant.get("input_sha256") != _public_digest(public["inputs"])
                or variant.get("dependency_sha256") != _public_digest(public["external_data"])
                or variant.get("trace_sha256") != case["trace"]["sha256"]):
            raise ValueError(f"{case_id}: approved inputs, vectors or formula trace changed")
        yield trace, public


def variation_coverage(contract: dict) -> dict:
    """The first approved request is the reference, even if it ran last."""
    domain = contract.get("support_domain", {})
    cases, verified = domain.get("cases"), contract.get("verified_cases")
    if (domain.get("status") != "exact_cases" or not isinstance(cases, list) or len(cases) < 2
            or not isinstance(verified, list) or len(cases) != len(verified)):
        raise ValueError("Step 5 needs a baseline and changed requests approved in Steps 3 and 4")

    results = []
    seen, identifiers = set(), set()
    direct_cases = {}
    single_input_pairs = {}
    varied = set()
    roles = {"source_value": "literals", "external_boundary_input": "vector_positions",
             "calculated_formula": "formulas", "calculated_array_formula": "formulas"}
    union = {kind: set() for kind in roles.values()}
    for index, (trace, public) in enumerate(approved_cases(cases, verified)):
        case_id = trace["case_id"]
        identifiers.add(case_id)
        inputs = _values(public["inputs"])
        vectors = _values(public["external_data"])
        signature = (tuple(sorted(inputs.items())), tuple(sorted(vectors.items())))
        if signature in seen:
            raise ValueError(f"{case_id}: repeated input values do not count as a variation")
        seen.add(signature)
        positions = {kind: set() for kind in union}
        for cell in trace["cells"]:
            group = roles.get(cell["role"])
            if group:
                positions[group].add(cell["address"])
        if not positions["formulas"]:
            raise ValueError(f"{case_id}: no active formulas to compare")
        if not index:
            baseline, base_vectors, base_positions = inputs, vectors, positions
        if inputs.keys() != baseline.keys() or vectors.keys() != base_vectors.keys():
            raise ValueError(f"{case_id}: expand the Step 3 input or vector boundary for all cases")
        changed = sorted(k for k in inputs if inputs[k] != baseline[k])
        changed_vectors = sorted(k for k in vectors if vectors[k] != base_vectors[k])
        # A different selector may be needed to exercise a supplied vector.
        # Keep the baseline counts and show one controlled pair per input.
        if contract.get("external_source_mode") == "rate_file":
            for other_id, (other_inputs, other_vectors) in direct_cases.items():
                differences = [k for k in inputs if inputs[k] != other_inputs[k]]
                if len(differences) <= 1:
                    differences.extend(k for k in vectors if vectors[k] != other_vectors[k])
                    if len(differences) == 1:
                        single_input_pairs.setdefault(differences[0], [other_id, case_id])
            direct_cases[case_id] = inputs, vectors
        # A same-request producer can change many vectors after just one selector changes.
        drivers = changed + changed_vectors if contract.get("external_source_mode") == "rate_file" else (
            changed or changed_vectors)
        varied.update(drivers)
        kind = "baseline" if not index else "single" if len(drivers) == 1 else "combined"
        results.append({"case_id": case_id, "kind": kind, "changed_inputs": drivers,
                        "changed_vectors": changed_vectors,
                        "additional_positions": {k: len(v - base_positions[k]) for k, v in positions.items()}})
        for k in positions:
            union[k].update(positions[k])

    singles = sum(r["kind"] == "single" for r in results)
    single_inputs = {r["changed_inputs"][0] for r in results if r["kind"] == "single"}
    combined = len(results) - singles - 1
    groups = domain.get("variation_groups", {})
    for name in ("boundary", "random"):
        ids = groups.get(name, [])
        if not set(ids) <= identifiers - {results[0]["case_id"]} or len(set(ids)) != len(ids):
            raise ValueError(f"{name} sample is missing or repeats an approved variation")
    if not singles or (len(varied) > 1 and not combined):
        raise ValueError("Step 5 requires a single-input change and, for multiple varied inputs, "
                         "a simultaneous change. Revise the approved Step 3 cases and regenerate Step 4.")
    return {"status": "pass", "baseline_case_id": results[0]["case_id"], "case_count": len(cases),
            "single_count": singles, "combined_count": combined, "changed_inputs": sorted(varied),
            "combined_only_inputs": sorted(varied - single_inputs),
            **({"single_input_pairs": single_input_pairs} if direct_cases else {}),
            "distinct_positions": {k: len(v) for k, v in union.items()},
            "additional_positions": {k: sorted(v - base_positions[k]) for k, v in union.items()},
            "variation_groups": groups, "cases": results}
