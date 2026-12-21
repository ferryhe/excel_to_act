"""Measure selected outcomes, keeping design exceptions out of the numerator."""

import json
from pathlib import Path

from excel_to_act.steps.conversion_workflow import hash_bytes, hash_file, read_json
from excel_to_act.steps.step3.calculation import _parse_reference


class BranchCoverageGaps(ValueError):
    def __init__(self, coverage):
        self.coverage = coverage
        super().__init__("Uncovered Step 5 branches need cases or a reviewed Step 3 exclusion: "
                         + ", ".join(coverage["gaps"]))


def branch_coverage(catalog, evidence, *, verified_exceptions=None):
    sites = catalog["sites"]
    exceptions = catalog["exclusions"]
    observed = {site: [[], []] for site in sites}
    seen = set()
    for case, hits in evidence:
        if not case or case in seen or not isinstance(hits, dict) or hits.keys() - sites.keys():
            raise ValueError(f"Missing, duplicate or unknown branch evidence at {case}")
        seen.add(case)
        for site, mask in hits.items():
            if type(mask) is not int or mask not in (1, 2, 3):
                raise ValueError(f"Invalid branch mask at {case} / {site}")
            for i in (0, 1):
                if mask & (1 << i):
                    observed[site][i].append(case)
    if not seen:
        raise ValueError("Branch coverage needs case evidence")
    missed, rows = [], {}
    for site, arms in observed.items():
        rows[site] = dict(zip(sites[site]["arms"], arms, strict=True))
        missed.extend(f"{site}/{arm}" for arm, cases in rows[site].items() if not cases)
    unexpected = exceptions.keys() - set(missed)
    if unexpected:
        raise ValueError(f"Remove stale branch exceptions: {sorted(unexpected)}")
    verified = set(verified_exceptions or ())
    if any(arm.endswith("/fallback") for arm in exceptions):
        raise ValueError("A fallback requires a verified exception test or a normal case")
    if verified - catalog.get("exception_tests", {}).keys() or any(
            not arm.endswith("/fallback") for arm in verified):
        raise ValueError("Verified exception tests must be declared fallback arms")
    stale_tests = verified - set(missed)
    if stale_tests:
        raise ValueError(f"Remove stale verified exception tests: {sorted(stale_tests)}")
    gaps = sorted(set(missed) - exceptions.keys() - verified)
    report = dict(status="blocked" if gaps else "pass", case_count=len(seen), sites=len(sites),
                  both=sum(all(arms) for arms in observed.values()), outcomes=len(sites)*2,
                  covered=len(sites)*2-len(missed), gaps=gaps, exclusions=exceptions,
                  exception_verified=sorted(verified & set(missed)), evidence=rows)
    if "guard_conflicts" in catalog:
        conflicts = catalog["guard_conflicts"]
        contradicted = conflicts.keys() - set(missed)
        if contradicted:
            raise ValueError(f"Branch evidence contradicts the execution plan: {sorted(contradicted)}")
        remaining = sorted(set(missed) - conflicts.keys())
        report["reachability"] = {
            "guard_conflicts": conflicts,
            "unobserved_error_handlers": [arm for arm in remaining if arm.endswith("/fallback")],
            "unknown": [arm for arm in remaining if not arm.endswith("/fallback")],
            "outcomes_without_conflicts": report["outcomes"] - len(conflicts),
        }
    return report


def _model_result(record):
    ref = record["model_result"]
    path = Path(ref["path"])
    if hash_file(path) != ref["sha256"]:
        raise ValueError("Branch evidence no longer matches the reconciled model result")
    return read_json(path)


def _same_value(actual, expected):
    if type(expected) in (int, float):
        return type(actual) in (int, float) and actual == expected
    return type(actual) is type(expected) and actual == expected


def verified_exception_tests(catalog, reports, *, source_sha256, bundle_manifest_sha256, records,
                             external_bindings=()):
    """Bind one dedicated fault receipt to each reviewed handler and its normal control."""
    tests = catalog.get("exception_tests", {})
    cases = {record["case_id"]: record for record in records}
    probes = {}
    for report in reports:
        path = Path(report).resolve(strict=True)
        raw = path.read_bytes()
        data = json.loads(raw)
        arm = data.get("arm") if isinstance(data, dict) else None
        if not isinstance(arm, str) or arm not in tests or arm in probes:
            raise ValueError(f"{path}: undeclared or duplicate exception test: {arm}")
        spec = tests[arm]
        site = arm.rsplit("/", 1)[0]
        target = catalog["sites"][site]
        control_id = spec["case_id"]
        if control_id not in cases:
            raise ValueError(f"{arm}: missing reconciled control case {control_id}")
        expected = {"source_sha256": source_sha256, "bundle_manifest_sha256": bundle_manifest_sha256,
                    "case_id": control_id, "cell": target["origin"], "original_formula": target["formula"],
                    "forced_cell": spec["forced_cell"], "forced_value": spec["forced_value"],
                    "excel": spec["expected"], "python": spec["expected"],
                    "match": True, "included_in_coverage": False}
        for key, value in expected.items():
            if key not in data or not _same_value(data[key], value):
                raise ValueError(f"{path}: {arm} missing or inconsistent {key}")
        hits = data.get("branch_hits")
        if not isinstance(hits, dict) or type(hits.get(site)) is not int or hits[site] != 2:
            raise ValueError(f"{arm}: injected calculation did not select the fallback")
        normal = _model_result(cases[control_id])
        values = {k.casefold(): v for group in ("raw_inputs", "cells") for k, v in normal.get(group, {}).items()}
        for binding in external_bindings:
            vector = normal.get("external_inputs", {}).get(binding["variable_id"])
            addresses = binding["addresses"]
            if isinstance(vector, list) and len(vector) == len(addresses):
                for address, value in zip(addresses, vector, strict=True):
                    values.setdefault(address.casefold(), value)
        control = data.get("control")
        if normal.get("branch_hits", {}).get(site) != 1 or not isinstance(control, dict):
            raise ValueError(f"{arm}: missing normal control")
        for cell in (target["origin"], spec["forced_cell"]):
            ref = _parse_reference(cell, "")
            key = (ref.address if ref and ref.single and ref.sheet else cell).casefold()
            if cell not in control or key not in values or not _same_value(control[cell], values[key]):
                raise ValueError(f"{arm}: control differs from {control_id} at {cell}")
        digest = hash_file(path)
        if digest != hash_bytes(raw):
            raise ValueError(f"{arm}: fault evidence changed during verification")
        probes[arm] = {"arm": arm, "path": str(path), "sha256": digest, **expected}
    missing = tests.keys() - probes.keys()
    if missing:
        raise ValueError("Exception branch tests missing for: " + ", ".join(sorted(missing)))
    return {"status": "pass" if probes else "not_applicable", "included_in_coverage": False,
            "probes": [probes[key] for key in sorted(probes)], "verified_arms": sorted(probes)}


def verified_branch_coverage(layout, records, verified_exceptions=None, *, scope=None):
    if "branch_catalog" not in layout:
        return None  # Historical bundles predate conditional evidence.

    evidence = ((record["case_id"], _model_result(record).get("branch_hits")) for record in records)
    coverage = branch_coverage(layout["branch_catalog"], evidence, verified_exceptions=verified_exceptions)
    if scope is not None:
        # Preserve the full catalog and distinguish finite-domain absence from a failed test.
        missing = [arm for arm in coverage["gaps"]
                   if arm.endswith("/fallback") and arm.rsplit("/", 1)[0] in scope.expected]
        if missing:
            raise BranchCoverageGaps({**coverage, "gaps": missing})
        coverage["outside_exact_cases"] = coverage["gaps"]
        coverage.update(status="pass", gaps=[], basis="verified_output_traces")
    elif coverage["gaps"]:
        raise BranchCoverageGaps(coverage)
    return coverage


def verify_branch_acceptance(layout, records, reports, source_sha256, manifest_sha256, *, scope=None):
    exceptions = verified_exception_tests(layout.get("branch_catalog", {}), reports, records=records,
                                          source_sha256=source_sha256, bundle_manifest_sha256=manifest_sha256,
                                          external_bindings=layout.get("external_bindings", ()))
    coverage = verified_branch_coverage(layout, records, exceptions["verified_arms"], scope=scope)
    return {"branch_coverage": coverage, "exception_branch_tests": exceptions}
