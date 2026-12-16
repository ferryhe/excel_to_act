"""Measure selected outcomes, keeping design exceptions out of the numerator."""

from pathlib import Path

from excel_to_act.steps.conversion_workflow import hash_file, read_json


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


def verified_exception_tests(catalog, reports):
    """Verify dedicated error-injection probes that stay outside branch coverage."""
    fallback_arms = list(catalog.get("exception_tests", {}))
    sites = catalog.get("sites", {})
    probes = []
    for report in reports:
        path = Path(report)
        data = read_json(path)
        if data.get("included_in_coverage") is not False:
            raise ValueError(f"{path}: exception probes must stay outside branch coverage")
        required = ("source_sha256", "forced_cell", "forced_value", "cell", "original_formula",
                    "control", "excel", "python", "match")
        missing_keys = [key for key in required if key not in data]
        if missing_keys:
            raise ValueError(f"{path}: incomplete exception probe: {missing_keys}")
        if not data["match"] or data["excel"] != data["python"]:
            raise ValueError(f"{path}: native Excel and Python disagree on the injected error")
        probes.append({"path": str(path), "cell": data["cell"],
                       "forced_cell": data["forced_cell"], "source_sha256": data["source_sha256"]})
    required_cells = []
    for arm in fallback_arms:
        site = arm.rsplit("/", 1)[0]
        origin = sites.get(site, {}).get("origin")
        if origin is None or not any(probe["cell"] == origin for probe in probes):
            required_cells.append(arm)
    if required_cells:
        raise ValueError("Exception branch tests missing for: " + ", ".join(required_cells))
    return {"status": "pass" if probes else "not_applicable", "included_in_coverage": False,
            "probes": probes, "verified_arms": fallback_arms}


def verified_branch_coverage(layout, records, verified_exceptions=None):
    if "branch_catalog" not in layout:
        return None  # Historical bundles predate conditional evidence.

    def cases():
        for record in records:
            ref = record["model_result"]
            path = Path(ref["path"])
            if hash_file(path) != ref["sha256"]:
                raise ValueError("Branch evidence no longer matches the reconciled model result")
            yield record["case_id"], read_json(path).get("branch_hits")

    coverage = branch_coverage(layout["branch_catalog"], cases(), verified_exceptions=verified_exceptions)
    if coverage["gaps"]:
        raise ValueError("Uncovered Step 5 branches need cases or a reviewed Step 3 exclusion: "
                         + ", ".join(coverage["gaps"]))
    return coverage
