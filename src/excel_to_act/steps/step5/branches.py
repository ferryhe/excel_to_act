"""Measure selected outcomes, keeping design exceptions out of the numerator."""

from pathlib import Path

from excel_to_act.steps.conversion_workflow import hash_file, read_json


def branch_coverage(catalog, evidence):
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
    gaps = sorted(set(missed) - exceptions.keys())
    report = dict(status="blocked" if gaps else "pass", case_count=len(seen), sites=len(sites),
                  both=sum(all(arms) for arms in observed.values()), outcomes=len(sites)*2,
                  covered=len(sites)*2-len(missed), gaps=gaps, exclusions=exceptions, evidence=rows)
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


def verified_branch_coverage(layout, records):
    if "branch_catalog" not in layout:
        return None  # Historical bundles predate conditional evidence.

    def cases():
        for record in records:
            ref = record["model_result"]
            path = Path(ref["path"])
            if hash_file(path) != ref["sha256"]:
                raise ValueError("Branch evidence no longer matches the reconciled model result")
            yield record["case_id"], read_json(path).get("branch_hits")

    coverage = branch_coverage(layout["branch_catalog"], cases())
    if coverage["gaps"]:
        raise ValueError("Uncovered Step 5 branches need cases or a reviewed Step 3 exclusion: "
                         + ", ".join(coverage["gaps"]))
    return coverage
