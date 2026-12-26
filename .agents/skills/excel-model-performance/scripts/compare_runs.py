"""Reject output drift before computing a relative performance figure."""

import argparse
import hashlib
import json
import math
import statistics
from pathlib import Path


def _timing_reason(old, new, old_data, new_data):
    scopes = {"single": "serial_api_cumulative", "batch": "batch_api"}
    for run, data in ((old, old_data), (new, new_data)):
        if run.get("evidence_level") != "full":
            return "Full labeled evidence is required for an API speedup"
        if run.get("timer_scope") != scopes.get(run["mode"]) or run["mode"] not in scopes:
            return "Missing or incompatible API timer scope"
        if (run.get("results_sha256") != hashlib.sha256(data).hexdigest()
                or run.get("results_bytes") != len(data)):
            return "Result file integrity differs from the timing record"
    for key in ("model_sha256", "model_manifest_sha256", "inputs_sha256", "inputs_bytes", "environment",
                "results_sha256"):
        if not old.get(key) or old[key] != new.get(key):
            return f"Benchmark context changed or missing: {key}"
    if len(old["seconds"]) != len(new["seconds"]) or len(old["seconds"]) < 6:
        return "Use matching sample counts with a first call and at least five repeat calls"
    if any(len(run.get("sample_stats", ())) != len(run["seconds"]) for run in (old, new)):
        return "Per-sample process evidence does not match the timing samples"
    if not all(type(value) in (int, float) and math.isfinite(value) and value > 0
               for run in (old, new) for value in run["seconds"]):
        return "All timing samples must be finite and positive"
    return None


def compare(before, after):
    old, new = [json.loads((folder / "timing.json").read_bytes()) for folder in (before, after)]
    for key in ("inputs_sha256", "cases", "python"):
        if old[key] != new[key]:
            raise ValueError(f"Benchmark context changed: {key}")
    if old["mode"] == "compact":
        raise ValueError("Use a full evidence run as the reference")
    old_data, new_data = [(folder / "results.json").read_bytes() for folder in (before, after)]
    expected, actual = json.loads(old_data), json.loads(new_data)
    if not expected or len(expected) != old["cases"] or len(actual) != len(expected):
        raise ValueError("Incomplete results")
    compact = new["mode"] == "compact"
    for left, right in zip(expected, actual, strict=True):
        if left["status"] != "pass" or not left["targets"] or len(left["cells"]) != left["formula_count"]:
            raise ValueError(f"Invalid reference for {left['case_id']}")
        if compact:
            omitted = ({"cells", "calculated_variables"} if "calculated_variables" in left
                       else {"cells", "raw_inputs", "external_inputs", "branch_hits"})
            left = {k: v for k, v in left.items() if k not in omitted}
        if left != right:
            fields = sorted(k for k in left.keys() | right.keys()
                            if k not in left or k not in right or left[k] != right[k])
            raise ValueError(f"Result drift in {left['case_id']}: {fields}")
    result = dict(cases=len(expected), mode=new["mode"], workers=new.get("workers", 1),
                  baseline_timer_scope=old.get("timer_scope"), timer_scope=new.get("timer_scope"),
                  full_evidence=not compact)
    reason = _timing_reason(old, new, old_data, new_data)
    if reason:
        return dict(result, timing_comparable=False, timing_reason=reason)
    a, b = statistics.median(old["seconds"]), statistics.median(new["seconds"])
    old_warm, new_warm = (statistics.median(run["seconds"][1:]) for run in (old, new))
    result.update(timing_comparable=True, comparison=f"{old['timer_scope']}_vs_{new['timer_scope']}",
                  baseline_seconds=a, seconds=b, cases_per_second=len(expected) / b,
                  speedup=a / b, saved_percent=(1 - b / a) * 100,
                  first_speedup=old["seconds"][0] / new["seconds"][0],
                  warm_speedup=old_warm / new_warm, warm_seconds=new_warm, baseline_warm_seconds=old_warm)
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", type=Path)
    parser.add_argument("after", type=Path)
    args = parser.parse_args()
    print(json.dumps(compare(args.before, args.after), indent=2))
