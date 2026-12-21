"""Reject output drift before computing a relative performance figure."""

import argparse
import json
import statistics
from pathlib import Path


def compare(before, after):
    def load(directory, name):
        return json.loads((directory / name).read_bytes())

    old, new = [load(folder, "timing.json") for folder in (before, after)]
    for key in ("inputs_sha256", "cases", "python"):
        if old[key] != new[key]:
            raise ValueError(f"Benchmark context changed: {key}")
    if old["mode"] == "compact":
        raise ValueError("Use a full evidence run as the reference")
    expected, actual = [load(folder, "results.json") for folder in (before, after)]
    if len(expected) != old["cases"] or len(actual) != len(expected):
        raise ValueError("Incomplete results")
    compact = new["mode"] == "compact"
    for left, right in zip(expected, actual, strict=True):
        if left["status"] != "pass" or len(left["cells"]) != left["formula_count"]:
            raise ValueError(f"Invalid reference for {left['case_id']}")
        if compact:
            omitted = ({"cells", "calculated_variables"} if "calculated_variables" in left
                       else {"cells", "raw_inputs", "external_inputs", "branch_hits"})
            left = {k: v for k, v in left.items() if k not in omitted}
        if left != right:
            fields = sorted(k for k in left.keys() | right.keys()
                            if k not in left or k not in right or left[k] != right[k])
            raise ValueError(f"Result drift in {left['case_id']}: {fields}")
    a, b = statistics.median(old["seconds"]), statistics.median(new["seconds"])
    result = dict(cases=len(expected), mode=new["mode"], workers=new.get("workers", 1),
                  baseline_seconds=a, seconds=b, cases_per_second=len(expected) / b,
                  speedup=a / b, saved_percent=(1 - b / a) * 100, full_evidence=not compact)
    if min(len(old["seconds"]), len(new["seconds"])) >= 4:
        old_warm, new_warm = (statistics.median(run["seconds"][1:]) for run in (old, new))
        result.update(first_speedup=old["seconds"][0] / new["seconds"][0],
                      warm_speedup=old_warm / new_warm, warm_seconds=new_warm, baseline_warm_seconds=old_warm)
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("before", type=Path)
    parser.add_argument("after", type=Path)
    args = parser.parse_args()
    print(json.dumps(compare(args.before, args.after), indent=2))
