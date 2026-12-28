"""Check complete scenario, policy-ID and field axes before numerical comparison."""

from itertools import zip_longest


TOLERANCE = 1e-6


def counter(observed, expected):
    unique = set(observed)
    needed = set(expected)
    return {
        "order": sum(1 for a, b in zip(observed, expected) if a != b),
        "missing": len(needed - unique), "extra": len(unique - needed),
        "duplicate": len(observed) - len(unique),
    }


def reconcile(actual, expected):
    import numpy as np

    values, ids, cases, fields = actual
    wanted, expected_ids, expected_cases, expected_fields = expected
    counts = {
        "shape": int(values.shape != wanted.shape or values.dtype.kind != "f")
        + int(ids.shape != expected_ids.shape or ids.dtype.kind not in "iu")
        + int(len(fields) != len(expected_fields)),
        "scenario": counter(cases, expected_cases),
        "policy": dict.fromkeys(("order", "missing", "extra", "duplicate"), 0),
        "field": dict.fromkeys(("order", "missing", "extra", "duplicate"), 0),
    }
    id_pairs = zip(ids, expected_ids) if ids.ndim == 2 else ()
    first_axis = None
    for key, pairing in (("scenario", [(cases, expected_cases)]), ("policy", id_pairs),
                         ("field", zip(fields, expected_fields))):
        for scenario, (got, ref) in enumerate(pairing):
            if key != "scenario":
                for name, count in counter(tuple(got), tuple(ref)).items():
                    counts[key][name] += count
            if first_axis is None:
                for position, (actual_label, expected_label) in enumerate(zip_longest(got, ref)):
                    if actual_label != expected_label:
                        first_axis = {"axis": key, "scenario_index": scenario, "position": position}
                        break
    structural = counts["shape"] + sum(sum(group.values()) for key, group in counts.items() if key != "shape")
    info = {"passed": False, "checked_values": 0, "nonfinite": None, "outside_tolerance": None,
            "axes": counts, "largest_abs": None, "worst": None, "first_difference": first_axis,
            "scenarios": []}
    if structural:
        if first_axis is None:
            info["first_difference"] = {"axis": "shape_or_type"}
        return info
    with np.errstate(invalid="ignore", over="ignore"):
        diff = np.abs(values - wanted)
    finite = np.isfinite(values) & np.isfinite(wanted) & np.isfinite(diff)
    mismatch = (diff > TOLERANCE) | ~finite
    info.update({"checked_values": values.size, "nonfinite": int(np.count_nonzero(~finite)),
                 "outside_tolerance": int(np.count_nonzero((diff > TOLERANCE) & finite))})

    def position(flat):
        s, row, col = np.unravel_index(flat, values.shape)

        def numeric(value):
            return float(value) if np.isfinite(value) else None

        return {"scenario": cases[s][0], "row": int(row), "policy_id": int(ids[s, row]),
                "field": fields[s][col], "actual": numeric(values[s, row, col]),
                "expected": numeric(wanted[s, row, col]), "abs": numeric(diff[s, row, col])}

    finite_diff = np.where(finite, diff, -1)
    if finite.any():
        info["worst"] = position(finite_diff.argmax())
        info["largest_abs"] = info["worst"]["abs"]
    if mismatch.any():
        info["first_difference"] = position(mismatch.argmax())
    info["scenarios"] = [
        {"scenario": case, "checked_values": plane.size,
         "nonfinite": int(np.count_nonzero(~valid)),
         "outside_tolerance": int(np.count_nonzero((plane > TOLERANCE) & valid)),
         "largest_abs": float(finite_plane.max()) if valid.any() else None}
        for (case, *_), plane, valid, finite_plane in zip(cases, diff, finite, finite_diff, strict=True)
    ]
    info["passed"] = not mismatch.any()
    return info
