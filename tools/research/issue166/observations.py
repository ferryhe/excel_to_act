"""Verifier-side observation checks, reusing Step 5 reconciliation primitives."""

from graphlib import TopologicalSorter
from math import isfinite

from excel_to_act.steps.step5 import workflow as step5


def normalized(records):
    if not isinstance(records, dict):
        raise ValueError("observations must be source-addressed")
    result = {step5._address_key(address): record for address, record in records.items()}
    if len(result) != len(records):
        raise ValueError("duplicate observation address")
    return result


def _value_missing(value):
    if isinstance(value, (list, tuple)):
        return any(_value_missing(item) for item in value)
    return type(value) is float and not isfinite(value)


def check_references(oracle, trace, addresses, names, reference, abs_tol, rel_tol):
    """Verify independently produced reference values before looking at a trial result."""
    cells, _ = step5._oracle_range_cells(oracle)
    targets = oracle.get("named_targets", {})
    expected_cells = {step5._address_key(address) for address in addresses}
    independent = normalized(reference["cells"])
    independent_targets = reference["targets"]
    if (
        expected_cells != independent.keys()
        or not expected_cells <= cells.keys()
        or names != independent_targets.keys()
        or not names <= targets.keys()
    ):
        raise ValueError("missing critical reference coverage")
    pairs = [(cells[key]["value"], independent[key]) for key in independent]
    for name in names:
        record = targets[name]
        if "value" not in record:
            raise ValueError("missing critical reference value")
        native = step5._with_native_errors(
            record["value"], record.get("excel_errors", record.get("excel_error"))
        )
        pairs.append((native, independent_targets[name]))
    if any(_value_missing(left) or _value_missing(right) for left, right in pairs):
        raise ValueError("missing critical reference value")
    if any(not step5._matches(left, right, abs_tol, rel_tol) for left, right in pairs):
        raise ValueError("independent reference conflict")
    if reference["paths"] != trace.get("execution_paths"):
        raise ValueError("independent reference path conflict")
    return {"cells": independent, "targets": independent_targets}


def independent_mismatches(reference, model, tolerances):
    """Check each recorded value directly against the independent reference."""
    groups = (
        ("formula_value", "address", reference["cells"], normalized(model["cells"])),
        ("target_value", "target", reference["targets"], model.get("targets")),
    )
    abs_tol, rel_tol = tolerances["absolute"], tolerances["relative"]
    return [
        {"kind": kind, locator: key, "reference": "independent"}
        for kind, locator, expected, observed in groups
        if isinstance(observed, dict)
        for key, value in expected.items()
        if key in observed and not step5._matches(observed[key], value, abs_tol, rel_tol)
    ]


def compare(
    manifest,
    trace,
    model,
    oracle,
    addresses,
    formulas,
    names,
    target_specs,
    tolerances,
    implementation=(),
):
    """Return private comparison evidence with the same value and path rules as Step 5."""
    abs_tol, rel_tol = tolerances["absolute"], tolerances["relative"]
    native_cells, _ = step5._oracle_range_cells(oracle)
    model_cells = normalized(model["cells"])
    targets, target_faults, compared_targets = step5._compare_named_targets(
        names,
        model.get("targets"),
        oracle.get("named_targets"),
        target_specs,
        abs_tol,
        rel_tol,
        reject_extra=True,
    )
    count, identities, _, _, cell_faults = step5._compare_active_formula_members(
        addresses,
        native_cells,
        model_cells,
        formulas,
        abs_tol,
        rel_tol,
        reject_extra=True,
    )
    paths, path_faults = step5._execution_path_comparison(
        manifest,
        trace,
        model,
        addresses,
        include_gaps=True,
    )
    coverage = (
        compared_targets == len(names)
        and count == identities == len(addresses)
        and paths["status"] in {"verified", "failed"}
        and not paths.get("unobserved_count")
    )
    faults = [*target_faults, *cell_faults, *path_faults]
    first = step5._first_divergence(faults, trace, list(implementation), model_cells, native_cells)
    return {
        "status": "pass" if coverage and not faults else "fail",
        "coverage": coverage,
        "paths": paths,
        "first_divergence": first,
        "mismatches": faults,
        "targets": targets,
    }


def localize(comparison, trace, target_cells, authorized):
    """Require a unique upstream formula candidate for every observed disagreement."""
    if not comparison["coverage"]:
        raise ValueError("incomplete observation coverage")
    first = comparison["first_divergence"]
    if comparison["status"] == "pass" and first is None:
        return None
    if not isinstance(first, dict) or first.get("status") != "located":
        raise ValueError("unresolved first divergence")
    key = step5._address_key(first["address"])
    mismatched = set()
    for item in comparison["mismatches"]:
        if item["kind"] == "target_value" and item.get("target") in target_cells:
            mismatched.add(target_cells[item["target"]])
        elif item["kind"] in {"formula_value", "execution_path", "execution_source_read"}:
            mismatched.add(step5._address_key(item["address"]))
        else:
            raise ValueError("divergence is outside the research modification boundary")
    cells = normalized({item["address"]: item for item in trace["cells"]})
    if len(cells) != len(trace["cells"]):
        raise ValueError("ambiguous trace cell identity")
    dependencies = step5._active_dependency_graph(trace, cells)
    ancestors = {}
    for address in TopologicalSorter(dependencies).static_order():
        ancestors[address] = dependencies[address].union(
            *(ancestors[source] for source in dependencies[address])
        )
    roots = {address for address in mismatched if not ancestors.get(address, set()) & mismatched}
    if roots != {key} or cells[key].get("role") != "calculated_formula":
        raise ValueError("first divergence cannot identify a unique formula node")
    if key != step5._address_key(authorized):
        raise ValueError("first divergence is outside the whitelist")
    outputs = sorted(
        name
        for name, address in target_cells.items()
        if key == address or key in ancestors[address]
    )
    if not outputs:
        raise ValueError("located node does not map to an approved output")
    return {
        "address": cells[key]["address"],
        "source_formula": cells[key]["formula"],
        "dependencies": sorted(dependencies[key]),
        "outputs": outputs,
    }
