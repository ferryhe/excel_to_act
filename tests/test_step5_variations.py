"""Finite case coverage is derived from bound values, never inferred from file names."""

import json
from pathlib import Path

import pytest

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.calculation_batch import _requests
from excel_to_act.steps.step3.exact_cases import _public_digest
from excel_to_act.steps.step3.tools.interface import _support_domain
from excel_to_act.steps.step5.variations import variation_coverage


def _contract(tmp_path: Path, entries: list[tuple]) -> dict:
    def save(name, data):
        path = tmp_path / name
        path.write_text(json.dumps(data), encoding="utf-8")
        return {"path": str(path), "sha256": hash_file(path)}

    cases, variants = [], []
    for i, (sex, pay, rate) in enumerate(entries):
        inputs = {key: {"axes": [], "values": value} for key, value in (("sex", sex), ("pay", pay))}
        vectors = {"rate": {"values": [rate, 0.2], "input_sha256": _public_digest(inputs)}}
        cells = [{"address": "Premium!H2", "role": "calculated_formula"},
                 {"address": "Q!A1" if sex == "M" else "Q!B1", "role": "external_boundary_input"},
                 {"address": f"Main!B{pay}", "role": "source_value"}]
        trace = save(f"t{i}.json", {"case_id": f"row{i}", "cells": cells})
        public = save(f"r{i}.json", {"inputs": inputs, "external_data": vectors})
        cases.append({"trace": trace, "public_request": public})
        variants.append({"trace_sha256": trace["sha256"], "input_sha256": _public_digest(inputs),
                         "dependency_sha256": _public_digest(vectors)})
    return {"support_domain": {"status": "exact_cases", "cases": cases}, "verified_cases": variants}


def test_single_and_combined_changes_and_added_inputs(tmp_path):
    contract = _contract(tmp_path, [("M", 10, 0.1), ("F", 10, 0.12), ("F", 20, 0.12)])
    groups = {"boundary": ["row1"], "random": ["row2"], "seed": 20261215}
    contract["support_domain"]["variation_groups"] = groups
    result = variation_coverage(contract)
    assert result["single_count"] == result["combined_count"] == 1
    assert result["combined_only_inputs"] == ["pay"]
    assert result["cases"][1]["changed_inputs"] == ["sex"]
    assert result["cases"][1]["changed_vectors"] == ["rate"]
    assert result["cases"][2]["changed_inputs"] == ["pay", "sex"]
    assert result["additional_positions"] == {
        "literals": ["Main!B20"], "vector_positions": ["Q!B1"], "formulas": []}
    assert result["variation_groups"] == groups
    groups["random"] = ["omitted"]
    with pytest.raises(ValueError, match="random sample"):
        variation_coverage(contract)


def test_direct_vector_can_be_isolated_against_a_nonbaseline_request(tmp_path):
    contract = _contract(tmp_path, [("M", 10, 0.1), ("M", 20, 0.1),
                                    ("F", 20, 0.1), ("F", 20, 0.11)])
    contract["external_source_mode"] = "rate_file"
    result = variation_coverage(contract)
    assert result["single_count"] == 1 and result["combined_count"] == 2
    assert result["combined_only_inputs"] == ["rate", "sex"]
    assert result["single_input_pairs"] == {
        "pay": ["row0", "row1"], "sex": ["row1", "row2"], "rate": ["row2", "row3"]}


def test_direct_rate_only_and_simultaneous_changes(tmp_path):
    contract = _contract(tmp_path, [("M", 10, 0.1), ("M", 10, 0.11), ("F", 10, 0.11)])
    contract["external_source_mode"] = "rate_file"
    result = variation_coverage(contract)
    assert result["cases"][1]["changed_inputs"] == ["rate"]
    assert result["combined_only_inputs"] == ["sex"]
    assert result["cases"][2]["kind"] == "combined"
    path = Path(contract["support_domain"]["cases"][1]["public_request"]["path"])
    path.write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="row1 approved public request"):
        variation_coverage(contract)


@pytest.mark.parametrize("entries, reason", [
    ([("M", 10, 0.1)], "baseline"),
    ([("M", 10, 0.1), ("M", 10.0, 0.1)], "repeated input values"),
    ([("M", 10, 0.1), ("F", 10, 0.1), ("M", 15, 0.1)], "simultaneous"),
    ([("M", 10, 0.1), ("F", 15, 0.1)], "single-input"),
])
def test_incomplete_matrix_cannot_pass(tmp_path, entries, reason):
    with pytest.raises(ValueError, match=reason):
        variation_coverage(_contract(tmp_path, entries))


def test_trial_verifies_bindings_without_granting_variation_coverage(tmp_path):
    contract = _contract(tmp_path, [("M", 10, 0.1), ("F", 15, 0.1)])
    layout = tmp_path / "input_layout.json"
    layout.write_text(json.dumps({"variable_contract": contract, "branch_catalog": {}}), encoding="utf-8")
    assert [row["case_id"] for row in _requests(tmp_path)] == ["row0", "row1"]
    with pytest.raises(ValueError, match="single-input"):
        variation_coverage(contract)
    (tmp_path / "r1.json").write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="row1 approved public request"):
        _requests(tmp_path)


def test_random_sample_requires_seed():
    domain = {"status": "exact_cases", "trace_binding": "post_discovery",
              "tolerances": {"absolute": 1e-12, "relative": 1e-12},
              "cases": [{k: {"path": k, "sha256": "0" * 64}
                         for k in ["trace", "raw_request", "public_request", "producer", "plan", "profile"]}],
              "variation_groups": {"random": ["row1"]}}
    with pytest.raises(ValueError, match="seed"):
        _support_domain({"support_domain": domain})
    domain["variation_groups"]["seed"] = 7
    assert _support_domain({"support_domain": domain}) == domain
