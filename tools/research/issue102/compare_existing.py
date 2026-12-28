"""Pair the pinned wheel with the existing Step 3, 4 and 5 test workbooks."""

import argparse
from contextlib import closing
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from test_step3_calculation import _formula_workbook
from test_step4_external_inputs import _external_workflow, _json

from excel_to_act import formualizer_engine as native
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.native_policy import has_native_macro_policy
from excel_to_act.steps.step3.calculation import FormulaEvaluator
from excel_to_act.steps.step4.discovery import discover_active_trace
from excel_to_act.steps.step4.external_inputs import capture_external_inputs
from verify_reads import check, read


def step3(workbook_type, folder):
    source = _formula_workbook(folder / "formula.xlsx")
    digest = hash_file(source)
    with closing(FormulaEvaluator(source, track_branch_sites=True)) as python:
        result = python.evaluate_cell("Main", 1, 4, dependency=False)
        assert result == 7
        formula = python.workbook["Main"]["D1"].value
        external = python.workbook["Main"]["D15"].value
        branches = python.branches
    try:
        native.load(workbook_type, source)
    except native.Rejected as exc:
        first_difference = str(exc)
        assert "#NAME?" in first_difference and "[External.xlsx]Sheet1" in first_difference
    else:
        raise AssertionError("Expected the pinned loader to reject the fixture's external reference")
    assert hash_file(source) == digest
    return {"source_sha256": digest, "target": "Main!D1", "formula": formula, "python": result,
            "python_branches": branches, "unrelated_formula": {"Main!D15": external},
            "external_overrides": [], "first_difference": first_difference}


def step4(folder):
    root, source = _external_workflow(folder, {"external.rate": "Rates!B2:B3"}, "Rates!A2:A3",
                                      generation_ready=True, use_rates=True)
    source_digest = hash_file(source)
    rates = folder / "rates.json"
    _json(rates, {"schema_version": "step4.rate_inputs.v1", "source_sha256": source_digest,
                  "scenario_sha256": "d" * 64, "age_keys": [0, 1],
                  "values": {"external.rate": [3, 4]}})
    blocked = discover_active_trace(root, formualizer_preview=True)
    assert blocked["status"] == "blocked" and "no Step 4 external capture" in blocked["reason"]
    capture = capture_external_inputs(root, rates)
    assert capture["status"] == "pass", capture
    captured = read(Path(capture["artifact"]))
    before = {path: hash_file(path) for path in root.rglob("*") if path.is_file()}
    comparison = discover_active_trace(root, formualizer_preview=True)
    assert comparison["status"] == "match" and comparison["engine"] == "formualizer", comparison
    assert comparison["source_sha256"] == source_digest == hash_file(source)
    assert comparison["external_capture_sha256"] == capture["artifact_sha256"]
    assert captured["source_sha256"] == source_digest and captured["external_values"] == {"external.rate": [3, 4]}
    assert comparison["targets"] == {"T_GP": {"selector": "GP", "python": 6, "formualizer": 6, "matches": True}}
    assert before == {path: hash_file(path) for path in root.rglob("*") if path.is_file()}
    return {"source_sha256": source_digest, "capture_sha256": capture["artifact_sha256"],
            "rate_file_sha256": hash_file(rates), "formula_cuts": captured["formula_cut_members"],
            "external_values": captured["external_values"], "target": "GP (Premium!J1)",
            "before_capture": blocked["reason"], "after_capture": comparison["targets"]["T_GP"]}


def step5(workbook_type, pytest_case):
    project = pytest_case / "project"
    source = project / "input" / "matrix.xlsx"
    oracle_root = project / "workflow" / "stage5"
    digest = hash_file(source)
    targets = {address: native.position(address) for address in ("Model!B2", "Model!B3", "Model!B4", "Model!C1")}
    workbook = native.load(workbook_type, source)
    cases = []
    for case, attempt, value in (("saved", 1, 10), ("increased", 2, 15), ("restored", 1, 10)):
        receipt = oracle_root / f"oracle-attempt-{attempt:04d}" / "excel_oracle.json"
        excel = read(receipt)
        assert excel["engine"] == "Microsoft Excel" and excel["status"] == "pass" and has_native_macro_policy(excel)
        assert excel["source_sha256"] == excel["source_copy_sha256"] == digest
        override, = excel["input_overrides"]
        assert override["qualified_address"] == "Model!A1" and override["value"] == value
        assert excel["applied_inputs"]["Model!A1"]["value"] == value
        extent = excel["ranges"]["Model!B1:C4"]
        expected = {name: extent["values"][row - 1][col - 2] for name, (_, row, col) in targets.items()}
        formulas = {name: extent["formulas"][row - 1][col - 2] for name, (_, row, col) in targets.items()}
        with closing(FormulaEvaluator(source, track_branch_sites=True)) as python:
            python.workbook["Model"]["A1"].value = value
            actual = {name: python.evaluate_cell(*coord, dependency=False) for name, coord in targets.items()}
            assert formulas == {name: python.cells[name]["formula"] for name in targets}
            branches = python.branches
        observed, calls = native.evaluate(workbook, "targets", targets, [(("Model", 1, 1), value)])
        check(actual, expected)
        check(observed, expected)
        cases.append({"scenario": case, "edit": {"Model!A1": value}, "excel_receipt_sha256": hash_file(receipt),
                      "formula_text": formulas, "excel": expected, "python": actual, "formualizer": observed,
                      "python_branches": branches, "api_calls": calls})
    assert hash_file(source) == digest
    return {"source_sha256": digest, "external_overrides": [], "matched": sum(len(row["excel"]) for row in cases),
            "cases": cases}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pytest_case", type=Path, help="Temporary directory from the existing native Rust trial test")
    args = parser.parse_args()
    workbook_type = native.probe()
    with TemporaryDirectory(prefix="issue102-existing-") as directory:
        folder = Path(directory)
        (folder / "step4").mkdir()
        result = {"formualizer_version": native.PIN, "step3": step3(workbook_type, folder),
                  "step4": step4(folder / "step4"), "step5": step5(workbook_type, args.pytest_case)}
    print(json.dumps(result, indent=2))
