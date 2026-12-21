from contextlib import closing
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.datavalidation import DataValidation
import pytest

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.calculation import FormulaEvaluator
from excel_to_act.steps.step5 import supplement
from excel_to_act.steps.step5 import workflow as step5


def test_if_condition_error_does_not_count_as_selected_branch():
    cells = [
        {"address": "Sheet!A1", "sheet": "Sheet", "formula": "=IFERROR(IF(1/0,1,2),3)", "value": 3},
        {"address": "Sheet!B1", "sheet": "Sheet", "formula": "=IF(FALSE,1)", "value": False},
    ]
    assert supplement._branches(cells, [
        {"formula_cell": "Sheet!A1", "function": "IF", "condition_error": "#DIV/0!", "selected_argument": None},
        {"formula_cell": "Sheet!A1", "function": "IFERROR", "caught_error": "#DIV/0!", "selected_argument": 2},
        {"formula_cell": "Sheet!B1", "function": "IF", "condition": False, "selected_argument": None},
    ]) == {("Sheet!A1", "1:iferror", "2"), ("Sheet!B1", "1:if", "2")}


def test_historical_child_formula_error_replays_the_successful_sibling(tmp_path):
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet["A1"], sheet["B1"] = 0, True
        sheet["C1"], sheet["D1"] = "=IF(1/A1,10,20)+IF(B1,30,40)", "=IFERROR(C1,0)"
        book.save(source)
    request = {"case_id": "sample", "inputs": {"Sheet!A1": 0}, "targets": {"Result": "Sheet!D1"}, "rates": {}}
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_cell("Sheet", 1, 4, dependency=False) == 0
        historical = {"cells": list(evaluator.cells.values()), "dynamic_ranges": evaluator.dynamic_ranges,
                      "branches": [row for row in evaluator.branches if "condition_error" not in row]}
    with pytest.raises(ValueError, match="need source replay"):
        supplement._branches(historical["cells"], historical["branches"])
    model, branches, _ = supplement._evaluate(source, request, historical=historical)
    assert model["targets"] == {"Result": 0}
    assert branches == {("Sheet!C1", "2:if", "1"), ("Sheet!D1", "1:iferror", "2")}


@pytest.mark.parametrize(("handler", "error"), [("IFERROR", "1/0"), ("IFNA", "#N/A")])
def test_historical_caught_error_cannot_hide_misassigned_sibling_if(tmp_path, handler, error):
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        book.active["A1"] = f"={handler}(IF({error},10,20)+IF(TRUE,IF(FALSE,30,40),50),60)"
        book.save(source)
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_cell("Sheet", 1, 1, dependency=False) == 60
        historical = {"cells": list(evaluator.cells.values()), "dynamic_ranges": evaluator.dynamic_ranges,
                      "branches": [row for row in evaluator.branches if "condition_error" not in row]}
    assert [row["selected_argument"] for row in historical["branches"]] == [1, 2, 2]
    with pytest.raises(ValueError, match="need source replay after a caught error"):
        supplement._branches(historical["cells"], historical["branches"])
    request = {"case_id": "sample", "inputs": {}, "targets": {"Result": "Sheet!A1"}, "rates": {}}
    model, branches, _ = supplement._evaluate(source, request, historical=historical)
    assert model["targets"] == {"Result": 60}
    assert branches == {("Sheet!A1", f"1:{handler.lower()}", "2"),
                        ("Sheet!A1", "3:if", "1"), ("Sheet!A1", "4:if", "2")}


def test_historical_caught_error_with_all_if_events_replays_without_source():
    cells = [{"address": "Sheet!A1", "sheet": "Sheet", "value": 60,
              "formula": "=IFERROR(IF(TRUE,1,2)+IF(FALSE,30,40)+1/0,60)"}]
    events = [{"formula_cell": "Sheet!A1", "function": "IF", "selected_argument": 1},
              {"formula_cell": "Sheet!A1", "function": "IF", "selected_argument": 2},
              {"formula_cell": "Sheet!A1", "function": "IFERROR", "selected_argument": 2, "caught_error": "#DIV/0!"}]
    assert supplement._branches(cells, events) == {("Sheet!A1", "1:iferror", "2"),
                                                   ("Sheet!A1", "2:if", "1"), ("Sheet!A1", "3:if", "2")}


def test_nested_ifs_distinguish_new_path_from_approved_trace(tmp_path):
    source = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["B1"], sheet["C1"] = False, False, True
    sheet["D1"] = "=IF(A1,IF(B1,1,2),IF(C1,3,4))"
    book.save(source)
    cells = [{"address": "Sheet!D1", "sheet": "Sheet", "formula": sheet["D1"].value, "value": 3}]
    approved = supplement._branches(cells, [
        {"formula_cell": "Sheet!D1", "function": "IF", "selected_argument": 2},
        {"formula_cell": "Sheet!D1", "function": "IF", "selected_argument": 1},
    ])
    request = {"case_id": "supplement-01", "inputs": {"Sheet!A1": True}, "rates": {},
               "targets": {"Result": "Sheet!D1"}}
    model, new, ranges = supplement._evaluate(source, request)
    assert model["targets"] == {"Result": 2}
    assert approved == {("Sheet!D1", "1:if", "2"), ("Sheet!D1", "3:if", "1")}
    assert new - approved == {("Sheet!D1", "1:if", "1"), ("Sheet!D1", "2:if", "2")}
    assert supplement._path_digest(approved, set()) != supplement._path_digest(new, ranges)


def test_dynamic_range_path_preserves_formula_order_and_repeated_reads(tmp_path):
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet["A1"], sheet["B1"], sheet["D1"], sheet["D2"] = 0, 1, 30, 80
        sheet["E1"] = "=SUM(OFFSET($D$1,A1,0))-SUM(OFFSET($D$1,B1,0))"
        book.save(source)
    request = {"case_id": "sample", "targets": {"Result": "Sheet!E1"}, "rates": {}}
    outputs, paths = [], []
    for a, b in [(0, 1), (1, 0), (0, 0)]:
        model, branches, ranges = supplement._evaluate(source, {**request, "inputs": {"Sheet!A1": a, "Sheet!B1": b}})
        outputs.append(model["targets"]["Result"])
        paths.append(supplement._path_digest(branches, ranges))
    assert outputs == [-50, 50, 0] and len(set(paths)) == 3
    assert ranges == {("Sheet!E1", 1, "Sheet!D1"), ("Sheet!E1", 2, "Sheet!D1")}
    first = {"formula_cell": "Sheet!E1", "selected_range": "Sheet!D1"}
    other = {"formula_cell": "Sheet!F1", "selected_range": "Sheet!D2"}
    assert supplement._ranges([first, first, other]) == supplement._ranges([other, first, first])


def test_match_short_circuit_records_only_executed_branches_and_checks_legacy_evidence(tmp_path):
    source = tmp_path / "source.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet["A1"], sheet["B1"], sheet["D1"], sheet["D2"] = 0, 0, 0.5, 2
        sheet["E1"] = "=IFERROR(MATCH(1/A1,$D$1:$D$2,IF(B1=0,1,0)),7)"
        book.save(source)
    targets = {"Result": "Sheet!E1"}
    request = {"case_id": "sample", "inputs": {"Sheet!A1": 0}, "targets": targets, "rates": {}}
    model, branches, _ = supplement._evaluate(source, request)
    assert model["targets"] == {"Result": 7}
    assert branches == {("Sheet!E1", "1:iferror", "2")}
    model, branches, _ = supplement._evaluate(source, {**request, "inputs": {"Sheet!A1": 1}})
    assert model["targets"] == {"Result": 1}
    assert branches == {("Sheet!E1", "1:iferror", "1"), ("Sheet!E1", "2:if", "1")}

    sha = wf.hash_file(source)
    raw = {"source_sha256": sha, "input_overrides": [{"qualified_address": "Sheet!A1", "value": 0}]}
    raw_path, trace_path = tmp_path / "raw.json", tmp_path / "trace.json"
    raw_path.write_bytes(wf.json_bytes(raw))
    with closing(FormulaEvaluator(source)) as evaluator:
        evaluator.evaluate_cell("Sheet", 1, 5, dependency=False)
        trace = {"source_sha256": sha, "case_id": "sample", "request_sha256": wf.hash_file(raw_path),
                 "cells": list(evaluator.cells.values()), "branches": evaluator.branches,
                 "dynamic_ranges": evaluator.dynamic_ranges}
    assert all("site" not in row for row in trace["branches"])

    def approve(data):
        trace_path.write_bytes(wf.json_bytes(data))
        cases = [{"raw_request": {"path": str(raw_path), "sha256": wf.hash_file(raw_path)},
                  "trace": {"path": str(trace_path), "sha256": wf.hash_file(trace_path)}}]
        return supplement._approved_evidence(cases, sha, source=source, targets=targets)

    _, (_, historical_branches, _, _) = approve(trace)
    assert historical_branches == {("Sheet!E1", "1:iferror", "2")}
    trace["branches"][0]["selected_argument"] = 1
    with pytest.raises(ValueError, match="differs from source replay"):
        approve(trace)


def test_candidates_recombine_only_observed_values_within_pricing_guards():
    addresses = [f"Main!C{row}" for row in (3, 4, 6, 7, 8)]
    known = [(0, "Male", 30, 10, 1000), (0, "Female", 30, 10, 1000),
             (105, "Male", 1, 1, 1000), (0, "Male", 50, 30, 2000),
             (0, "Male", 30, 10, 500)]
    axes = {address: list(set(values)) for address, values in zip(addresses, zip(*known), strict=True)}
    approved = [dict(zip(addresses, row, strict=True)) for row in known]
    result = supplement._candidates(addresses, axes, approved, 106)
    rows = [tuple(row.values()) for row in result]
    assert len(set(rows)) == len(rows) == 8
    assert set(rows).isdisjoint(known)
    assert {row[1] for row in rows} == {"Male", "Female"}
    assert any(row[0] == 105 for row in rows)
    for age, _, term, pay, _ in rows:
        assert age + term <= 106 and pay <= term
    assert all(value in axes[key] for row in result for key, value in row.items())
    assert supplement._candidates(addresses, {**axes, addresses[0]: [1]}, approved, 106) == []


@pytest.mark.parametrize(("selector", "location", "eligible"), [
    ("GP", "Premium!J1", True), ("GP", "Premium!J2", False), ("Unknown", "Premium!J1", False),
])
def test_pricing_supplement_uses_verified_subset(tmp_path, monkeypatch, selector, location, eligible):
    source = tmp_path / "source.xlsm"
    source.write_bytes(b"fixture workbook")
    sha = wf.hash_file(source)
    workflow = {"source": {"workbook_sha256": sha, "step1_source_copy_path": str(source)}}
    addresses = [f"Main!C{row}" for row in (3, 4, 6, 7, 8)]
    axes = dict(zip(addresses, ([0, 105], ["Male", "Female"], [1, 30], [1, 10], [500, 1000]), strict=True))
    boundary = tmp_path / "input_boundary.json"
    boundary.write_bytes(wf.json_bytes({"sample_boundary": {"case_axes": axes}}))
    layout = {"source_sha256": sha, "variable_contract": {"output_provenance": {"result": {"selector": selector}},
              "support_domain": {"status": "exact_cases", "cases": ["approved"]},
              "input_boundary": {"artifact": {"json": boundary.name, "json_sha256": wf.hash_file(boundary)}}}}
    layout_path = tmp_path / "input_layout.json"
    layout_path.write_bytes(wf.json_bytes(layout))
    revision = {"artifact": {"json": layout_path.name, "json_sha256": wf.hash_file(layout_path)}}
    generation = {"bundle": {"files": {layout_path.name: wf.hash_file(layout_path)}}}
    named = dict(zip(supplement._OUTPUTS, ("Premium!J1", "Premium!H1", "Premium!H3", "Premium!H2"), strict=True))
    monkeypatch.setattr(step5, "_stage4", lambda _: (workflow, revision, generation, tmp_path))
    monkeypatch.setattr(wf, "load_workflow", lambda _: (tmp_path, workflow))
    monkeypatch.setattr(wf, "current_revision", lambda *_: revision)
    monkeypatch.setattr(supplement, "_pricing_guards", lambda _: (addresses, named, 106))
    known = [dict(zip(addresses, row, strict=True)) for row in [(0, "Male", 30, 10, 1000), (105, "Female", 1, 1, 500)]]
    monkeypatch.setattr(supplement, "_approved_evidence", lambda *_, **__: (known, (set(), set(), set(), set())))

    def capture(_source, _sha, requests, _reference, _progress, **checks):
        assert len(requests) == 8 and all(req["targets"] == {"GP": "Premium!J1"} for req in requests)
        assert checks["require_numeric_targets"]
        return {"status": "pass", "results": requests}

    monkeypatch.setattr(supplement, "_capture_report", capture)
    result = supplement.run_supplement(tmp_path, layout, output_targets={selector: location})
    assert (result["status"], len(result["results"])) == (("pass", 8) if eligible else ("not_run", 0))


def test_generic_candidates_require_independent_literal_rules(tmp_path):
    source = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["B1"] = 1, "low"
    numeric = DataValidation(type="whole", operator="between", formula1="1", formula2="2")
    choice = DataValidation(type="list", formula1='"low,high"')
    for rule, address in ((numeric, "A1"), (choice, "B1")):
        sheet.add_data_validation(rule)
        rule.add(address)
    book.save(source)
    axes = {"Sheet!A1": [1, 2], "Sheet!B1": ["low", "high"]}
    approved = [{"Sheet!A1": 1, "Sheet!B1": "low"}, {"Sheet!A1": 2, "Sheet!B1": "low"},
                {"Sheet!A1": 1, "Sheet!B1": "high"}]
    assert supplement._independent_input_rules(source, list(axes))
    assert supplement._candidates(list(axes), axes, approved) == [{"Sheet!A1": 2, "Sheet!B1": "high"}]
    numeric.formula2 = "$B$1"
    book.save(source)
    assert not supplement._independent_input_rules(source, list(axes))


@pytest.mark.parametrize(("native_bool", "require_numeric", "status"), [
    (True, False, "pass"), (1, False, "fail"), (True, True, "fail"),
])
def test_generic_scalar_outputs_can_use_verified_locations(tmp_path, monkeypatch, native_bool, require_numeric, status):
    provenance = {"output_1": {"selector": "Eligible"},
                  "output_2": {"selector": "Tier", "location": "'Sheet'!$C$1"}}
    assert supplement._supplement_targets(provenance, None) == {}
    assert supplement._supplement_targets(provenance, {"Eligible": "Sheet!B1", "Tier": "Sheet!D1"}) == {}
    targets = supplement._supplement_targets(provenance, {"Eligible": "sheet!B1", "Tier": "Sheet!C1"})
    assert targets == {"Eligible": "sheet!B1", "Tier": "Sheet!C1"}

    source = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["B1"], sheet["C1"] = 1, "=A1=3", '=IF(B1,"Gold","Basic")'
    book.save(source)
    source_sha = wf.hash_file(source)
    request = {"case_id": "supplement-01", "inputs": {"Sheet!A1": 3}, "targets": targets, "rates": {}}

    def capture(path, cases, ranges, *, output, check_validation):
        assert path == source and cases == [request] and ranges == ["Sheet!B1:C1"] and check_validation
        row = {**request, "source_sha256": source_sha, "targets": {"Eligible": native_bool, "Tier": "Gold"},
               "cells": {"Sheet!B1": native_bool, "Sheet!C1": "Gold"}, "validation": {"Sheet!A1": True},
               "calculation_state": 0, "engine_settings": {"xlm_preflight": "clear", "automation_security": 3,
                                                          "events_enabled": False}}
        (output / "supplement-01.json").write_bytes(wf.json_bytes(row))

    monkeypatch.setattr(supplement, "capture_scenarios", capture)
    report = supplement._capture_report(source, source_sha, [request], (set(), set(), set(), set()), lambda _: None,
                                        require_all_validation=True, require_numeric_targets=require_numeric)
    result, = report["results"]
    assert result["status"] == report["status"] == status
    if status == "pass":
        assert result["outputs"] == {"Eligible": {"excel": True, "python": True},
                                     "Tier": {"excel": "Gold", "python": "Gold"}}
    elif require_numeric:
        assert result["reason"] == "A candidate output is missing or nonnumeric"
    else:
        assert result["mismatch_count"] == 1


@pytest.mark.parametrize("failure", [None, "mismatch", "validation", "missing_excel"])
def test_exploratory_capture_uses_source_trace_and_requires_excel_agreement(tmp_path, monkeypatch, failure):
    source = tmp_path / "source.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    sheet["A1"] = 2
    sheet["B1"] = "=IF(A1>2,3,5)"
    sheet["C1"] = "=B1+A1"
    sheet["D1"] = "=B1-A1"
    sheet["E1"] = "=C1+D1"
    book.save(source)
    source_sha = wf.hash_file(source)
    request = {"case_id": "supplement-01", "inputs": {"Main!A1": 3}, "rates": {},
               "targets": dict(zip(supplement._OUTPUTS, (f"Main!{column}1" for column in "BCDE"), strict=True))}

    def capture(path: Path, cases, ranges, *, output, check_validation):
        if failure == "missing_excel":
            raise ModuleNotFoundError("Missing pywin32")
        assert path == source and cases == [request] and ranges == ["Main!B1:E1"] and check_validation
        cells = {"Main!B1": 3, "Main!C1": 6, "Main!D1": 0, "Main!E1": 5 if failure == "mismatch" else 6}
        targets = {name: cells[address] for name, address in request["targets"].items()}
        result = {**request, "source_sha256": source_sha, "targets": targets, "cells": cells,
                  "validation": {"Main!A1": failure != "validation"},
                  "calculation_state": 0, "engine_settings": {"xlm_preflight": "clear",
                                                               "automation_security": 3, "events_enabled": False}}
        (output / "supplement-01.json").write_bytes(wf.json_bytes(result))

    monkeypatch.setattr(supplement, "capture_scenarios", capture)
    reference = set(), {("Main!B1", "1:if", "2")}, set(), set()
    report = supplement._capture_report(source, source_sha, [request], reference, lambda _: None)
    assert wf.hash_file(source) == source_sha
    if failure == "missing_excel":
        assert report["status"] == "not_run" and report["results"] == []
        return
    result, = report["results"]
    assert result["candidate_new_branch_count"] == 1
    if failure:
        assert report["status"] == result["status"] == "fail"
        assert "new_branch_count" not in result
    else:
        assert report["status"] == result["status"] == "pass"
        assert report["new_branch_count"] == result["new_branch_count"] == 1
        assert report["new_branch_path_count"] == 1 and result["active_formula_count"] == 4
        assert result["outputs"]["PVLoading"] == {"excel": 6, "python": 6}
