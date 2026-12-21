from types import SimpleNamespace

import pytest

from excel_to_act.steps import seven_stage
from excel_to_act.steps.step5 import output_scope as scoped
from excel_to_act.steps.step5.branches import BranchCoverageGaps, verified_branch_coverage


def test_scope_replays_nested_decisions_in_source_order_and_rejects_changed_masks():
    def node(op, *args):
        return SimpleNamespace(op=op, args=args)

    x = node("literal")
    program = node("if", node("if", x, x, x), node("ifna", x, x), x)
    outer, inner, fallback = "x:1:if", "x:2:if", "x:3:ifna"
    tree = scoped._decisions(program, iter([outer, inner, fallback]))
    scope = scoped.OutputScope.__new__(scoped.OutputScope)
    scope.roots = {"model!A1"}
    scope.programs = {"model!A1": ("x", tree)}
    scope.formulas = set()
    scope.expected = scoped.defaultdict(int)
    scope.cases = {}
    trace = {"case_id": "base", "cells": [{"address": "Model!A1", "role": "calculated_formula"},
                                            {"address": "Model!B1", "role": "calculated_formula"}],
             "edges": [], "branches": [
                 {"formula_cell": "Model!A1", "function": "IF", "selected_argument": 2},
                 {"formula_cell": "Model!A1", "function": "IF", "selected_argument": 1},
                 {"formula_cell": "Model!A1", "function": "IFNA", "selected_argument": 1}]}
    hits = {outer: 1, inner: 2, fallback: 1}
    scope.check_case(trace, hits)
    assert scope.formulas == {"model!A1"}
    assert scope.expected == hits
    with pytest.raises(ValueError, match="outcomes differ"):
        scope.check_case(trace, {outer: 2, inner: 1, fallback: 1})
    with pytest.raises(ValueError, match="Missing or inconsistent"):
        scope.check_case({**trace, "branches": trace["branches"][:-1]}, hits)


def test_finite_scope_keeps_unobserved_catalog_and_blocks_active_fallback(tmp_path):
    from excel_to_act.steps.conversion_workflow import hash_file, json_bytes

    key = "x:1:ifna"
    sites = {key: {"arms": ["normal", "fallback"]}, "y:1:if": {"arms": ["true", "false"]}}
    layout = {"branch_catalog": {"sites": sites, "exclusions": {}, "exception_tests": {key + "/fallback": {}}}}
    path = tmp_path / "model.json"
    path.write_bytes(json_bytes({"branch_hits": {key: 1}}))
    records = [{"case_id": "a", "model_result": {"path": str(path), "sha256": hash_file(path)}}]
    scope = SimpleNamespace(expected={key: 1})
    with pytest.raises(BranchCoverageGaps):
        verified_branch_coverage(layout, records, scope=scope)
    with pytest.raises(BranchCoverageGaps):
        verified_branch_coverage(layout, records, [key + "/fallback"])
    result = verified_branch_coverage(layout, records, [key + "/fallback"], scope=scope)
    assert result["covered"] == 1 and result["outcomes"] == 4
    assert result["outside_exact_cases"] == ["y:1:if/false", "y:1:if/true"]


def test_replay_rechecks_source_inputs_and_report_identity(tmp_path, monkeypatch):
    source = tmp_path / "a.json"
    source.write_bytes(b"data")
    calls = []

    def verify(report, *_):
        calls.append(report)
        if seven_stage.hash_file(source) != expected:
            raise ValueError("changed")

    expected = seven_stage.hash_file(source)
    monkeypatch.setattr(seven_stage, "_replay_stage5", verify)
    monkeypatch.setattr(seven_stage, "_last_replay", None)
    report = {"output_scope": {"cases": 2}}
    for _ in range(2):
        seven_stage._require_stage5(report, "s", "m")
    assert len(calls) == 1
    seven_stage._require_stage5({**report, "revision": 2}, "s", "m")
    assert len(calls) == 2
    source.write_bytes(b"edit")
    with pytest.raises(ValueError, match="changed"):
        seven_stage._require_stage5({**report, "revision": 2}, "s", "m")


def test_failed_if_condition_does_not_consume_the_next_sibling_decision(tmp_path):
    from collections import defaultdict
    from contextlib import closing

    from openpyxl import Workbook

    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    source = tmp_path / "errors.xlsx"
    with closing(Workbook()) as book:
        sheet = book.active
        sheet.title = "Main"
        sheet["A1"], sheet["B1"] = 1, 0
        sheet["C1"] = "=IFERROR(IF(A1/B1,1,2)+IF(A1>0,4,5),3)"
        book.save(source)
    with closing(FormulaEvaluator(source)) as evaluator:
        assert evaluator.evaluate_cell("Main", 1, 3) == 3
        events = list(reversed(evaluator.branches))
    assert events[-1]["condition_error"] == "#DIV/0!"
    masks = defaultdict(int)
    with pytest.raises(ValueError, match="Rebuild the source trace"):
        scoped._replay([("c:2:if", [(), ()]), ("c:3:if", [(), ()]), ("c:1:iferror", [(), ()])],
                       events[:-1], defaultdict(int))
    scoped._replay([("c:2:if", [(), ()]), ("c:3:if", [(), ()]), ("c:1:iferror", [(), ()])],
                   events, masks)
    assert not events and masks == {"c:3:if": 1, "c:1:iferror": 2}
    scoped._replay([("cell:1:if", [(), ()])], [], masks, cell_error=True)
    assert "cell:1:if" not in masks
    with pytest.raises(ValueError, match="Rebuild the source trace"):
        scoped._replay([("cell:1:if", [(), ()]), ("cell:2:if", [(), ()])],
                       [{"function": "IF", "selected_argument": 1}], defaultdict(int), cell_error=True)
