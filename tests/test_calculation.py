from copy import deepcopy

import pytest

from excel_to_act.steps.calculation import classify_calculations
from excel_to_act.steps.step3.operators import formula_program


def _formula(expression, origin, fill=None):
    return {
        "origin": origin,
        "fill": fill or origin,
        "program": formula_program(expression, origin, projection=False),
    }


def _calculation(shape, source, *formulas):
    return {
        "output": {"shape": shape, "sources": [source]},
        "execution": "review",
        "formulas": list(formulas),
    }


def test_classifies_shapes_without_overwriting_stage_three_risks():
    calculations = {
        "map": _calculation([3], "Calc!A3:A5", _formula("=F3*2", "Calc!A3", "Calc!A3:A5")),
        "state": _calculation([3], "Calc!B3:B5", _formula("=B2+A3", "Calc!B3", "Calc!B3:B5")),
        "lookup": _calculation(
            [], "Calc!C3", _formula("=IFERROR(VLOOKUP(B3,T!$D$1:$E$5,2,FALSE),0)", "Calc!C3"),
        ),
        "total": _calculation([], "Calc!D3", _formula("=SUM(B3:B5)+1", "Calc!D3")),
        "scalar": _calculation([], "Calc!E3", _formula("=MIN(A3,1)", "Calc!E3")),
        "transpose": _calculation(
            [3, 2], "Calc!A7:B9", _formula("=TRANSPOSE(T!D1:F2)", "Calc!A7"),
        ),
    }
    objects = {
        "map": {"source_role": "derived", "execution": "review",
                "issues": ["unconfirmed row axis", "incomplete formula coverage"]},
        "state": {"source_role": "derived", "execution": "review", "group": ["state"],
                  "issues": ["unresolved cycle or forward dependency"], "observed_cases": 0},
        "old": {"source_role": "derived", "execution": "table_map"},
        "input": {"source_role": "raw", "execution": "input"},
    }
    design = {"ontology": {"calculations": calculations}, "object_analysis": {"objects": objects}}
    original = deepcopy(design)
    result = classify_calculations(design)
    assert result["total"] == result["classified"] == 7
    assert result["previously_classified"] == 1
    assert result["newly_classified"] == 6
    assert result["methods"] == dict.fromkeys(
        ["row_map", "row_recurrence", "lookup", "reduction", "scalar", "transpose", "table_map"], 1,
    )
    details = result["objects"]
    assert details["map"]["optimization"] == "batch_source_rows"
    assert details["map"]["risks"] == ["unconfirmed row axis", "incomplete formula coverage"]
    assert "No checked case observed this object." in details["state"]["risks"]
    assert details["state"]["optimization"] == "ordered_row_evaluation"
    assert all(row["evidence"] and row["optimization_ready"] is False for row in details.values())
    assert design == original


@pytest.mark.parametrize(
    ("calculation", "group", "reason"),
    [
        (_calculation([3], "Calc!B3:B5", _formula("=B3+1", "Calc!B3", "Calc!B3:B5")),
         [], "own current or later output"),
        (_calculation([3], "Calc!B3:B5", _formula("=B4+1", "Calc!B3", "Calc!B3:B5")),
         [], "own current or later output"),
        (_calculation([3], "Calc!B3:B5", _formula("=SUM($B$2:$B$3)", "Calc!B3", "Calc!B3:B5")),
         [], "overlapping range"),
        (_calculation([3], "Calc!B3:B5", _formula("=A3+1", "Calc!B3", "Calc!B3:B4")),
         [], "cover the source exactly once"),
        (_calculation([3], "Calc!B3:B5", _formula("=A3+1", "Calc!B3", "Calc!B3:B5"),
                      _formula("=A4+2", "Calc!B4")),
         [], "cover the source exactly once"),
        (_calculation([3], "Calc!B3:B5", _formula("=B2+1", "Calc!B3", "Calc!B3:B5")),
         ["x", "other"], "cycle spans multiple objects"),
        (_calculation([3], "Calc!B3:B5", _formula("=INDIRECT(A3)", "Calc!B3", "Calc!B3:B5")),
         ["x"], "no proven earlier-row read"),
        (_calculation([3, 2], "Calc!A7:B9", _formula("=TRANSPOSE(T!D1:E3)", "Calc!A7")),
         [], "not a verified single transposed block"),
    ],
)
def test_retains_review_for_unverified_schedules(calculation, group, reason):
    result = classify_calculations({
        "object_analysis": {"objects": {"x": {"source_role": "derived", "group": group}}},
        "ontology": {"calculations": {"x": calculation}},
    })
    assert result["classified"] == 0
    detail = result["objects"]["x"]
    assert detail["method"] == "review"
    assert detail["optimization"] is None
    assert any(reason in risk for risk in detail["risks"])


def test_accepts_an_earlier_absolute_anchor_after_a_separate_seed():
    result = classify_calculations({"ontology": {"calculations": {
        "x": _calculation([3], "Calc!A3:A5", _formula("=1", "Calc!A3"),
                          _formula("=$A$3+B4", "Calc!A4", "Calc!A4:A5")),
    }}})
    detail = result["objects"]["x"]
    assert detail["method"] == "row_recurrence"
    assert "Step 3 object dependency evidence is unavailable." in detail["risks"]


def test_legacy_design_degrades_without_formula_templates():
    assert classify_calculations({})["total"] == 0
    result = classify_calculations({"object_analysis": {"objects": {
        "prior": {"source_role": "derived", "execution": "scalar"},
        "unknown": {"source_role": "derived", "execution": "review"},
        "raw": {"source_role": "raw", "execution": "input"},
    }}})
    assert result["total"] == 2
    assert result["classified"] == result["previously_classified"] == 1
    assert result["methods"] == {"review": 1, "scalar": 1}
