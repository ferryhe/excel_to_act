import json
from pathlib import Path

import pytest

from excel_to_act.schemas.step3_ontology import Formula, ModelOntology
from excel_to_act.steps.step3.calculation import _Parser
from excel_to_act.steps.step3.objects import ObjectAnalysis
from excel_to_act.steps.step3.ontology import _templates, build_ontology, ontology_markdown
from excel_to_act.steps.step3.operators import branch_catalog, formula_program, lower_program
from excel_to_act.steps.step4.modular_compiler import bind_ontology


def test_formula_fill_keeps_gaps_absolute_references_and_boundaries():
    mapping = {"source_members": ["S!D10", "S!D4", "S!D3", "S!D5"],
               "equation_family_id": "charge"}
    formulas = {"s!d3": "=C3*$B$1", "s!d4": "=C4*$B$1",
                "s!d5": "=C5*2", "s!d10": "=C10*2"}
    rules = _templates(mapping, formulas)
    assert [(r["fill"], r["expression"]) for r in rules] == [
        ("S!D3:D4", "=C3*$B$1"), ("S!D5", "=C5*2"), ("S!D10", "=C10*2")]
    formulas.pop("s!d5")
    with pytest.raises(ValueError, match="missing source formula"):
        _templates(mapping, formulas)


def example(tests=None):
    def variable(role, ref):
        return dict(role=role, kind="scalar", shape=[], axes=[], source_extents=[{"ref": ref}],
                    dependencies=[], error_policy="preserve", initial_condition=None)

    plan = {"variables": {"amount": variable("raw", "S!A1"),
                          "charge": variable("derived", "S!B1")},
            "source_mappings": [{"source_members": ["S!B1"], "variable_id": "charge",
                                 "module_id": "cost", "equation_family_id": "service"}],
            "source": {"source_sha256": "a" * 64}, "selection_basis": "static_candidate"}
    trace = {"cells": [{"address": "S!B1", "sheet": "S", "formula": "=A1*0.1"}]}
    design = {"targets": [{"target_id": "fee", "result_order": 0, "shape": [],
                           "selector": "Fee", "start_cells": ["S!B1"], "value_type": "number"}],
              "object_model": {"profiles": {"rate_shock": {"amount": "P"}},
                               "objects": {"charge": {"business_formula": "amount * 0.1",
                                                      "unit": "currency"}}},
              "tool_interface": {"objects": [{"variable_id": "amount", "required": True,
                                             "value_type": "number", "mutability": "mutable"}]}}
    if tests is not None:
        design["object_model"]["exception_tests"] = tests
        trace["cells"][0]["formula"] = "=IFNA(A1,0)"
    analysis = ObjectAnalysis(plan, design).finish(trace)
    report = {"object_analysis": analysis, "design": design,
              "analysis": {"artifacts": {"semantic_plan": {"sha256": "b" * 64}}}}
    return build_ontology(plan, trace, report)


def test_only_reviewed_error_handlers_can_use_fault_evidence():
    arm = "charge:1:ifna/fallback"
    rule = dict(reason="Lookup can fail", case_id="saved", forced_cell="S!A1",
                forced_value={"excel_error": "#N/A"}, expected=0)
    tests = {arm: rule}
    raw = example(tests)
    raw.update(case_ids=["saved"], request_hashes={"saved": "a"*64})
    model = ModelOntology.model_validate(raw)
    catalog = branch_catalog(model, exception_tests=tests)
    assert catalog["sites"]["charge:1:ifna"]["formula"] == "=IFNA(A1,0)"
    with pytest.raises(ValueError, match="Error fallbacks"):
        branch_catalog(model, {arm: "skip"})
    for invalid in ({"charge:1:ifna/normal": rule}, {"unknown/fallback": rule}, {arm: "no binding"},
                    {arm: dict(rule, case_id="missing")}, {arm: dict(rule, forced_cell="S!B1")},
                    {arm: dict(rule, forced_cell="S!A1:A2")}, {arm: dict(rule, forced_value=0)},
                    {arm: dict(rule, forced_value={"excel_error": "#VALUE!"})}):
        with pytest.raises(ValueError):
            branch_catalog(model, exception_tests=invalid)


def test_ontology_connects_inputs_calculations_and_named_results():
    model = example()
    assert model["inputs"]["amount"]["binding"] == "request"
    assert model["outputs"]["fee"]["refs"] == ["charge"]
    calc = model["calculations"]["charge"]
    assert calc["inputs"] == [{"ref": "amount", "offsets": []}]
    assert calc["output"]["unit"] == "currency"
    assert calc["business_formula"] == "amount * 0.1"
    assert calc["formulas"][0]["expression"] == "=A1*0.1"
    report = "\n".join(ontology_markdown(model))
    assert "S!B1" in report
    assert "Step 4 classifies calculations" in report and "Step 5 compiles" in report
    assert ModelOntology.model_validate_json(json.dumps(model)).model_dump() == model


def test_ontology_rejects_missing_inputs_and_unbound_results():
    model = example()
    del model["inputs"]["amount"]
    with pytest.raises(ValueError, match="unknown input"):
        ModelOntology.model_validate(model)
    model = example()
    model["outputs"]["fee"]["refs"] = ["unknown"]
    with pytest.raises(ValueError, match="unbound output"):
        ModelOntology.model_validate(model)


def test_schema_matches_runtime():
    schema = Path("schemas/step3_ontology.schema.json")
    assert json.loads(schema.read_bytes()) == ModelOntology.model_json_schema()


@pytest.mark.parametrize("origin,filled,op", [
    ("=J10/(1+Interest)^($B10-0.5)", "=J12/(1+Interest)^($B12-0.5)", "discount"),
    ("=IF(C10>105,D9,MIN(VLOOKUP(C10,Q,MATCH(Sex,Names,0),FALSE),1))",
     "=IF(C12>105,D11,MIN(VLOOKUP(C12,Q,MATCH(Sex,Names,0),FALSE),1))", "if"),
    ("=SUM(T9:OFFSET(T9,Term-1,0))", "=SUM(T11:OFFSET(T11,Term-1,0))", "sum"),
    ("=SUMPRODUCT($A$1:$A10,'Rate table'!B$1:B10)", "=SUMPRODUCT($A$1:$A12,'Rate table'!B$1:B12)",
     "sumproduct"),
    ('=IFERROR(INDIRECT(A$7&"Fix"),#N/A)', '=IFERROR(INDIRECT(A$7&"Fix"),#N/A)', "iferror"),
    ("=D9", "=D11", "previous"), ("=D$9", "=D$9", "cell"),
    ("=Table!D9", "=Table!D11", "cell"), ("=1/(2+Rate)^B10", "=1/(2+Rate)^B12", "divide"),
])
def test_operator_fill_preserves_excel_semantics(origin, filled, op):
    program = formula_program(origin, "S!D10", projection=True)
    rule = Formula(family_id="test", origin="S!D10", fill="S!D10:D12", expression=origin, program=program)
    assert rule.program.op == op
    assert lower_program(rule.program, 12) == _Parser(filled, "S").parse()


def test_operator_binding_is_complete_and_rejects_stale_or_invalid_rules():
    raw = example()
    plan = {"source": {"source_sha256": "a" * 64},
            "variables": {"amount": {"role": "raw", "shape": []}, "charge": {"role": "derived", "shape": []}},
            "source_mappings": [{"source_members": ["S!B1"], "variable_id": "charge", "equation_family_id": "service"}]}
    model = ModelOntology.model_validate(raw)
    formula = model.calculations["charge"].formulas[0]
    assert bind_ontology(model, plan, "b"*64) == {"s!B1": lower_program(formula.program, 1, keep_anchors=True)}
    with pytest.raises(ValueError, match="different workbook or semantic plan"):
        bind_ontology(model, plan, "c"*64)
    formula = raw["calculations"]["charge"]["formulas"][0]
    formula["fill"] = "S!B1:B2"
    with pytest.raises(ValueError, match="duplicate ontology binding"):
        bind_ontology(ModelOntology.model_validate(raw), plan, "b"*64)
    formula["fill"] = "S!B1"
    for invalid in ({"op": "lookup", "args": []}, {"op": "unknown", "args": []}, None):
        formula["program"] = invalid
        with pytest.raises(ValueError):
            ModelOntology.model_validate(raw)
    formula["program"] = {"op": "unsupported", "value": "unavailable"}
    with pytest.raises(ValueError, match="unavailable"):
        bind_ontology(ModelOntology.model_validate(raw), plan, "b"*64)
    assert bind_ontology(ModelOntology.model_validate(raw), plan, "b"*64, observed_formulas=set()) == {}
    formula["family_id"] = "different"
    with pytest.raises(ValueError, match="duplicate ontology binding"):
        bind_ontology(ModelOntology.model_validate(raw), plan, "b"*64, observed_formulas=set())


def test_operation_keeps_mixed_anchors_on_each_range_endpoint():
    rule = Formula(family_id="mixed", origin="S!D10", fill="S!D10:D12",
                   expression="=SUM($A10:B$12)+$D9",
                   program=formula_program("=SUM($A10:B$12)+$D9", "S!D10", projection=True))
    node = lower_program(rule.program, 12, keep_anchors=True)
    assert node[2][2][0][2] == (((12, True), (1, False)), ((12, False), (2, True)))
    assert node[3][2] == (((11, True), (4, False)),)
    raw = rule.model_dump()
    del raw["program"]["args"][0]["args"][0]["args"][1]["column_relative"]
    del raw["program"]["args"][1]["column_relative"]
    legacy_rule = Formula.model_validate(raw)
    legacy = lower_program(legacy_rule.program, 12, keep_anchors=True)
    assert legacy[2][2][0][2] == (((12, True), (1, False)), ((12, False), (2, None)))
    assert legacy[3][2] == (((11, True), (4, None)),)
    assert lower_program(legacy_rule.program, 12) == _Parser("=SUM($A12:B$12)+$D11", "S").parse()
