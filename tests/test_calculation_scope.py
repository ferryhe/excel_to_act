"""Public synthetic contracts for Step 4 scope evidence."""

from contextlib import closing
from copy import deepcopy
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator

from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps import calculation_plan, conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step3.operators import formula_program


def input_value(address, axis=None, bounds=None, shape=(), values=(1,)):
    allowed = ({"status": "declared", "minimum": bounds[0], "maximum": bounds[1]}
               if bounds is not None else {"status": "unbounded"})
    return address, axis, allowed, list(shape), values


def calculation(address, *fills, time_origin=None, index_axis=None):
    return address, fills, time_origin, index_axis


def bound_model(tmp_path, inputs, calculations, outputs):
    """Save source formulas and a schema-validated Step 3 contract with stable IDs."""
    book = Workbook()
    book.active.title = "M"
    sheet = book.active
    declarations, ontology_inputs, ontology_calculations, targets, profile = [], {}, {}, [], {}
    for key, (address, axis, allowed, shape, values) in inputs.items():
        local = address.split("!")[1]
        cells = (cell for row in sheet[local] for cell in row) if ":" in local else iter([sheet[local]])
        for cell, raw in zip(cells, values, strict=True):
            cell.value = raw
        value_type = "integer" if allowed["status"] == "declared" else "number"
        profile[key] = {"policy": "P", "scenario": "S", None: "fixed"}[axis]
        declaration = {"variable_id": key, "mutability": "mutable" if axis else "immutable",
                       "value_type": value_type, "required": True, "allow_blank": False,
                       "allowed_range": allowed}
        declarations.append(declaration)
        ontology_inputs[key] = {
            "module": "inputs", "boundary_id": key, "binding": "request" if axis else "fixed_source",
            "value": {"name": key, "kind": "lookup_vector" if shape else "scalar", "shape": shape,
                      "axes": [], "sources": [address], "value_type": value_type, "unit": None},
            "required": True, "allow_blank": False, "allowed_range": allowed,
            "external_policy": None, "default_policy": {"status": "none"}, "variation_axes": {},
        }
    for key, (address, fills, time_origin, index_axis) in calculations.items():
        local = address.split("!")[1]
        shape = [len(sheet[local])] if ":" in local else []
        templates = []
        for fill, expression in fills:
            origin = fill.split(":")[0]
            start = origin.split("!")[1]
            fills_local = fill.split("!")[1]
            cells = (cell for row in sheet[fills_local] for cell in row) if ":" in fills_local else iter([sheet[start]])
            for cell in cells:
                cell.value = Translator(expression, origin=start).translate_formula(cell.coordinate)
            templates.append({"family_id": key, "origin": origin, "fill": fill, "expression": expression,
                              "program": formula_program(expression, origin, projection=time_origin is not None)})
        ontology_calculations[key] = {
            "module": "work", "coverage": None, "inputs": [], "formulas": templates,
            "business_formula": None, "output": {"name": key, "kind": "projection_series" if shape else "scalar",
                                                "shape": shape, "axes": [], "sources": [address],
                                                "unit": None, "value_type": "number"},
            "time_origin": time_origin, "index_axis": index_axis, "initial_condition": None,
            "error_policy": "preserve_excel_error", "execution": "review", "variation_axes": {}, "review": [],
        }
    for index, (target, key) in enumerate(outputs.items(), 1):
        value = ontology_calculations[key]["output"]
        targets.append({"target_id": target, "selector": value["sources"][0], "result_order": index,
                        "shape": value["shape"], "axes": [], "start_cells": value["sources"],
                        "value_type": value["value_type"], "units": None})
    source = tmp_path / "public-scope.xlsx"
    book.save(source)
    book.close()
    signature = workflow.hash_file(source)
    ontology = ModelOntology.model_validate({
        "schema_version": "step3.ontology.v2", "operator_semantics_version": OPERATOR_SEMANTICS_VERSION,
        "source_sha256": signature, "semantic_plan_sha256": "a" * 64,
        "formula_language": "act.operators.v1", "scope": "fixed_trace",
        "case_ids": [], "request_hashes": {}, "dependency_basis": "static",
        "inputs": ontology_inputs, "calculations": ontology_calculations,
        "outputs": {
            target["target_id"]: {"refs": [outputs[target["target_id"]]], "selector": target["selector"],
                                  "result_order": target["result_order"], "shape": target["shape"],
                                  "axes": [], "value_type": target["value_type"], "unit": None,
                                  "start_cells": target["start_cells"]}
            for target in targets
        },
        "review": [],
    }).model_dump(mode="json")
    binding = {"source_sha256": signature, "design_revision": 1, "design_sha256": "b" * 64,
               "design_md_sha256": "c" * 64}
    design = {"source": {"step1_source_copy_path": str(source)},
              "design": {"tool_interface": {"objects": declarations, "support_domain": {
                  "status": "fixed_trace", "active_trace_sha256": "d" * 64,
                  "tolerances": {"absolute": 0, "relative": 0}}},
                  "object_model": {"profiles": {"synthetic": profile}}, "targets": targets},
              "ontology": ontology}
    return design, binding


def scoped_objects(plan):
    return {key: obj["scope_evidence"] for key, obj in plan["objects"].items()}


def life_and_loan(tmp_path):
    inputs = {
        "opening": input_value("M!A1", "policy", (1, 100), values=(80,)),
        "mortality": input_value("M!B1", "scenario", values=(0.05,)),
        "lapse": input_value("M!C1", "scenario", values=(0.1,)),
        "discount": input_value("M!D1", "scenario", values=(0.03,)),
        "interest": input_value("M!E1", "scenario", values=(0.04,)),
        "table": input_value("M!F1:F2", shape=(2,), values=(12, 13)),
    }
    calcs = {
        "cash": calculation("M!A5:A9", ("M!A5:A9", "=$A$1*(1-$B$1)*(1-$C$1)"), time_origin=5),
        "pv": calculation("M!B5:B9", ("M!B5:B9", "=A5/(1+$D$1)^(ROW()-4)"), time_origin=5),
        "balance": calculation("M!C5:C9", ("M!C5", "=$A$1"),
                               ("M!C6:C9", "=C5*(1+$E$1)-10"), time_origin=5),
        "fee": calculation("M!D5:D9", ("M!D5:D9", "=INDEX($F$1:$F$2,IF(ROW()-4<=2,1,2))"), time_origin=5),
        "total": calculation("M!A3", ("M!A3", "=SUM(B5:B9)")),
        "loan": calculation("M!B3", ("M!B3", "=C9")),
        "fees": calculation("M!C3", ("M!C3", "=SUM(D5:D9)")),
    }
    return bound_model(tmp_path, inputs, calcs, {"pv_total": "total", "loan_total": "loan", "fee_total": "fees"})


def test_generation_projects_opt11_reuse_onto_the_bound_object_and_precedent(tmp_path):
    from excel_to_act.steps.step3.calculation import CellRange, _parse_formula
    from excel_to_act.steps.step4.execution_plan import formal_execution_constraints
    from excel_to_act.steps.step4.modular_compiler import SourceCell

    design, binding = bound_model(
        tmp_path, {"amount": input_value("M!A1", "policy"), "other": input_value("M!B1", "scenario")},
        {"value": calculation("M!C1", ("M!C1", "=IF(A1>0,A1*2,0)"))}, {"answer": "value"})
    plan = calculation_plan.build_plan(design, binding)
    assert plan["scope_evidence"]["basis"] == "approved_static_programs"
    assert plan["objects"]["value"]["scope_evidence"]["reuse"]["status"] == "candidate"
    member = {"address": "m!C1", "variable_id": "value", "indices": [], "role": "ordinary_formula"}
    reference = CellRange("M", 1, 1, 1, 1)
    operand_bindings = {reference: [[SourceCell("amount", (), (), "raw_input")]]}
    compiled = {
        "formula_members": {"m!C1": {
            "formula": _parse_formula("=IF(A1>0,A1*2,0)", "M", False)[0],
            "source_family_id": "value", "reference_bindings": operand_bindings, "named_bindings": {}}},
        "calculation_steps": [{"loop_axis": None, "nodes": [{"families": [("value", [member])]}]}],
    }
    scope, targets = {"kind": "approved_saved_scenario"}, {"answer": ("value", [])}
    constraints = formal_execution_constraints(scope, binding, plan, compiled, [member], targets)
    group = constraints["groups"]["value"]
    assert constraints["candidates"]["reuse"]["eligible"] == ["value"]
    assert group["dependencies"] == ["amount"]
    assert group["members"][0]["reads"] == [
        {"address": "m!a1", "guard": ["IF.condition"]}, {"address": "m!a1", "guard": ["IF.true"]}]
    plan["summary"]["operator_semantics_version"] -= 1
    with pytest.raises(ValueError, match="stale operator semantics"):
        formal_execution_constraints(scope, binding, plan, compiled, [member], targets)
    plan["summary"]["operator_semantics_version"] += 1
    operand_bindings[reference] = [[SourceCell("other", (), (), "raw_input")]]
    with pytest.raises(ValueError, match="dependencies conflict"):
        formal_execution_constraints(scope, binding, plan, compiled, [member], targets)


def test_bound_dependency_axes_reuse_and_fixed_lookup_segments(tmp_path):
    design, binding = life_and_loan(tmp_path)
    original = deepcopy(design)
    plan = calculation_plan.build_plan(design, binding)
    scope = scoped_objects(plan)
    assert design == original
    assert plan["scope_evidence"]["schema_version"] == "calculation.scope_evidence.v1"
    assert scope["cash"]["reuse"]["requires_equal"] == ["lapse", "mortality", "opening"]
    assert "discount" in scope["pv"]["reuse"]["requires_equal"]
    assert "interest" in scope["balance"]["reuse"]["requires_equal"]
    assert scope["balance"]["schedule"]["recurrence_group"] == ["balance"]
    assert scope["balance"]["schedule"]["seed_fills"] == ["M!C5"]
    segments = scope["fee"]["reuse"]["lookup_segments"]
    assert [segment["key"] for segment in segments] == [1, 2]
    assert [(segment["periods"]["start"], segment["periods"]["end"]) for segment in segments] == [(1, 2), (3, 5)]
    assert scope["fee"]["reuse"]["fixed_sources"] == ["table"]
    assert scope["total"]["variation"]["axes"] == "PST"
    assert scope["total"]["geometry"]["periods"] is None
    assert scope["total"]["schedule"]["wait_for"] == ["pv"]
    assert "cash" in plan["scope_evidence"]["outputs"]["pv_total"]["period_reads"]
    assert scope["cash"]["geometry"]["periods"]["start"] == 1
    ontology = calculation_plan.classified_ontology(design["ontology"], plan)
    assert ontology["calculations"]["fee"]["classification"]["scope_evidence"] == scope["fee"]


def event_model(tmp_path, lag=0, *, formula=None, detail=False, extra=None):
    inputs = {"boundary": input_value("M!A1", "policy", (2, 2), values=(2,)),
              "lag": input_value("M!B1", "scenario", (lag, lag), values=(lag,))}
    calcs = {
        "event": calculation("M!A5:A10", ("M!A5:A10", formula or "=IF(ROW()-4=$A$1+$B$1,40,0)"), time_origin=5),
        "total": calculation("M!A3", ("M!A3", "=SUM(A5:A10)")),
        **(extra or {}),
    }
    outputs = {"total": "total", **({"detail": "event"} if detail else {})}
    return bound_model(tmp_path, inputs, calcs, outputs)


@pytest.mark.parametrize(("lag", "last"), [(0, 2), (2, 4)])
def test_tail_is_bound_to_the_actual_event_and_retains_full_observability(tmp_path, lag, last):
    design, binding = event_model(tmp_path, lag)
    plan = calculation_plan.build_plan(design, binding)
    scope = scoped_objects(plan)
    report = plan["scope_evidence"]
    out = report["outputs"]["total"]
    assert out["target_only"]["last_required_upper_bound"] == last
    assert out["target_only"]["status"] == report["path"]["target_only"]["status"] == "candidate"
    assert report["path"]["full_detail"]["status"] == "retain"
    assert "event" in out["period_reads"]
    assert scope["event"]["geometry"]["periods"] == {
        "start": 1, "end": 6, "start_inclusive": True, "end_inclusive": True}
    assert out["target_only"]["conditions"] == {
        "event": [{"fill": "M!A5:A10", "active_when": "eq", "neutral_arm": "false", "period": {"constant": 0, "inputs": {"boundary": 1, "lag": 1}}}]
    }
    assert "preserve_branch_and_error_evidence" in report["runtime_checks"]
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        cells = [runner.evaluate_cell("M", row, 1) for row in range(5, 11)]
        assert cells == [40 if period == last else 0 for period in range(1, 7)]
        assert sum(cells[:last]) == runner.evaluate_cell("M", 3, 1) == 40



@pytest.mark.parametrize(("formula", "detail", "extra", "why"), [
    ("=IF(ROW()-4=1,0,10)", False, {}, "no_proven_neutral_suffix"),
    ("=IF(ROW()-4=$A$1+$B$1,40,0)", True, {}, "observable_detail"),
    ("=IF(ROW()-4<=$A$1,40,1/0)", False, {}, "possible_error"),
    ("=IF(ROW()-4<=$A$1,40,INDIRECT(B1))", False, {}, "unresolved_reference"),
    ("=IF(ROW()-4=$A$1+$B$1,40,0)", False,
     {"diagnostic": calculation("M!D5:D10", ("M!D5:D10", "=1/(ROW()-9)"), time_origin=5)},
     "additional_calculation"),
])
def test_counterexamples_retain_full_path(tmp_path, formula, detail, extra, why):
    design, binding = event_model(tmp_path, 2, formula=formula, detail=detail, extra=extra)
    scope = calculation_plan.build_plan(design, binding)["scope_evidence"]
    assert scope["path"]["target_only"]["status"] == "retain"
    assert why in scope["path"]["target_only"]["reasons"]
    assert scope["path"]["target_only"]["last_required_upper_bound"] == (
        None if why == "unresolved_reference" else 6)


def test_unknown_and_observed_axes_are_not_proof(tmp_path):
    design, binding = life_and_loan(tmp_path)
    del design["design"]["object_model"]
    design["object_analysis"] = {"basis": "observed_union", "objects": {
        "cash": {"observed_cases": 2, "input_lineage": ["opening"]}}}
    scope = scoped_objects(calculation_plan.build_plan(design, binding))
    assert scope["cash"]["variation"]["axes"] == "unknown"
    assert "unconfirmed_input_axis" in scope["cash"]["reuse"]["reasons"]
    changed = scoped_objects(calculation_plan.build_plan(design, {**binding, "source_sha256": "different"}))
    assert "unverified_source" in changed["cash"]["reuse"]["reasons"]


def approved_workflow(tmp_path, design, binding):
    workbook = design["source"]["step1_source_copy_path"]
    source = {**design["source"], "workbook_path": workbook, "workbook_sha256": binding["source_sha256"]}
    root, manifest = workflow.create_workflow(tmp_path / "workflow", source)
    workflow._write_manifest(root, {**manifest, "mode": "synthetic_fixture"})
    upstream = {}
    for stage in (1, 2, 3):
        saved = design if stage == 3 else {}
        inputs = {"source_workbook": Path(workbook)} if stage == 1 else {}
        revision = workflow.append_stage_artifact(root, stage, f"stage-{stage}.json", saved, "Synthetic fixture",
                                                  input_stages=upstream, input_files=inputs)
        upstream = {stage: revision["artifact"]}
        for role in ("agent", "human"):
            workflow.record_decision(root, stage, role, "approve", "Synthetic fixture")
    return root


@pytest.mark.parametrize("cyclic", [False, True])
def test_approved_plan_retains_order_for_cross_object_recurrence(tmp_path, cyclic):
    from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator

    formula = "=B6+1" if cyclic else "=B5+1"
    inputs = {"seed": input_value("M!A1", "policy", (10, 10), values=(10,))}
    calcs = {
        "opening": calculation("M!A5:A10", ("M!A5", "=$A$1"), ("M!A6:A10", formula), time_origin=5),
        "closing": calculation("M!B5:B10", ("M!B5:B10", "=A5+1"), time_origin=5),
        "total": calculation("M!A3", ("M!A3", "=SUM(B5:B10)")),
    }
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    root = approved_workflow(tmp_path, design, binding)
    current = calculation_plan.calculate(root)
    plan = workflow.read_json(root / current["artifact"]["json"])
    scope = scoped_objects(plan)
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        if cyclic:
            with pytest.raises(CalculationBlocked, match="active formula cycle"):
                runner.evaluate_cell("M", 3, 1)
            assert "unresolved_feedback" in scope["opening"]["reuse"]["reasons"]
            assert "unresolved_feedback" in scope["closing"]["reuse"]["reasons"]
            assert plan["objects"]["opening"]["axes"] == "review"
        else:
            assert runner.evaluate_cell("M", 3, 1) == 96
            assert scope["opening"]["schedule"]["status"] == "ordered_recurrence"
            assert scope["opening"]["schedule"]["period_offsets"] == {"closing": [-1, -1]}
            assert scope["opening"]["schedule"]["seed_fills"] == ["M!A5"]
            assert scope["closing"]["schedule"]["same_period_wait_for"] == ["opening"]
    evidence = plan["scope_evidence"]
    assert evidence["path"]["target_only"]["status"] == "retain"
    assert evidence["path"]["target_only"]["last_required_upper_bound"] == 6
    assert set(evidence["outputs"]["total"]["period_reads"]) == {"opening", "closing"}
    assert scope["total"]["schedule"]["wait_for"] == ["closing"]


def test_approved_old_plan_and_model_keep_their_binding_on_calculate(tmp_path, monkeypatch):
    design, binding = life_and_loan(tmp_path)
    root = approved_workflow(tmp_path, design, binding)
    manifest, design_rev = workflow.require_stage_approved(root, 3)
    design = workflow.read_json(root / design_rev["artifact"]["json"])
    old = calculation_plan.design_plan(manifest, design_rev, design)
    old.pop("scope_evidence")
    for item in old["objects"].values():
        item.pop("scope_evidence")
    pointer = calculation_plan.save_plan(root, manifest, old, design["ontology"])
    artifact = pointer["artifact"]
    model_rev = workflow.append_stage_artifact(
        root, 4, "model.json", {}, "Previously generated synthetic model",
        input_stages={3: design_rev["artifact"]},
        input_files={f"calculation_plan_{kind}": root / artifact[kind]
                     for kind in calculation_plan.artifact_kinds(pointer)},
    )
    for role in ("agent", "human"):
        workflow.record_decision(root, 4, role, "approve", "Synthetic fixture")
    reads = []
    original_open = Path.open

    def record_open(path, *args, **kwargs):
        reads.append(path)
        return original_open(path, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(Path, "open", record_open)
        old_order = calculation_plan.recommend_batch_order(root)
    assert old_order["available"] and tmp_path / "public-scope.xlsx" not in reads
    before = (root / workflow.MANIFEST_NAME).read_bytes()
    assert calculation_plan.calculate(root)["artifact"] == artifact
    assert (root / workflow.MANIFEST_NAME).read_bytes() == before
    manifest, _ = workflow.require_stage_approved(root, 4)
    assert workflow.upstream_revision_changes(manifest, model_rev) == []
    loaded, bound = calculation_plan.for_generation(root, manifest, design_rev, design)
    assert loaded == old and bound == pointer
    assert calculation_plan.recommend_batch_order(root) == old_order

    # The usual persisted revision checks still reject an edited design and source.
    workbook = tmp_path / "public-scope.xlsx"
    workbook.write_bytes(workbook.read_bytes() + b"changed")
    with pytest.raises(ValueError, match="stale|approval|changed"):
        calculation_plan.calculate(root)
    (root / design_rev["artifact"]["md"]).write_text("Edited design.")
    assert calculation_plan.recommend_batch_order(root)["reason_code"] == "stale"


def test_missing_or_unreadable_workbook_cannot_prove_new_scope(tmp_path):
    design, binding = life_and_loan(tmp_path)
    design["source"]["step1_source_copy_path"] = str(tmp_path / "missing.xlsx")
    scope = scoped_objects(calculation_plan.build_plan(design, binding))
    assert "unverified_source" in scope["cash"]["reuse"]["reasons"]


def test_single_input_interventions_match_the_approved_dependency_scope(tmp_path):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    design, binding = life_and_loan(tmp_path)
    scope = scoped_objects(calculation_plan.build_plan(design, binding))
    changes = {
        "discount": {"M!D1": 0.11}, "mortality": {"M!B1": 0.15}, "lapse": {"M!C1": 0.3},
        "interest": {"M!E1": 0.3},
    }
    source = tmp_path / "public-scope.xlsx"

    def read(overrides):
        trial = tmp_path / "intervention.xlsx"
        with closing(load_workbook(source)) as book:
            for address, value in overrides.items():
                _, local = address.split("!")
                book["M"][local] = value
            book.save(trial)
        with closing(FormulaEvaluator(trial)) as runner:
            return {
                "cash": runner.evaluate_cell("M", 5, 1), "pv": runner.evaluate_cell("M", 5, 2),
                "balance": runner.evaluate_cell("M", 9, 3),
                "fee": [runner.evaluate_cell("M", row, 4) for row in range(5, 10)],
            }

    base = read({})
    for key, overrides in changes.items():
        result = read(overrides)
        for obj in ("cash", "pv", "balance"):
            assert (result[obj] != base[obj]) == (key in scope[obj]["reuse"]["requires_equal"])
        assert result["fee"] == base["fee"] == [12, 12, 13, 13, 13]
    assert read({}) == base


def test_delayed_fee_keeps_its_last_active_period(tmp_path):
    formula = "=IF(ROW()-4>$A$1,IF(ROW()-4<=$A$1+$B$1,2,0),0)"
    design, binding = event_model(tmp_path, 3, formula=formula)
    full = calculation_plan.build_plan(design, binding)["scope_evidence"]
    # A nested start/end guard is outside the proof, so the plan keeps later periods as well.
    assert full["path"]["target_only"]["status"] == "retain"
    assert full["path"]["target_only"]["last_required_upper_bound"] == 6


def test_dynamic_lookup_key_remains_in_the_reuse_inputs(tmp_path):
    inputs = {"key": input_value("M!A1", "scenario", (1, 2)),
              "table": input_value("M!F1:F2", shape=(2,), values=(12, 12))}
    calcs = {"fee": calculation("M!A5:A9", ("M!A5:A9", "=INDEX($F$1:$F$2,$A$1)"), time_origin=5),
             "total": calculation("M!A3", ("M!A3", "=SUM(A5:A9)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    scope = scoped_objects(calculation_plan.build_plan(design, binding))["fee"]
    assert scope["reuse"]["status"] == "candidate"
    assert scope["reuse"]["requires_equal"] == ["key"]
    assert scope["reuse"]["fixed_sources"] == ["table"]
    assert scope["reuse"]["lookup_segments"] == []
    assert scope["variation"]["axes"] == "S"
    assert scope["geometry"]["periods"]["end"] == 5


def test_aggregation_feedback_keeps_the_source_grid(tmp_path):
    inputs = {"seed": input_value("M!A1", "policy")}
    calcs = {
        "periods": calculation("M!A5:A10", ("M!A5", "=$A$1"),
                               ("M!A6:A10", "=A5+$B$3"), time_origin=5),
        "aggregate": calculation("M!B3", ("M!B3", "=SUM(A5:A10)")),
        "result": calculation("M!C3", ("M!C3", "=A10")),
    }
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "result"})
    plan = calculation_plan.build_plan(design, binding)
    scope = scoped_objects(plan)
    assert scope["aggregate"]["schedule"]["wait_for"] == ["periods"]
    assert scope["result"]["schedule"]["wait_for_aggregations"] == ["aggregate"]
    assert scope["result"]["reuse"]["status"] == "retain"
    assert "unresolved_feedback" in scope["result"]["reuse"]["reasons"]
    output = plan["scope_evidence"]["outputs"]["total"]
    assert "periods" in output["period_reads"]
    assert scope["periods"]["geometry"]["periods"]["end"] == 6
    assert output["target_only"]["last_required_upper_bound"] == 6


def test_observed_trace_cannot_replace_an_approved_program(tmp_path):
    design, binding = life_and_loan(tmp_path)
    design["ontology"]["calculations"]["cash"]["formulas"] = []
    design["ontology"]["calculations"]["cash"]["review"] = ["missing program"]
    design["object_analysis"] = {"basis": "observed_union", "objects": {
        "cash": {"observed_cases": 2, "input_lineage": ["opening"]}}}
    scope = scoped_objects(calculation_plan.build_plan(design, binding))["cash"]
    assert scope["reuse"]["status"] == "retain"
    assert "unresolved_step3_evidence" in scope["reuse"]["reasons"]
    assert scope["programs"] == []


def test_guarded_work_items_are_retained_when_another_output_reads_the_tail(tmp_path):
    design, binding = event_model(tmp_path, lag=2, extra={
        "extra": calculation("M!D3", ("M!D3", "=A10")),
    })
    design["design"]["targets"].append(
        {"target_id": "extra", "selector": "M!D3", "result_order": 2, "shape": [],
         "start_cells": ["M!D3"], "value_type": "number", "units": None})
    design["ontology"]["outputs"]["extra"] = {
        "refs": ["extra"], "selector": "M!D3", "result_order": 2, "shape": [], "axes": [],
        "value_type": "number", "unit": None, "start_cells": ["M!D3"],
    }
    plan = calculation_plan.build_plan(design, binding)
    scope = plan["scope_evidence"]
    assert scope["outputs"]["total"]["target_only"]["status"] == "candidate"
    assert scope["outputs"]["extra"]["target_only"]["status"] == "retain"
    assert "event" in scope["outputs"]["extra"]["period_reads"]
    assert scope["path"]["target_only"]["status"] == "retain"
    assert scope["path"]["target_only"]["last_required_upper_bound"] == 6


def test_a_guarded_error_at_the_last_event_remains_due(tmp_path):
    design, binding = event_model(tmp_path, 2, formula="=IF(ROW()-4=$A$1+$B$1,1/0,0)")
    plan = calculation_plan.build_plan(design, binding)
    out = plan["scope_evidence"]["outputs"]["total"]["target_only"]
    assert out["status"] == "candidate" and out["last_required_upper_bound"] == 4
    assert "possible_error" in scoped_objects(plan)["event"]["retention"]["reasons"]
    from excel_to_act.steps.step3.calculation import ExcelError, FormulaEvaluator

    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        assert [runner.evaluate_cell("M", row, 1) for row in range(5, 11)] == [
            0, 0, 0, ExcelError("#DIV/0!"), 0, 0,
        ]
        assert runner.evaluate_cell("M", 3, 1) == ExcelError("#DIV/0!")


def test_new_scope_keeps_a_tied_batch_order(tmp_path):
    inputs = {"policy": input_value("M!A1", "policy"),
              "scenario": input_value("M!B1", "scenario")}
    calcs = {"p": calculation("M!A5", ("M!A5", "=A1+1")),
             "s": calculation("M!B5", ("M!B5", "=B1+1"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"p": "p", "s": "s"})
    root = approved_workflow(tmp_path, design, binding)
    manifest, revision = workflow.require_stage_approved(root, 3)
    approved = workflow.read_json(root / revision["artifact"]["json"])
    old = calculation_plan.design_plan(manifest, revision, approved)
    old.pop("scope_evidence")
    for row in old["objects"].values():
        row.pop("scope_evidence")
    calculation_plan.save_plan(root, manifest, old, design["ontology"])
    before = calculation_plan.recommend_batch_order(root)
    result = calculation_plan.calculate(root)
    after = calculation_plan.recommend_batch_order(root)
    assert after["suggestion"] == before["suggestion"] == "keep_order"
    assert after["reason_code"] == before["reason_code"] == "tie"
    assert after["evidence"]["candidate_counts"] == before["evidence"]["candidate_counts"]
    assert "scope_evidence" in workflow.read_json(root / result["artifact"]["json"])


def test_period_without_confirmed_origin_preserves_the_whole_source_and_no_numeric_bound(tmp_path):
    inputs = {"clock": input_value("M!B5:B10", shape=(6,), values=(1, 2, 3, 4, 5, 6))}
    calcs = {"short": calculation("M!A5:A7", ("M!A5:A7", "=ROW()-4"), time_origin=5),
             "long": calculation("M!C5:C10", ("M!C5:C10", "=B5*10")),
             "total": calculation("M!D3", ("M!D3", "=SUM(A5:A7,C5:C10)")),
             "short_total": calculation("M!E3", ("M!E3", "=SUM(A5:A7)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total", "short": "short_total"})
    source = tmp_path / "public-scope.xlsx"
    with closing(load_workbook(source)) as book:
        book["M"]["B4"] = "Projection Year"
        book["M"]["C4"] = "Long"
        book.save(source)
    design["ontology"]["source_sha256"] = binding["source_sha256"] = workflow.hash_file(source)
    plan = calculate_approved(tmp_path, design, binding)
    assert plan["objects"]["long"]["axes"] == "T"
    long = scoped_objects(plan)["long"]
    assert long["geometry"]["periods"] is None
    assert long["geometry"]["retained_source_ranges"] == ["M!C5:C10"]
    assert long["retention"]["work_items"] == "retain"
    scope = plan["scope_evidence"]
    assert scope["outputs"]["total"]["period_reads"] == ["long", "short"]
    assert scope["outputs"]["short"]["target_only"]["last_required_upper_bound"] == 3
    for record in [scope["outputs"]["total"]["target_only"], *scope["path"].values()]:
        assert record["status"] == "retain"
        assert record["last_required_upper_bound"] is None
        assert "unconfirmed_time_grid" in record["reasons"]


def calculate_approved(tmp_path, design, binding):
    root = approved_workflow(tmp_path, design, binding)
    pointer = calculation_plan.calculate(root)
    return workflow.read_json(root / pointer["artifact"]["json"])


@pytest.mark.parametrize(("fills", "expected"), [
    (("=INDEX($F$1:$F$2,1)", "=INDEX($F$1:$F$2,2)"), [(1, 2, 3), (3, 6, None)]),
    (("=INDEX($F$1:$F$2,1)", "=INDEX($F$1:$F$2,1)"), [(1, 6, None)]),
    (("=INDEX($F$1:$F$2,1)", "=INDEX($F$2:$F$3,1)"), [(1, 2, 3), (3, 6, None)]),
    (("=INDEX($F$1:$F$2,1)", "=INDEX($F$1:$F$2,$B$1)", "=INDEX($F$1:$F$2,1)"),
     [(1, 2, 3), (5, 6, None)]),
    (("=INDEX($F$1:$F$2,IF(ROW()-4>2,2,1))",), [(1, 2, 3), (3, 6, None)]),
])
def test_saved_lookup_segments_recheck_at_the_first_unproved_or_changed_key(tmp_path, fills, expected):
    inputs = {"table": input_value("M!F1:F3", shape=(3,), values=(12, 13, 14)),
              "key": input_value("M!B1", "scenario")}
    extents = {1: ["M!A5:A10"], 2: ["M!A5:A6", "M!A7:A10"],
               3: ["M!A5:A6", "M!A7:A8", "M!A9:A10"]}[len(fills)]
    calcs = {"fee": calculation("M!A5:A10", *zip(extents, fills, strict=True), time_origin=5),
             "total": calculation("M!D3", ("M!D3", "=SUM(A5:A10)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    plan = calculate_approved(tmp_path, design, binding)
    segments = scoped_objects(plan)["fee"]["reuse"]["lookup_segments"]
    assert [(s["periods"]["start"], s["periods"]["end"], s["recheck_at_period"]) for s in segments] == expected


def test_aggregate_waits_for_separately_listed_periods_inside_its_arguments(tmp_path):
    calcs = {"series": calculation("M!A5:A10", ("M!A5:A10", "=ROW()-4"), time_origin=5),
             "other": calculation("M!B5:B10", ("M!B5:B10", "=ROW()-3"), time_origin=5),
             "total": calculation("M!D3", ("M!D3", "=IF(TRUE,SUM(A5,A10),0)")),
             "outside": calculation("M!E3", ("M!E3", "=SUM(A5)+A10")),
             "after": calculation("M!F3", ("M!F3", "=D3+1")),
             "same": calculation("M!G3", ("M!G3", "=SUM(A5,A5,B5)")),
             "different": calculation("M!H3", ("M!H3", "=SUM(A5,B10)"))}
    design, binding = bound_model(tmp_path, {}, calcs, {
        "total": "after", "outside": "outside", "same": "same", "different": "different"})
    scope = scoped_objects(calculate_approved(tmp_path, design, binding))
    assert scope["total"]["schedule"]["wait_for"] == ["series"]
    assert scope["after"]["schedule"]["wait_for_aggregations"] == ["total"]
    assert scope["outside"]["schedule"]["wait_for"] == []
    assert scope["same"]["schedule"]["wait_for"] == []
    assert scope["different"]["schedule"]["wait_for"] == ["other", "series"]
    assert scope["total"]["dependencies"]["reads"] == {
        "'m'!D3": [["'m'!A5", ["series"], [2, 2]], ["'m'!A10", ["series"], [7, 7]]],
    }


def test_projection_month_label_matches_confirmed_old_axes_through_scalar_reduction(tmp_path):
    inputs = {"curve": input_value("M!F1:F6", axis="scenario", shape=(6,), values=(1, 2, 3, 4, 5, 6))}
    calcs = {"total": calculation("M!A3", ("M!A3", "=SUM(F1:F6)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    axes = [{"name": "Projection Month", "role": "key", "axis_id": "monthly_curve", "keys": list(range(1, 7))}]
    design["ontology"]["inputs"]["curve"]["value"]["axes"] = axes
    design["design"]["tool_interface"]["objects"][0]["axes"] = axes
    plan = calculate_approved(tmp_path, design, binding)
    assert plan["input_axes"]["curve"]["axes"] == "ST"
    assert plan["scope_evidence"]["inputs"]["curve"]["variation_axes"] == "ST"
    scope = scoped_objects(plan)["total"]
    assert scope["variation"]["axes"] == "ST"
    assert scope["geometry"]["shape"] == []


@pytest.mark.parametrize(("name", "identity", "role", "profile", "axes"), [
    ("Model Point", "points", "key", False, "P"),
    ("State", "s", "key", False, "unknown"),
    ("State", "states", "s", False, "unknown"),
    ("S", "states", "key", False, "unknown"),
    ("State", "states", "key", True, "S"),
])
def test_confirmed_axis_names_and_profiles_are_the_only_path_axis_evidence(
    tmp_path, name, identity, role, profile, axes,
):
    from excel_to_act.steps.step3.tools.interface import validate_tool_interface_declarations

    inputs = {"rates": input_value("M!F1:F3", "scenario", shape=(3,), values=(1, 2, 3))}
    calcs = {"total": calculation("M!A3", ("M!A3", "=SUM(F1:F3)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    if not profile:
        del design["design"]["object_model"]
    declared = [{"name": name, "axis_id": identity, "role": role, "keys": [1, 2, 3]}]
    design["ontology"]["inputs"]["rates"]["value"]["axes"] = declared
    interface = design["design"]["tool_interface"]
    interface["objects"][0].update(axes=declared, default_policy={"status": "none"})
    validate_tool_interface_declarations(interface)
    plan = calculate_approved(tmp_path, design, binding)
    assert plan["input_axes"]["rates"]["axes"] == ("review" if axes == "unknown" else axes)
    assert plan["scope_evidence"]["inputs"]["rates"]["variation_axes"] == axes
    detail = scoped_objects(plan)["total"]
    assert detail["variation"]["axes"] == axes
    assert detail["geometry"]["shape"] == []
    assert detail["reuse"]["status"] == ("retain" if axes == "unknown" else "candidate")
    assert ("unconfirmed_input_axis" in detail["reuse"]["reasons"]) == (axes == "unknown")


def test_legacy_policy_field_guess_does_not_authorize_scope_reuse(tmp_path):
    design, binding = bound_model(
        tmp_path, {"IssueAge": input_value("M!B1", "policy")},
        {"total": calculation("M!D3", ("M!D3", "=B1+1"))}, {"total": "total"},
    )
    del design["design"]["object_model"]
    plan = calculate_approved(tmp_path, design, binding)
    assert plan["input_axes"]["IssueAge"]["axes"] == "P"
    assert plan["scope_evidence"]["inputs"]["IssueAge"]["variation_axes"] == "unknown"
    assert scoped_objects(plan)["total"]["reuse"]["status"] == "retain"


def period_input_model(tmp_path, curve_end, confirmed):
    last_row = curve_end + 4
    inputs = {"bound": input_value("M!B1", "policy", (2, 2), values=(2,)),
              "curve": input_value(f"M!C5:C{last_row}", "scenario", shape=(curve_end,),
                                   values=(*range(1, curve_end), 900))}
    absolute_curve_cell = "$C$" + str(last_row)
    formula = f"=IF(ROW()-4<=$B$1,{absolute_curve_cell},0)"
    calcs = {"event": calculation("M!A5:A10", ("M!A5:A10", formula), time_origin=5),
             "sum": calculation("M!D3", ("M!D3", "=SUM(A5:A10)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "sum"})
    axes = [{"name": "Projection Month", "axis_id": "month", "role": "key", "keys": list(range(1, curve_end + 1))}]
    design["ontology"]["inputs"]["curve"]["value"]["axes"] = axes
    design["design"]["tool_interface"]["objects"][1]["axes"] = axes
    if confirmed:
        design["object_analysis"] = {"objects": {"curve": {"time_origin": 5}}}
    return design, binding


@pytest.mark.parametrize(("curve_end", "confirmed", "upper", "status", "reason"), [
    (6, True, 6, "retain", "upstream_period_reads_require_original_range"),
    (4, True, 4, "candidate", None),
    (6, False, None, "retain", "unconfirmed_time_grid"),
])
def test_output_and_path_bounds_include_period_inputs_read_in_the_active_arm(
    tmp_path, curve_end, confirmed, upper, status, reason,
):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    last_row = curve_end + 4
    design, binding = period_input_model(tmp_path, curve_end, confirmed)
    plan = calculate_approved(tmp_path, design, binding)
    detail = scoped_objects(plan)["event"]["retention"]
    assert detail["work_items"] == "prove_neutral_arm"
    assert detail["neutral_suffix"] == {"start": 3, "end": 6, "start_inclusive": True, "end_inclusive": True}

    source = tmp_path / "public-scope.xlsx"
    trial = tmp_path / "different-curve-tail.xlsx"
    with closing(load_workbook(source)) as book:
        book["M"][f"C{last_row}"] = 123
        book.save(trial)
    for path, expected in ((source, 1800), (trial, 246)):
        with closing(FormulaEvaluator(path)) as runner:
            assert runner.evaluate_cell("M", 3, 4) == expected
            assert ("M!A5", f"M!C{last_row}") in runner.edges
            assert ("M!A6", f"M!C{last_row}") in runner.edges
    scope = plan["scope_evidence"]
    target = scope["outputs"]["total"]
    assert target["period_reads"] == ["curve", "event"]
    for result in (target["target_only"], scope["path"]["target_only"]):
        assert result["last_required_upper_bound"] == upper
        assert result["status"] == status
        if reason:
            assert reason in result["reasons"]
    if status == "candidate":
        assert target["target_only"]["conditions"]["event"][0]["active_when"] == "le"
    else:
        assert target["target_only"]["conditions"] == {}
    assert scope["path"]["full_detail"]["last_required_upper_bound"] == (6 if confirmed else None)


@pytest.mark.parametrize(("late_read", "period_reads", "bound"), [
    ("INDIRECT($B$1)", ["event"], None),
    ("OFFSET($C$5,$B$1,0)", ["event", "late"], None),
    ("$C$12", ["event", "late"], 8),
])
def test_unclosed_period_reads_do_not_publish_a_bound_for_affected_outputs(
    tmp_path, late_read, period_reads, bound,
):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    indirect = late_read.startswith("INDIRECT")
    inputs = {"selector": input_value("M!B1", "scenario", values=("M!C12" if indirect else 7,))}
    calcs = {"event": calculation("M!A5:A10", ("M!A5:A10", f"=IF(ROW()-4<=2,40,{late_read})"),
                                  time_origin=5),
             "late": calculation("M!C5:C12", ("M!C5:C12", "=ROW()-4"), time_origin=5),
             "sum": calculation("M!D3", ("M!D3", "=SUM(A5:A10)"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "sum", "other": "late"})
    if indirect:
        design["ontology"]["inputs"]["selector"]["value"]["value_type"] = "string"
        design["design"]["tool_interface"]["objects"][0]["value_type"] = "string"
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    total = scope["outputs"]["total"]
    assert total["period_reads"] == period_reads
    assert scope["outputs"]["other"]["target_only"]["last_required_upper_bound"] == 8
    assert scoped_objects(plan)["event"]["geometry"]["periods"]["end"] == 6
    for record in (total["target_only"], *scope["path"].values()):
        assert record["status"] == "retain"
        assert record["last_required_upper_bound"] == bound
        assert ("unproved_period_read_bound" in record["reasons"]) == (bound is None)
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        assert runner.evaluate_cell("M", 3, 4) == 112
        assert ("M!A7", "M!C12") in runner.edges


def test_incomplete_formula_coverage_keeps_known_periods_but_withholds_bound(tmp_path):
    design, binding = event_model(tmp_path)
    design["ontology"]["calculations"]["event"]["formulas"][0]["fill"] = "M!A5:A7"
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    assert scope["outputs"]["total"]["period_reads"] == ["event"]
    assert scoped_objects(plan)["event"]["geometry"]["periods"]["end"] == 6
    for record in (scope["outputs"]["total"]["target_only"], *scope["path"].values()):
        assert record["status"] == "retain"
        assert record["last_required_upper_bound"] is None
        assert "unproved_period_read_bound" in record["reasons"]


def test_scalar_error_obligations_are_preserved_through_the_reachable_outputs(tmp_path):
    from excel_to_act.steps.step3.calculation import ExcelError, FormulaEvaluator

    inputs = {"factor": input_value("M!B1", "scenario", (0, 10), values=(0,))}
    calcs = {"event": calculation("M!A5:A10", ("M!A5:A10", "=IF(ROW()-4<=2,40,$C$3)"), time_origin=5),
             "late_fee": calculation("M!C3", ("M!C3", "=100/$B$1")),
             "total": calculation("M!D3", ("M!D3", "=SUM(A5:A10)")),
             "independent": calculation("M!E3", ("M!E3", "=42"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total", "independent": "independent"})
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    assert "late_fee" in scope["outputs"]["total"]["upstream_objects"]
    for key in ("late_fee", "event", "total"):
        assert "possible_error" in scoped_objects(plan)[key]["retention"]["reasons"]
    assert "possible_error" not in scope["outputs"]["independent"]["target_only"]["reasons"]
    for record in (scope["outputs"]["total"]["target_only"], *scope["path"].values()):
        assert "possible_error" in record["reasons"]
        assert record["status"] == "retain"
        assert record["last_required_upper_bound"] == 6
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        assert [runner.evaluate_cell("M", row, 1) for row in (5, 6, 7)] == [40, 40, ExcelError("#DIV/0!")]
        assert runner.evaluate_cell("M", 3, 4) == ExcelError("#DIV/0!")
        assert ("M!A7", "M!C3") in runner.edges


@pytest.mark.parametrize("inactive_arm", ["1/0", "SUM({1,#N/A})", '2*"Not rated"'])
def test_known_unreachable_error_arm_does_not_reject_a_proved_zero_tail(tmp_path, inactive_arm):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    design, binding = event_model(tmp_path, formula=f"=IF(ROW()-4<=0,{inactive_arm},0)")
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    for record in (scope["outputs"]["total"]["target_only"], scope["path"]["target_only"]):
        assert record["status"] == "candidate"
        assert record["last_required_upper_bound"] == 0
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        assert runner.evaluate_cell("M", 3, 1) == 0


def late_aggregate_model(tmp_path, aggregate, values):
    inputs = {}
    calculations = {"total": calculation("M!A3", ("M!A3", "=SUM(A5:A10)")),
                    "independent": calculation("M!E3", ("M!E3", "=42"))}
    if values:
        inputs["values"] = input_value("M!D1:D2", shape=(2,), values=values)
        calculations["helper"] = calculation("M!D3", ("M!D3", f"={aggregate}"))
        aggregate = "$D$3"
    calculations["event"] = calculation("M!A5:A10", ("M!A5:A10", f"=IF(ROW()-4<=2,40,{aggregate})"),
                                        time_origin=5)
    design, binding = bound_model(tmp_path, inputs, calculations, {"total": "total", "independent": "independent"})
    if values and isinstance(values[0], str):
        design["ontology"]["inputs"]["values"]["value"]["value_type"] = "string"
        design["design"]["tool_interface"]["objects"][0]["value_type"] = "string"
    return design, binding


@pytest.mark.parametrize(("aggregate", "values", "error_code"), [
    ('AVERAGEIFS($D$1:$D$2,$D$1:$D$2,">10")', (3, 4), "#DIV/0!"),
    ("AVERAGE($D$1:$D$2)", ("x", "y"), "#DIV/0!"),
    ("SUM({1,#N/A})", (), "#N/A"),
    ("SUM({1,2;3,#N/A})", (), "#N/A"),
    ("SUM({1,2;3,4})", (), None),
    ('SUMIFS($D$1:$D$2,$D$1:$D$2,">10")', (3, 4), None),
])
def test_late_aggregate_and_array_error_sources_remain_observable(tmp_path, aggregate, values, error_code):
    from excel_to_act.steps.step3.calculation import ExcelError, FormulaEvaluator

    design, binding = late_aggregate_model(tmp_path, aggregate, values)
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    err = ExcelError(error_code) if error_code else None
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        tail_value = err if err is not None else (0 if values else 10)
        assert [runner.evaluate_cell("M", row, 1) for row in range(5, 11)] == [40, 40, *[tail_value] * 4]
        assert runner.evaluate_cell("M", 3, 1) == (err if err is not None else 80 + 4 * tail_value)
        assert runner.evaluate_cell("M", 3, 5) == 42
    affected = ["event", "total", *(["helper"] if values else [])]
    for key in affected:
        reasons = scoped_objects(plan)[key].get("retention", {}).get("reasons", ())
        assert ("possible_error" in reasons) == (err is not None)
    assert "possible_error" not in scope["outputs"]["independent"]["target_only"]["reasons"]
    for record in (scope["outputs"]["total"]["target_only"], *scope["path"].values()):
        assert record["status"] == "retain"
        assert record["last_required_upper_bound"] == 6
        assert ("possible_error" in record["reasons"]) == (err is not None)


@pytest.mark.parametrize(("amount", "known", "bound"), [
    ("$G$5", True, 3),
    ("$G$5:$G$6", True, 3),
    ("$G$5:$G$7", True, 3),
    ("$G$5:$G$9", True, 3),
    (None, True, 2),
    ("INDIRECT($B$1)", False, None),
])
def test_sumif_scope_uses_the_worksheet_amount_range_implied_by_criteria(tmp_path, amount, known, bound):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    inputs = {"included": input_value("M!F5:F7", shape=(3,), values=(1, 1, 1)),
              "first": input_value("M!G5", values=(10,)),
              "later": input_value("M!G6:G7", "scenario", shape=(2,), values=(20, 30)),
              "outside": input_value("M!G8:G9", "policy", shape=(2,), values=(100, 200)),
              "anchor": input_value("M!B1", "scenario", values=("G5",))}
    function = 'SUMIF($F$5:$F$7,">0"' + (f",{amount}" if amount else "") + ")"
    calcs = {"early": calculation("M!H5:H6", ("M!H5:H6", "=ROW()-4"), time_origin=5),
             "total": calculation("M!A3", ("M!A3", f"=SUM(H5:H6)+{function}"))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    design["ontology"]["inputs"]["anchor"]["value"]["value_type"] = "string"
    design["design"]["tool_interface"]["objects"][-1]["value_type"] = "string"
    design["object_analysis"] = {"objects": {"later": {"time_origin": 5}, "outside": {"time_origin": 5}}}
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    detail = scoped_objects(plan)["total"]
    output = scope["outputs"]["total"]
    for row in (output["target_only"], *scope["path"].values()):
        assert row["last_required_upper_bound"] == bound
    assert detail["reuse"]["status"] == ("candidate" if known else "retain")
    if known and amount:
        assert detail["reuse"]["requires_equal"] == ["later"]
        assert detail["variation"]["axes"] == "ST"
        assert ["'m'!G5:G7", ["first", "later"], [2, 4]] in detail["dependencies"]["reads"]["'m'!A3"]
        assert output["period_reads"] == ["early", "later"]
        assert "outside" not in detail["dependencies"]["direct"]
    elif not known:
        assert "unproved_period_read_bound" in output["target_only"]["reasons"]
    else:
        assert detail["reuse"]["requires_equal"] == []
        assert output["period_reads"] == ["early"]
    if amount == "$G$5":
        assert plan["objects"]["total"]["axes"] == "fixed"  # Historical classification.

    source, trial = (tmp_path / name for name in ("public-scope.xlsx", "intervention.xlsx"))
    with closing(load_workbook(source)) as book:
        book["M"]["G7"] = 130
        book.save(trial)
    for path, expected in ((source, 63 if amount else 6), (trial, 163 if amount else 6)):
        with closing(FormulaEvaluator(path)) as runner:
            assert runner.evaluate_cell("M", 3, 1) == expected
            assert (("M!A3", "M!G7") in runner.edges) == bool(amount)
            assert ("M!A3", "M!G8") not in runner.edges


@pytest.mark.parametrize("rate", ["Not rated", 2])
def test_late_arithmetic_type_errors_are_recorded_but_approved_numbers_are_coercible(tmp_path, rate):
    from excel_to_act.steps.step3.calculation import ExcelError, FormulaEvaluator

    design, binding = bound_model(tmp_path, {"rate": input_value("M!D1", values=(rate,))}, {
        "event": calculation("M!A5:A10", ("M!A5:A10", "=IF(ROW()-4<=2,40,$D$1*2)"), time_origin=5),
        "total": calculation("M!A3", ("M!A3", "=SUM(A5:A10)")),
    }, {"total": "total"})
    is_text = isinstance(rate, str)
    if is_text:
        design["ontology"]["inputs"]["rate"]["value"]["value_type"] = "string"
        design["design"]["tool_interface"]["objects"][0]["value_type"] = "string"
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    with closing(FormulaEvaluator(tmp_path / "public-scope.xlsx")) as runner:
        assert [runner.evaluate_cell("M", row, 1) for row in (5, 6, 7)] == [
            40, 40, ExcelError("#VALUE!") if is_text else 4,
        ]
        assert runner.evaluate_cell("M", 3, 1) == (ExcelError("#VALUE!") if is_text else 96)
    for row in (scope["outputs"]["total"]["target_only"], *scope["path"].values()):
        assert row["status"] == "retain" and row["last_required_upper_bound"] == 6
        assert ("possible_error" in row["reasons"]) == is_text
    assert ("possible_error" in scoped_objects(plan)["event"]["retention"]["reasons"]) == is_text


@pytest.mark.parametrize(("criteria", "known_owner"), [("$F$5:$F$7", False), ("OFFSET($F$5,0,0,3,1)", True)])
def test_sumif_unclosed_amount_binding_or_criteria_retains_original_range(tmp_path, criteria, known_owner):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    inputs = {"included": input_value("M!F5:F7", shape=(3,), values=(1, 1, 1)),
              "anchor": input_value("M!G5", values=(10,))}
    if known_owner:
        inputs["later"] = input_value("M!G6:G7", "scenario", shape=(2,), values=(20, 30))
    calcs = {"early": calculation("M!H5:H6", ("M!H5:H6", "=ROW()-4"), time_origin=5),
             "total": calculation("M!A3", ("M!A3", f'=SUM(H5:H6)+SUMIF({criteria},">0",$G$5)'))}
    design, binding = bound_model(tmp_path, inputs, calcs, {"total": "total"})
    source = tmp_path / "public-scope.xlsx"
    if not known_owner:
        with closing(load_workbook(source)) as book:
            book["M"]["G6"], book["M"]["G7"] = 20, 30
            book.save(source)
        design["ontology"]["source_sha256"] = binding["source_sha256"] = workflow.hash_file(source)
    plan = calculate_approved(tmp_path, design, binding)
    scope = plan["scope_evidence"]
    for row in (scope["outputs"]["total"]["target_only"], *scope["path"].values()):
        assert row["status"] == "retain"
        assert row["last_required_upper_bound"] is None
        assert "unproved_period_read_bound" in row["reasons"]
    with closing(FormulaEvaluator(source)) as runner:
        assert runner.evaluate_cell("M", 3, 1) == 63
        assert ("M!A3", "M!G7") in runner.edges
