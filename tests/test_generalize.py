"""Exercise a standalone branch outside the source model's single accepted request."""

import json
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step4 import generalize, modular_runtime as runtime


@pytest.fixture
def fixture_model(tmp_path, monkeypatch, request):
    root = tmp_path / "workflow"
    root.mkdir()
    book = root / "source.xlsx"
    wb = Workbook()
    wb.active.title = "S"
    formula = getattr(request, "param", "=IF(A1=3,E1,IF(A1=1,B1,B2)*D1)")
    references = []
    if isinstance(formula, tuple):
        formula, source_ref = formula
        wb.defined_names.add(DefinedName("NamedRate", attr_text=source_ref))
        binding = {"kind": "variable_coordinate", "variable_id": "rate", "indices": [0]}
        references.append({"name": "NamedRate", "source_ref": source_ref,
                           **({"kind": "table"} if ":" in source_ref else binding)})
    wb.active.append([1, 2, formula, "=A1*2", "=E1+1"])
    wb.active["B2"] = 3
    wb.save(book)
    sha = hash_file(book)

    def save(filename, data):
        path = root / filename
        path.write_text(json.dumps(data), encoding="utf-8")
        return {"path": str(path), "sha256": hash_file(path)}

    def variable(role, ref, extent, shape=None, axes=None):
        return {"shape": shape or [], "role": role, "source_extents": [
            {"ref": "S!" + ref, "role": extent, "coordinate_mapping": {"axes": axes or []}}]}

    variables = {
        "amount": variable("raw", "A1", "raw_source"),
        "rate": variable("external", "B1:B2", "external_boundary_input", [2],
                         [{"dimension": 0, "axis": "age", "source_coordinate": "row", "origin": 1}]),
    }
    mappings, equations, cells = [], {}, []
    for key, address in (("result", "C1"), ("factor", "D1"), ("cycle", "E1")):
        variables[key] = variable("derived", address, "formula_output")
        mappings.append({"source_family_id": key, "equation_family_id": key,
                         "variable_id": key, "source_members": ["S!" + address]})
        equations[key] = {"function_name": "compute_" + key}
        cells.append({"address": "S!" + address, "formula": wb.active[address].value,
                      "role": "calculated_formula"})
    trace = save("trace.json", {"source_sha256": sha, "formula_cache_used": False, "cells": cells})
    plan = save("plan.json", {"status": "pass", "source": {"source_sha256": sha},
                             "evidence": {"source_candidate_trace": trace}, "array_mappings": [],
                             "variables": variables, "source_mappings": mappings, "equation_families": equations})
    design = save("design.json", {"analysis": {"artifacts": {"semantic_plan": plan}}})
    case = save("case.json", {"reference_resolution": {"named_references": references}})
    raw = [{"address": "s!A1", "variable_id": "amount", "indices": []}]
    contract = {
        "external_source_mode": "rate_file", "design": {"artifact": {"json": "design.json"}},
        "support_domain": {"status": "exact_cases", "cases": [{"plan": case, "public_request": {"sha256": "b"*64}}],
                           "external_policy": {"rate": {"mode": "same_request", "source_sha256": sha, "version": "v"}}},
        "mutable": {"Amount": {"variable_id": "amount", "value_type": "integer", "shape": [], "axes": [], "required": True,
                               "bindings": raw, "allowed_range": {"status": "enum", "values": [1]}}},
        "external_specs": {"rate": {"value_type": "number", "shape": [2], "axes": [{"keys": [0, 1]}],
                                    "allowed_range": {"status": "unbounded"}}},
    }
    save("input_layout.json", {
        "source_sha256": sha, "variable_contract": contract, "raw_bindings": raw,
        "scenario_guard": {"source_values": {"s!A1": 1}}, "metadata_seed_bindings": [],
        "adapter_metadata_groups": {}, "target_bindings": {"Result": "result"},
        "external_bindings": [{"variable_id": "rate", "shape": [2], "indices": [[0], [1]],
                               "addresses": ["s!B1", "s!B2"]}]})
    save("source_values.json", {"s!A1": 1})
    external = save("external_values.json", {"values": {"rate": [2, 3]}})
    ledger = {"source": {"workbook_path": str(book), "workbook_sha256": sha}}
    revision = {"input_stages": {"3": {"json_sha256": design["sha256"]}}, "artifact": {"json_sha256": "a"*64}}
    report = {"bundle": {"files": {"external_values.json": external["sha256"]}}}
    monkeypatch.setattr(generalize, "_stage4", lambda _: (ledger, revision, report, root))
    domain = save("domain.json", {"source_sha256": sha, "fields": {"Amount": {"minimum": 1, "maximum": 3}}})
    return root, Path(domain["path"]), tmp_path / "standalone"


@pytest.mark.parametrize("fixture_model", ["=SUM(OFFSET(B1,A1,0))*D1"], indirect=True)
def test_generalize_checks_reviewed_offset_selector_domain_in_preparation(fixture_model, monkeypatch):
    root, domain_path, out = fixture_model
    ledger, revision, report, base = generalize._stage4(root)
    source_sha = ledger["source"]["workbook_sha256"]
    boundary_ref = {"revision": "1", "boundary_sha256": "boundary", "artifact": {}, "review_receipts": {}}
    boundary = {"source": {"workbook_sha256": source_sha, "analysis_binding_sha256": "analysis"},
                "input_artifacts": {"catalog_input_sha256": "catalog", "targets_sha256": "targets"},
                "variables": [{"variable_id": "amount", "role": "source_raw", "kind": "scalar",
                               "selector_values": [0, 1], "source_extents": [{"sheet": "S", "range": "A1"}]}]}

    def write(name, data):
        path = root / name
        path.write_text(json.dumps(data), encoding="utf-8")
        return {"path": str(path), "sha256": hash_file(path)}

    boundary_path = Path(write("boundary.json", boundary)["path"])
    monkeypatch.setattr(generalize, "confirmed_boundary_reference", lambda *_: (boundary_ref, boundary_path, None))
    trace = json.loads((root / "trace.json").read_bytes())
    trace.update({"binding_sha256": "analysis", "input_boundary": {**boundary_ref,
                   "catalog_input_sha256": "catalog", "targets_input_sha256": "targets"},
                  "offset_selector_domains": [{"variable_id": "amount", "source_ref": "S!A1",
                                               "selector_values": [0, 1]}]})
    plan = json.loads((root / "plan.json").read_bytes())
    plan["evidence"]["source_candidate_trace"] = write("trace.json", trace)
    design = write("design.json", {"analysis": {"artifacts": {"semantic_plan": write("plan.json", plan)}}})
    revision["input_stages"]["3"]["json_sha256"] = design["sha256"]
    monkeypatch.setattr(generalize, "_stage4", lambda _: (ledger, revision, report, base))

    def scenario(allowed):
        write("domain.json", {"source_sha256": source_sha, "fields": {"Amount": allowed}})

    scenario({"values": [0, 1]})
    result = generalize.build_parametric_model(root, domain_path, out)
    assert result["scope"] == "exploratory"
    layout = json.loads((out / "input_layout.json").read_bytes())
    assert "support_domain" not in layout["variable_contract"]
    assert layout["variable_contract"]["mutable"]["Amount"]["allowed_range"]["values"] == [0, 1]

    for label, allowed in (("expanded", {"values": [0, 1, 2]}), ("unproved", {"maximum": 1})):
        scenario(allowed)
        destination = out.with_name(label)
        with pytest.raises(ValueError, match="Allowed domain for OFFSET selector.*incompatible or unproved"):
            generalize.build_parametric_model(root, domain_path, destination)
        assert not destination.exists()

    scenario({"minimum": 0, "maximum": 1})
    write("source_values.json", {"s!A1": 2})
    with pytest.raises(ValueError, match="Exploratory source seed OFFSET selector.*outside"):
        generalize.build_parametric_model(root, domain_path, out.with_name("invalid-value"))


def test_standalone_selects_dependencies_and_validates_requests(fixture_model):
    root, domain, out = fixture_model
    report = generalize.build_parametric_model(root, domain, out)
    assert report["scope"] == "exploratory" and report["formula_count"] == 3
    root.rename(root.with_name("offline"))
    python = [sys.executable, "-B", "-E", "-s", "-S"]
    subprocess.run(python + ["-c", """
from model import calculate, make_request, run_model
from modular_runtime import CalculationBlocked

def blocked(fn, message):
    try:
        fn()
    except CalculationBlocked as exc:
        assert message in str(exc), str(exc)
    else:
        raise AssertionError(message)

assert calculate() == {"Result": 4}
q = make_request({"Amount": 2}, {"rate": [5, 7]})
r = run_model(**q)
assert r["targets"] == {"Result": 28} and r["cells"] == {"s!D1": 4, "s!C1": 28}
assert calculate() == {"Result": 4}
blocked(lambda: calculate({"Amount": 3}), "Active cycle")
blocked(lambda: calculate({"Amount": 0}), "outside")
blocked(lambda: calculate({"Other": 2}), "Unknown")
blocked(lambda: calculate(rates={"rate": [1]}), "shape")
q["external_data"]["rate"]["axes"][0]["keys"].reverse()
blocked(lambda: run_model(**q), "axes")
q["inputs"]["Amount"]["values"] = 1
blocked(lambda: run_model(**q), "Stale")
"""], cwd=out, check=True)
    changes = out / "changes.json"
    changes.write_text('{"parameters":{"Amount":2}}', encoding="utf-8")
    cmd = python + ["model.py", "--changes", str(changes)]
    assert json.loads(subprocess.check_output(cmd, cwd=out)) == {"Result": 12}
    changes.write_text('{"parameters":null}', encoding="utf-8")
    assert subprocess.run(cmd, cwd=out, capture_output=True).returncode != 0
    (out / "external_values.json").write_text("{}", encoding="utf-8")
    assert b"asset changed" in subprocess.run(python + ["model.py"], cwd=out, capture_output=True).stderr


def test_benchmark_records_the_exploratory_manifest(fixture_model):
    root, domain, out = fixture_model
    generalize.build_parametric_model(root, domain, out)
    scripts = (Path(__file__).resolve().parents[1] / ".agents" / "skills"
               / "excel-model-performance" / "scripts")
    python = [sys.executable, "-I", "-B", "-S"]
    data = subprocess.check_output([*python, "-c", """
import json
import sys
sys.path.insert(0, sys.argv[1])
from model import make_request
print(json.dumps([dict(case_id=str(n), **make_request({"Amount": n})) for n in (1, 2)]))
""", str(out)])
    source = out.parent / "requests.json"
    source.write_bytes(data)
    before, after, rejected = [out.parent / name for name in ("before", "after", "rejected")]

    def command(destination):
        return [*python, str(scripts / "benchmark.py"), str(out), str(source), str(destination),
                "--mode", "single", "--repeat", "6"]

    for destination in (before, after):
        subprocess.run(command(destination), check=True, timeout=30)
        timing = json.loads((destination / "timing.json").read_bytes())
        assert timing["model_manifest_sha256"] == hash_file(out / "manifest.json")
        assert timing["model_sha256"] == hash_file(out / "model.py")
    result = json.loads(subprocess.check_output([*python, str(scripts / "compare_runs.py"),
                                                 str(before), str(after)], timeout=30))
    assert result["timing_comparable"] and result["warm_speedup"] > 0

    asset = out / "source_values.json"
    original = asset.read_bytes()
    asset.write_bytes(original + b" ")
    refused = subprocess.run(command(rejected), capture_output=True, timeout=30)
    assert refused.returncode and b"Model asset changed: source_values.json" in refused.stderr
    assert not (rejected / "timing.json").exists()
    asset.write_bytes(original)

    manifest = out / "manifest.json"
    manifest.write_bytes(manifest.read_bytes() + b" ")
    rejected_manifest = out.parent / "rejected-manifest"
    refused = subprocess.run(command(rejected_manifest), capture_output=True, timeout=30)
    assert refused.returncode and b"Model manifest changed" in refused.stderr
    assert not (rejected_manifest / "timing.json").exists()


def _operator_definition(root):
    from excel_to_act.steps.step3.ontology import build_ontology

    plan = json.loads((root / "plan.json").read_bytes())
    trace = json.loads((root / "trace.json").read_bytes())
    plan["selection_basis"] = "exact_cases"
    objects = {
        key: dict(name=key, source_role=v["role"], kind="scalar" if not v["shape"] else "vector",
                  shape=v["shape"], sources=[v["source_extents"][0]["ref"]], axes=[], unit=None,
                  module="test", issues=[], coverage=None, dependencies=[], time_origin=None, index_axis=None,
                  execution="scalar", error_policy="preserve", variation_axes={}, initial_condition=None,
                  targets=["Result"] if key == "result" else [])
        for key, v in plan["variables"].items()}
    report = json.loads((root / "design.json").read_bytes())
    contract = json.loads((root / "input_layout.json").read_bytes())["variable_contract"]
    report.update(object_analysis={"objects": objects, "basis": "observed_union"},
                  case_semantics=[{"case_id": "saved"}],
                  design={"targets": [dict(target_id="Result", result_order=0, shape=[], selector="Result")],
                          "tool_interface": {"objects": [dict(variable_id="amount", mutability="mutable"),
                                                         dict(variable_id="rate", mutability="external")],
                                             "support_domain": contract["support_domain"]}})
    return build_ontology(plan, trace, report)


@pytest.mark.parametrize("fixture_model", [
    "=IF(A1=0,10,IFERROR(SUM(OFFSET(B1,A1,0,1,1)),99))",
], indirect=True)
def test_exploratory_offset_selector_remains_request_local(fixture_model):
    root, domain, out = fixture_model
    rules = json.loads(domain.read_text(encoding="utf-8"))
    rules["fields"]["Amount"]["minimum"] = -1
    domain.write_text(json.dumps(rules), encoding="utf-8")
    definition = root.parent / "offset-ontology.json"
    definition.write_text(json.dumps({"ontology": _operator_definition(root)}), encoding="utf-8")
    generalize.build_parametric_model(root, domain, out, definition)
    root.rename(root.with_name("offline"))
    command = [sys.executable, "-B", "-E", "-s", "-S", "-c", """
import json
import sys
from model import make_request, run_model

def evaluate(selector):
    result = run_model(**make_request({"Amount": selector}))
    return {"selector": selector, "targets": result["targets"], "branch_hits": result["branch_hits"]}

print(json.dumps([evaluate(int(arg)) for arg in sys.argv[1:]]))
"""]
    selectors = ["0", "1", "-1", "0"]
    sequential = json.loads(subprocess.check_output(command + selectors, cwd=out))
    independent = [json.loads(subprocess.check_output(command + [selector], cwd=out))[0]
                   for selector in selectors]
    assert sequential == independent == [
        {"selector": 0, "targets": {"Result": 10}, "branch_hits": {"result:1:if": 1}},
        {"selector": 1, "targets": {"Result": 3}, "branch_hits": {"result:1:if": 2, "result:2:iferror": 1}},
        {"selector": -1, "targets": {"Result": 99}, "branch_hits": {"result:1:if": 2, "result:2:iferror": 2}},
        {"selector": 0, "targets": {"Result": 10}, "branch_hits": {"result:1:if": 1}},
    ]


@pytest.mark.parametrize("fixture_model", [
    '=SUM(TRUE,"50%"*4,SUMPRODUCT("2"*B1,3),SUMPRODUCT(+TRUE,3),'
    'IFERROR(TRANSPOSE(TRUE),2),PV(0,"2",-1),IF(A1=1,0,IFERROR(PV(-1,360,-1000),99)))',
], indirect=True)
def test_exploratory_aggregation_keeps_scalar_conversion_and_branches(fixture_model):
    root, domain, out = fixture_model
    definition = root.parent / "aggregation-ontology.json"
    definition.write_text(json.dumps({"ontology": _operator_definition(root)}), encoding="utf-8")
    generalize.build_parametric_model(root, domain, out, definition)
    root.rename(root.with_name("offline"))
    subprocess.run([sys.executable, "-B", "-E", "-s", "-S", "-c", """
from model import make_request, run_model

first = run_model(**make_request({"Amount": 1}))
assert first["targets"] == {"Result": 18}
assert first["branch_hits"] == {"result:1:iferror": 1, "result:2:if": 1}
second = run_model(**make_request({"Amount": 2}, {"rate": [5, 7]}))
assert second["targets"] == {"Result": 135}
assert second["branch_hits"] == {"result:1:iferror": 1, "result:2:if": 2, "result:3:iferror": 2}
assert run_model(**make_request({"Amount": 1})) == first
"""], cwd=out, check=True)


def test_generalize_compiles_operator_program_and_checks_bindings(fixture_model, monkeypatch):
    from excel_to_act.steps.step3.portable import export_portable

    root, domain, out = fixture_model
    definition = _operator_definition(root)
    path = root.parent / "proposal.json"
    # A new program changes the exploratory result even with the old Excel annotation.
    definition["calculations"]["factor"]["formulas"][0]["program"]["args"][1]["value"] = 5
    path.write_text(json.dumps({"ontology": definition}), encoding="utf8")
    monkeypatch.setattr("excel_to_act.steps.step4.modular_compiler._Parser", None)
    result = generalize.build_parametric_model(root, domain, out, path)
    assert result["formula_language"] == "act.operators.v1"
    assert json.loads(subprocess.check_output([sys.executable, "-B", "model.py"], cwd=out)) == {"Result": 10}
    portable = root.parent / "standalone.json"
    export_portable(root, domain, path, portable)
    assert str(root) not in portable.read_text(encoding="utf8")
    definition["outputs"]["Result"]["refs"] = ["factor"]
    path.write_text(json.dumps(definition), encoding="utf8")
    with pytest.raises(ValueError, match="bindings differ"):
        generalize.build_parametric_model(root, domain, out.parent / "bad", path)
    root.rename(root.with_name("inaccessible"))
    rebuilt = root.parent / "rebuilt"
    generalize.compile_portable(portable, rebuilt)
    assert (rebuilt / "formula_families.py").read_bytes() == (out / "formula_families.py").read_bytes()
    report = subprocess.check_output([sys.executable, "-B", "-c",
        "import json,model; print(json.dumps(model.run_model(**model.make_request())))"], cwd=rebuilt)
    assert json.loads(report)["branch_hits"] == {"result:1:if": 2, "result:2:if": 1}
    broken = json.loads(portable.read_bytes())
    broken["raw"]["s!A1"] = 99
    portable.write_text(json.dumps(broken), encoding="utf8")
    with pytest.raises(ValueError, match="content digest"):
        generalize.compile_portable(portable, root.parent / "broken")


def test_generalize_rejects_overwrites_and_stale_evidence(fixture_model):
    root, domain, out = fixture_model
    for destination in (root / "model", root.parent):
        with pytest.raises(ValueError, match="new directory"):
            generalize.build_parametric_model(root, domain, destination)
    (root / "case.json").write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="Changed source evidence"):
        generalize.build_parametric_model(root, domain, out)
    assert not out.exists()


@pytest.mark.parametrize(("fixture_model", "forced", "variable", "control", "fallback"), [
    ("=IFERROR(D1*B1,0)", "S!D1", "factor", {"S!D1": 2, "S!C1": 4}, 0),
    ("=IFERROR(B1,2)", "S!B1", "rate", {"S!B1": 2, "S!C1": 2}, 2),
], indirect=["fixture_model"])
def test_step3_to_step6_portable_fault_evidence(fixture_model, forced, variable, control, fallback):
    from excel_to_act.steps.seven_stage import recheck_branch_acceptance
    from excel_to_act.steps.step3.portable import export_portable
    from excel_to_act.steps.step5.branches import verify_branch_acceptance

    root, domain, out = fixture_model
    definition = _operator_definition(root)
    arm = "result:1:iferror/fallback"
    rule = dict(reason="An upstream Excel error", forced_cell=forced, case_id="saved",
                forced_value={"excel_error": "#N/A"}, expected=fallback)
    path = root.parent / "design.json"
    design = {"object_model": {"exception_tests": {arm: rule}}}
    path.write_text(json.dumps({"ontology": definition, "design": design}), encoding="utf8")
    portable = root.parent / "standalone.json"
    export_portable(root, domain, path, portable)
    generalize.compile_portable(portable, out)
    layout = json.loads((out / "input_layout.json").read_bytes())
    assert layout["branch_catalog"]["exception_tests"] == {arm: rule}
    # Exercise the emitted operator on both the control and the injected path.
    subprocess.run([sys.executable, "-B", "-E", "-s", "-S", "-c", """
import json,model,sys
import modular_runtime as runtime
from pathlib import Path
normal=model.run_model(**model.make_request())
Path('result.json').write_text(json.dumps(normal))
addr,_,indices,fn,refs,_=next(x for x in model._layout()['calls'] if x[0]=='s!C1')
error=runtime.ExcelError('#N/A')
values={'factor':2,'rate':[2,3],'__branches__':{}}
variable=sys.argv[1]
values[variable]=[error,3] if variable=='rate' else error
answer=runtime.reference_value(fn(values,refs,*indices))
Path('injected.json').write_text(json.dumps({'python':answer,'branch_hits':values['__branches__']}))
""", variable], cwd=out, check=True)
    source, manifest = hash_file(root / "source.xlsx"), hash_file(out / "manifest.json")
    records = [dict(case_id="saved", model_result=dict(path=str(out / "result.json"),
                                                     sha256=hash_file(out / "result.json")))]
    path = root.parent / "fault.json"
    probe = dict(arm=arm, case_id="saved", cell="S!C1", forced_cell=forced, forced_value=rule["forced_value"],
                 original_formula=layout["branch_catalog"]["sites"]["result:1:iferror"]["formula"],
                 control=control, excel=fallback, match=True,
                 source_sha256=source, bundle_manifest_sha256=manifest, included_in_coverage=False,
                 **json.loads((out / "injected.json").read_bytes()))
    path.write_text(json.dumps(probe), encoding="utf8")
    report = verify_branch_acceptance(layout, records, [path], source, manifest)
    assert report["branch_coverage"]["exception_verified"] == [arm]
    assert report["branch_coverage"]["covered"] == 1
    recheck_branch_acceptance(report, layout, records, source, manifest)
    wrong_control = {**control, forced: rule["forced_value"]}
    path.write_text(json.dumps({**probe, "control": wrong_control}), encoding="utf8")
    with pytest.raises(ValueError, match="control differs"):
        verify_branch_acceptance(layout, records, [path], source, manifest)
    path.write_text(json.dumps(probe, indent=2), encoding="utf8")
    with pytest.raises(ValueError, match="exception evidence differs"):
        recheck_branch_acceptance(report, layout, records, source, manifest)


@pytest.mark.parametrize(("fixture_model", "normal", "fallback"), [
    ("=IFERROR(AND(FALSE,1/A1),2)", False, 2),
    ("=IFERROR(OR(TRUE,1/A1),2)", True, 2),
    ("=IFERROR(AND(FALSE,A1),2)", False, 2),
    ("=IFERROR(OR(TRUE,A1),2)", True, 2),
    ("=IFERROR(A1,0)", 1, 0),
], indirect=["fixture_model"])
def test_v2_error_handlers_match_source_evaluator(fixture_model, normal, fallback):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    root, domain, out = fixture_model
    path = root.parent / "design.json"
    path.write_text(json.dumps(_operator_definition(root)), encoding="utf8")
    generalize.build_parametric_model(root, domain, out, path)
    receipt = subprocess.check_output([sys.executable, "-B", "-E", "-s", "-S", "-c", """
import json, model, modular_runtime as runtime
normal = model.run_model(**model.make_request())
_, _, indices, fn, refs, _ = next(x for x in model._layout()['calls'] if x[0] == 's!C1')
values = {'amount': runtime.ExcelError('#N/A'), '__branches__': {}}
answer = runtime.reference_value(fn(values, refs, *indices))
print(json.dumps([normal['targets']['Result'], normal['branch_hits'], answer, values['__branches__']]))
"""], cwd=out)
    assert json.loads(receipt) == [normal, {"result:1:iferror": 1}, fallback, {"result:1:iferror": 2}]
    evaluator = FormulaEvaluator(root / "source.xlsx")
    try:
        evaluator.workbook["S"]["A1"] = "#N/A"
        assert evaluator.evaluate_cell("S", 1, 3) == fallback
        assert evaluator.branches == [dict(formula_cell="S!C1", function="IFERROR", caught_error="#N/A",
                                           selected_argument=2)]
    finally:
        evaluator.close()


@pytest.mark.parametrize(("fixture_model", "expected"), [
    ("=IFERROR(AND(B1:B2),2)", [False, False, 2, 2, True, False]),
    ("=IFERROR(OR(B1:B2),2)", [True, False, 2, 2, True, True]),
], indirect=["fixture_model"])
def test_v2_logical_range_handlers_match_source_evaluator(fixture_model, expected):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    root, domain, out = fixture_model
    definition = _operator_definition(root)
    layout = root / "input_layout.json"
    data = json.loads(layout.read_bytes())
    data["variable_contract"]["external_specs"]["rate"]["allow_blank"] = True
    layout.write_text(json.dumps(data), encoding="utf8")
    path = root.parent / "design.json"
    path.write_text(json.dumps(definition), encoding="utf8")
    generalize.build_parametric_model(root, domain, out, path)
    rates = [[0, 1], [0, 0], [0, "#N/A"], [None, None], ["a", 1], [False, True]]
    receipt = subprocess.check_output([sys.executable, "-B", "-E", "-s", "-S", "-c", """
import json, model, sys
import modular_runtime as runtime
_, _, indices, fn, refs, _ = next(x for x in model._layout()['calls'] if x[0] == 's!C1')
results = []
for i, rates in enumerate(json.loads(sys.argv[1])):
    if i in (0, 1, 3):
        normal = model.run_model(**model.make_request(rates={'rate': rates}))
        results.append([normal['targets']['Result'], normal['branch_hits']])
    else:
        values = {'rate': [runtime.ExcelError(x) if x == '#N/A' else x for x in rates], '__branches__': {}}
        results.append([fn(values, refs, *indices), values['__branches__']])
print(json.dumps(results))
""", json.dumps(rates)], cwd=out)
    assert json.loads(receipt) == [[value, {"result:1:iferror": 2 if type(value) is int else 1}]
                                   for value in expected]
    for inputs, value in zip(rates, expected, strict=True):
        evaluator = FormulaEvaluator(root / "source.xlsx")
        try:
            for row, item in enumerate(inputs, start=1):
                evaluator.workbook["S"].cell(row, 2).value = item
            assert evaluator.evaluate_cell("S", 1, 3) == value
            assert evaluator.branches[0]["selected_argument"] == (2 if type(value) is int else 1)
        finally:
            evaluator.close()


@pytest.mark.parametrize(("fixture_model", "rates", "expected"), [
    (("=IFERROR(AND(NamedRate),2)", "S!B1"), [None, 0], 2),
    (("=IFERROR(OR(NamedRate),2)", "S!B1:B2"), [0, 0], False),
    ('=IFERROR(OR(A1&"",FALSE),2)', [0, 0], False),
    ('=IFERROR(AND("false","TRUE"),2)', [0, 0], False),
    ('=IFERROR(OR("TrUe","0"),2)', [0, 0], True),
    ('=IFERROR(OR(" true "),2)', [0, 0], 2),
], indirect=["fixture_model"])
def test_v2_logical_named_references_and_text(fixture_model, rates, expected):
    from excel_to_act.steps.step3.calculation import FormulaEvaluator

    root, domain, out = fixture_model
    path = root.parent / "design.json"
    path.write_text(json.dumps(_operator_definition(root)), encoding="utf8")
    layout = root / "input_layout.json"
    data = json.loads(layout.read_bytes())
    data["variable_contract"]["external_specs"]["rate"]["allow_blank"] = True
    layout.write_text(json.dumps(data), encoding="utf8")
    generalize.build_parametric_model(root, domain, out, path)
    receipt = subprocess.check_output([sys.executable, "-B", "-E", "-s", "-S", "-c", """
import json, model, sys
result = model.run_model(**model.make_request(rates={'rate': json.loads(sys.argv[1])}))
print(json.dumps([result['targets']['Result'], result['branch_hits']]))
""", json.dumps(rates)], cwd=out)
    arm = 2 if type(expected) is int else 1
    actual, hits = json.loads(receipt)
    assert (actual is expected if type(expected) is bool else actual == expected)
    assert hits == {"result:1:iferror": arm}

    evaluator = FormulaEvaluator(root / "source.xlsx")
    try:
        for row, item in enumerate(rates, start=1):
            evaluator.workbook["S"].cell(row, 2).value = item
        actual = evaluator.evaluate_cell("S", 1, 3)
        assert (actual is expected if type(expected) is bool else actual == expected)
        assert evaluator.branches[0]["selected_argument"] == arm
    finally:
        evaluator.close()


def test_batch_runs_named_cases_in_order_without_carryover(fixture_model):
    root, domain, out = fixture_model
    generalize.build_parametric_model(root, domain, out)
    python = [sys.executable, "-B", "-E", "-s", "-S"]
    full = json.loads(subprocess.check_output(
        python + ["-c", "import model,json; print(json.dumps(model.make_request({'Amount':2})))"], cwd=out))
    rows = [{"case_id": "b", "rates": {"rate": [6, 7]}, "parameters": {"Amount": 2}},
            {"case_id": "a"}, {"case_id": "c", **full}, {"case_id": "again", "parameters": {}}]
    path, result = out / "cases.json", out / "result.json"
    path.write_text(json.dumps(rows), encoding="utf-8")
    cmd = python + ["model.py", "--batch", str(path)]
    compact = json.loads(subprocess.check_output(cmd, cwd=out))
    assert [r["case_id"] for r in compact] == ["b", "a", "c", "again"]
    assert [r["targets"]["Result"] for r in compact] == [28, 4, 12, 4]
    assert all("cells" not in r and r["formula_count"] == 2 for r in compact)
    assert compact[0]["dependency_sha256"] != compact[2]["dependency_sha256"]
    audit_cmd = cmd + ["--include-cells", "--workers", "2", "--out", str(result)]
    assert json.loads(subprocess.check_output(audit_cmd, cwd=out)) == {"case_count": 4}
    audit = json.loads(result.read_bytes())
    for short, actual in zip(compact, audit, strict=True):
        assert {key: actual[key] for key in short} == short
        assert actual["cells"]["s!C1"] == short["targets"]["Result"]
    assert audit[1]["external_inputs"] == audit[3]["external_inputs"] == {"rate": [2, 3]}
    for invalid, message in [([], "nonempty"), ([rows[0], rows[0]], "duplicate"),
                             ([{"case_id": "x", "parameters": None}], "Case x"),
                             ([{"case_id": "x", **full, "rates": {}}], "Case x"),
                             ([{"case_id": "x", "inputs": {}}], "Case x")]:
        path.write_text(json.dumps(invalid), encoding="utf-8")
        proc = subprocess.run(cmd, cwd=out, capture_output=True)
        assert proc.returncode and message.encode() in proc.stderr
    path.write_text(json.dumps([rows[1], {"case_id": "bad", "parameters": {"Amount": 3}}]), encoding="utf-8")
    proc = subprocess.run(audit_cmd, cwd=out, capture_output=True)
    assert proc.returncode and b"Case bad" in proc.stderr
    assert json.loads(result.read_bytes()) == audit


def test_lookup_indexes_preserve_first_match_and_lazy_cells():
    names = {"header": {"kind": "vector", "items": [{"address": x} for x in "abc"]},
             "t": {"kind": "table", "row_count": 4, "column_count": 2,
                   "columns": {"1": [{"address": x} for x in "defg"],
                               "2": [{"address": x} for x in "hijk"]}}}
    values = {"__names__": names, "__lookup_cache__": {},
              "__source_values__": dict(a="A", b="a", c="B", d="header", e=1, f=1, g=5, i=17, k=25)}
    assert runtime.match(lambda: "a", lambda: runtime.lookup_name(values, "Header"), lambda: 0) == 1
    table = runtime.lookup_name(values, "T")
    assert runtime.lookup_name(values, "t") is table
    assert runtime.vlookup(lambda: 1.0, lambda: table, lambda: 2, lambda: False) == 17
    assert runtime.vlookup(lambda: 4, lambda: table, lambda: 2) == 17
    assert runtime.vlookup(lambda: 5, lambda: table, lambda: 2) == 25
    assert runtime.vlookup(lambda: 0, lambda: table, lambda: 2).code == "#N/A"
    assert runtime.vlookup(lambda: 4, lambda: table, lambda: 2, lambda: False).code == "#N/A"
    with pytest.raises(runtime.CalculationBlocked, match="missing"):
        runtime.vlookup(lambda: "header", lambda: table, lambda: 2, lambda: False)


def test_pending_lookup_is_retried_before_caching():
    values = {"__lookup_cache__": {}, "v": runtime.PendingFormula(5),
              "__names__": {"rows": {"kind": "vector", "items": [{"variable_id": "v"}]}}}
    with pytest.raises(runtime.FormulaRequired):
        runtime.indirect(lambda: "rows", lambda name: runtime.lookup_name(values, name))
    assert not values["__lookup_cache__"]
    values["v"] = 1
    assert runtime.lookup_name(values, "rows") == [1]


def test_only_unmapped_numeric_lookup_literals(fixture_model):
    root, _, _ = fixture_model
    book = root / "source.xlsx"
    names = {"t": {"kind": "table", "columns": {"1": [
        {"missing_address": f"s!{addr}"} for addr in ("B1", "B2", "C1", "C2")]}}}
    assert generalize._extra_literals(book, ["S!B1:B2"], names) == {"s!B1": 2, "s!B2": 3}
    for address in ("S!A1", "S!C1", "S!C2"):
        with pytest.raises(ValueError, match="unmapped numeric"):
            generalize._extra_literals(book, [address], names)


def test_binary_resolves_both_precedents_before_propagating_error():
    with pytest.raises(runtime.FormulaRequired):
        runtime.binary("+", lambda: runtime.ExcelError("#REF!"),
                       lambda: runtime.literal(runtime.PendingFormula(1)))
