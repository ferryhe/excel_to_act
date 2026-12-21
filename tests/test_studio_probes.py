from pathlib import Path
import sys
from types import SimpleNamespace

import pytest

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step5 import scenario_excel, workflow
from excel_to_act.views import studio_actions, studio_probes


def test_python_probe_instruments_the_generated_family_variant(tmp_path, monkeypatch):
    source, target = "Model!A1", "Model!B1"
    rows = [{"address": addr, "variable_id": variable, "indices": [0]}
            for addr, variable in ((source, "x"), (target, "y"))]
    (tmp_path / "variant_v1.json").write_bytes(wf.json_bytes({"formula_cells": rows}))
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "path", sys.path.copy())

    def variant(values, refs, index):
        value = values[refs[0]][index]
        values["__branches__"]["y:1:ifna"] = 2 if value == "#N/A" else 1
        return 0 if value == "#N/A" else value

    families = {"y": lambda *args: 7, "y_variant_2": variant}

    def run():
        values = {"x": [3], "__branches__": {}}
        result = families["y_variant_2"](values, ["x"], 0)
        return {"status": "pass", "cells": {source: values["x"][0], target: result}}

    monkeypatch.setitem(sys.modules, "model", SimpleNamespace(run_model=run, runtime=SimpleNamespace(ExcelError=str)))
    monkeypatch.setitem(sys.modules, "formula_families_v1", SimpleNamespace(FAMILY_FUNCTIONS=families))
    assert studio_probes._python_control({"forced_cell": source}, {"origin": target}, "v1", {}) == {
        "python": 0, "control": {source: 3, target: 3}, "branch_hits": {"y:1:ifna": 2},
    }


@pytest.mark.parametrize(("op", "error", "hit", "message"), [
    ("ifna", "#N/A", 2, None),
    ("iferror", "#N/A", 2, None),
    ("if", "#N/A", 2, "尚不支持"),
    ("ifna", "#DIV/0!", 2, "尚不支持"),
    ("ifna", "#N/A", 1, "预期不符"),
])
def test_exception_probe_checks_supported_handler_and_fallback(tmp_path, monkeypatch, op, error, hit, message):
    def write(name, value):
        path = tmp_path / name
        path.write_bytes(wf.json_bytes(value))
        return path

    site = f"charge:1:{op}"
    arm = f"{site}/fallback"
    target = {"origin": "Model!B1", "formula": f"={op.upper()}(A1,0)"}
    spec = {"forced_cell": "Model!A1", "forced_value": {"excel_error": error}, "expected": 0, "case_id": "saved"}
    catalog = {"sites": {site: target}, "exception_tests": {arm: spec}}
    layout = write("input_layout.json", {"branch_catalog": catalog, "variable_contract": {}})
    previous = write("previous.json", {"arm": "another:1:iferror/fallback"})
    source = write("workbook.xlsx", {})
    manifest = write("model_manifest.json", {})
    stage = {"source_sha256": wf.hash_file(source), "bundle": {
        "path": str(tmp_path), "manifest_path": str(manifest), "files": {layout.name: wf.hash_file(layout)},
    }}
    raw = write("raw.json", {"scenario_id": "saved"})
    request = write("request.json", {})
    case = {key: {"path": str(path), "sha256": wf.hash_file(path)}
            for key, path in (("raw_request", raw), ("public_request", request))}
    monkeypatch.setattr(wf, "load_workflow", lambda root: (root, {"source": {"step1_source_copy_path": str(source)}}))
    monkeypatch.setattr(workflow, "_exact_case_matrix", lambda contract: ([case], [{"variant_id": "v1"}]))
    control = {"Model!A1": 2, "Model!B1": 2}
    probe = {"branch_hits": {site: hit}, "control": control, "python": 0}
    monkeypatch.setattr(studio_probes.subprocess, "run",
                        lambda *args, **kwargs: SimpleNamespace(returncode=0, stdout=wf.json_bytes(probe)))
    monkeypatch.setattr(studio_probes, "_excel_control", lambda *args: (0, control))
    (tmp_path / "studio-work").mkdir()

    if message:
        with pytest.raises(ValueError, match=message):
            studio_probes.ensure_probes(tmp_path, stage, [previous], lambda line: None)
        assert not list((tmp_path / "studio-work").iterdir())
    else:
        existing, receipt = studio_probes.ensure_probes(tmp_path, stage, [previous], lambda line: None)
        assert existing == previous
        assert wf.read_json(receipt) == {
            **probe, **spec, "arm": arm, "cell": target["origin"], "original_formula": target["formula"],
            "match": True, "included_in_coverage": False, "excel": 0,
            "source_sha256": stage["source_sha256"], "bundle_manifest_sha256": wf.hash_file(manifest),
        }


@pytest.mark.parametrize("output_scope", [False, True])
def test_studio_variations_reuses_current_probes_and_prepares_once(tmp_path, monkeypatch, output_scope):
    def write(path, value):
        path.write_bytes(wf.json_bytes(value))
        return path

    managed = tmp_path / "studio-work" / "exceptions"
    managed.mkdir(parents=True)
    model = write(tmp_path / "model_manifest.json", {})
    stage4 = write(tmp_path / "generation_report.json", {"verified_request_variant_count": 1,
                                                         "bundle": {"manifest_path": str(model)}})
    stage3 = write(tmp_path / "design.json", {
        "ontology": {"schema_version": "step3.ontology.v2" if output_scope else "step3.ontology.v1"},
    })
    current = write(managed / "current.json", {"bundle_manifest_sha256": wf.hash_file(model)})
    supplied = write(managed / "supplied.json", {})
    stale = write(tmp_path / "stale.json", {"bundle_manifest_sha256": "old-bundle"})
    previous = {"input_files": {f"exception:{path.stem}": {"path": str(path), "sha256": wf.hash_file(path)}
                                for path in (current, stale)}}
    monkeypatch.setattr(wf, "require_stage_approved", lambda *_: ({}, {"artifact": {"json": stage4.name}}))
    monkeypatch.setattr(wf, "current_revision", lambda _, stage: {3: {"artifact": {"json": stage3.name}},
                                                                  5: previous}[stage])
    steps = []
    prepared = tmp_path / "prepared.json"

    def ensure(root, report, existing, log):
        assert root == tmp_path and report == wf.read_json(stage4)
        assert existing == [current, supplied]
        steps.append("probe")
        return [*existing, prepared]

    def run(root, *, exception_reports, output_scope, progress):
        assert root == tmp_path and exception_reports == [current, supplied, prepared]
        steps.append(output_scope)
        return {"status": "pass"}

    monkeypatch.setattr(studio_probes, "ensure_probes", ensure)
    monkeypatch.setattr(workflow, "run_variations", run)
    assert studio_actions._variations(tmp_path, lambda _: None) == {"status": "pass"}
    assert steps == ["probe", output_scope]


@pytest.mark.parametrize(("native_formula", "valid"), [
    ('=IFNA(A1,"_xlfn.IFNA(")', True),
    ('=IFNA(B1,"_xlfn.IFNA(")', False),
    ('=IFNA(A1,"IFNA(")', False),
])
def test_excel_probe_accepts_only_equivalent_ifna_readback(tmp_path, monkeypatch, native_formula, valid):
    dependency = SimpleNamespace(Value2=-2146826246)
    result = SimpleNamespace(Formula=native_formula, Value2=0)
    sheet = SimpleNamespace(Cells=SimpleNamespace(Item=lambda row, col: (dependency, result)[col - 1]))
    book = SimpleNamespace(Worksheets=SimpleNamespace(Item=lambda name: sheet))
    excel = SimpleNamespace(CalculationState=0, CalculateFullRebuild=lambda: None)
    control = {"Model!A1": 2, "Model!B1": 2}

    def capture(*args, output, after_capture):
        (output / "control.json").write_bytes(wf.json_bytes({"cells": control}))
        after_capture(excel, book)
        assert dependency.Formula == "=NA()"

    monkeypatch.setattr(scenario_excel, "capture_scenarios", capture)
    args = (Path("workbook.xlsx"), {"external_bindings": []}, {"input_overrides": []}, {},
            {"forced_cell": "Model!A1", "forced_value": {"excel_error": "#N/A"}},
            {"origin": "Model!B1", "formula": '=_xlfn.IFNA(A1,"_xlfn.IFNA(")'}, tmp_path)
    if valid:
        assert studio_probes._excel_control(*args) == (0, control)
    else:
        with pytest.raises(ValueError, match="公式或错误类型不一致"):
            studio_probes._excel_control(*args)
