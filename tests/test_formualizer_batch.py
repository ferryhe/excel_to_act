"""Approved Rust batches use the actual wheel when enabled and keep Python fallbacks typed."""

import hashlib
import json
import os
from pathlib import Path
from types import SimpleNamespace
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.utils.cell import quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
import pytest
from typer.testing import CliRunner

from excel_to_act import formualizer_engine as native
from excel_to_act.interfaces.cli import app
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.formualizer_batch import _evaluate_cases, _position, run_formualizer_batch
from excel_to_act.steps.step3.calculation import FormulaEvaluator
from excel_to_act.steps.step3.exact_cases import _digest, _public_digest

TOLERANCES = {"absolute": 1e-12, "relative": 1e-12}
LIVE = pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_FORMUALIZER") != "1",
                          reason="opt-in native wheel")


def _write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(workflow.json_bytes(data))
    return {"path": str(path), "sha256": workflow.hash_file(path)}


def _fixture(tmp_path, shifted=False):
    source = tmp_path / "input.xlsx"
    root = tmp_path / "workflow"
    input_sheet, output_sheet, rate_sheet = (
        ("Data Entry", "O'Brien Results", "Plan Rates") if shifted else ("Inputs", "Model", "Rates")
    )
    flag, gap, amount, nonce = ("H7", "H8", "H9", "B4") if shifted else ("B2", "B3", "B4", "J8")
    rate1, rate2, lookup = ("K17", "K18", "G33:H33") if shifted else ("D2", "D3", "A10:B10")
    output_cells = ["P12", "Q12", "R12", "S12"] if shifted else ["E4", "F4", "G4", "H4"]

    def inp(cell):
        return f"{quote_sheetname(input_sheet)}!{cell}"

    def rate(cell):
        return f"{quote_sheetname(rate_sheet)}!{cell}"

    book = Workbook()
    inputs = book.active
    inputs.title = input_sheet
    inputs[flag], inputs[gap], inputs[amount], inputs[nonce] = 2, 100, 5, 0
    rates = book.create_sheet(rate_sheet)
    rates[rate1], rates[rate2] = "=9", "=8"
    left, right = lookup.split(":")
    rates[left], rates[right] = "s", 91
    outputs = book.create_sheet(output_sheet)
    outputs[output_cells[0]] = (
        f"=IF({inp(flag)}=2,{inp(amount)}*{rate(rate1)},({inp(amount)}+1)*{rate(rate2)})+{inp(gap)}"
    )
    outputs[output_cells[1]] = f"={inp(flag)}=2"
    outputs[output_cells[2]] = "=1/0"
    outputs[output_cells[3]] = f'=VLOOKUP("ſ",{rate(lookup)},2,FALSE)'
    names = ("Premium", "Branch", "TypedError", "Lookup")
    for name, address in zip(names, output_cells, strict=True):
        book.defined_names.add(DefinedName(name, attr_text=f"{quote_sheetname(output_sheet)}!{address}"))
    book.save(source)
    book.close()
    if shifted:
        cached = source.with_name("stale-cache.xlsx")
        with ZipFile(source) as original, ZipFile(cached, "x") as copy:
            for entry in original.infolist():
                data = original.read(entry)
                if entry.filename == "xl/worksheets/sheet3.xml":
                    data = data.replace(b"<v></v>", b"<v>-999</v>")
                copy.writestr(entry, data)
        cached.replace(source)
    digest = workflow.hash_file(source)
    targets = [{"selector": name, "target_id": name, "result_order": index, "shape": [],
                "start_cells": [f"{quote_sheetname(output_sheet)}!{address}"]}
               for index, (name, address) in enumerate(zip(names, output_cells, strict=True))]
    workflow.create_workflow(root, {"workbook_path": str(source), "workbook_sha256": digest})
    boundary = _write(tmp_path / "boundary.json", {"synthetic": True})
    inventory = _write(tmp_path / "inventory.json", {"synthetic": True})
    core_cases, variants, replay = [], [], []
    for index, (switch, quantity, vector) in enumerate(((2, 5, [3, 4]), (3, 7, [11, 6]), (2, 5, [3, 4]))):
        case_id = f"case-{index}"
        evidence = tmp_path / "case-evidence" / case_id
        changes = [(flag, switch), (amount, quantity), (nonce, index)]
        raw = [{"qualified_address": inp(cell), "value": value} for cell, value in changes]
        public = {"inputs": dict(changes), "external_data": {"rates": vector}}
        cuts = {rate(f"{rate1}:{rate2}"): {"values": vector}}
        raw_ref = _write(evidence / "raw.json", {"input_overrides": raw})
        public_ref = _write(evidence / "public.json", public)
        producer = _write(evidence / "producer.json", {"source_sha256": digest, "cuts": cuts})
        cut_cells = {f"{rate_sheet}!{cell}": {"boundary_variable_id": "rates", "value": value,
                                              "source_formula": formula,
                                              "source_formula_sha256": hashlib.sha256(formula.encode()).hexdigest(),
                                              "capture_artifact_sha256": producer["sha256"]}
                     for cell, value, formula in zip((rate1, rate2), vector, ("=9", "=8"), strict=True)}
        evaluator = FormulaEvaluator(source, external_overrides=cut_cells)
        try:
            for cell, val in changes:
                evaluator.workbook[input_sheet][cell] = val
            for address in output_cells:
                sheet, row, col = native.position(f"{output_sheet}!{address}")
                evaluator.evaluate_cell(sheet, row, col, dependency=False)
            trace_rows = list(evaluator.cells.values())
        finally:
            evaluator.close()
        trace = _write(evidence / "trace.json", {
            "case_id": case_id, "source_sha256": digest, "input_sha256": _digest(raw),
            "request_sha256": raw_ref["sha256"], "producer_sha256": producer["sha256"], "cells": trace_rows,
        })
        core_cases.append({"case_id": case_id, "raw_request": raw_ref, "public_request": public_ref,
                           "producer": producer, "trace": trace})
        variants.append({"input_sha256": _public_digest(public["inputs"]),
                         "dependency_sha256": _public_digest(public["external_data"]),
                         "raw_input_sha256": _digest(raw), "trace_sha256": trace["sha256"],
                         "producer_sha256": producer["sha256"]})
        edits = {_position(record["qualified_address"]): record["value"] for record in raw}
        edits.update({_position(rate(cell)): value for cell, value in zip((rate1, rate2), vector, strict=True)})
        replay.append((case_id, edits, trace_rows))

    manifest = _write(tmp_path / "cases.json", {"cases": core_cases})
    cases = []
    for core in core_cases:
        case = {name: ref for name, ref in core.items() if name != "case_id"}
        case_id = core["case_id"]
        evidence = tmp_path / "case-evidence" / case_id
        identity = {"source_sha256": digest, "boundary_sha256": boundary["sha256"],
                    "case_manifest": manifest, **core}
        base = {"status": "pass", "selection_basis": "exact_case", "case_identity": identity}
        case["profile"] = _write(evidence / "profile.json", {
            **base, "schema_version": "step3.exact_case_family_profile.v1",
            "exact_case_trace": core["trace"], "inventory": inventory,
        })
        mapping = _write(evidence / "map.json", {
            "selection_basis": "exact_case", "case_id": case_id, "case_manifest": manifest,
            "source_family_profile": case["profile"], "exact_case_trace": core["trace"],
            "source": {"source_sha256": digest},
        })
        case["plan"] = _write(evidence / "plan.json", {
            **base, "schema_version": "step3.semantic_plan.v1", "source": {"source_sha256": digest},
            "reference_resolution": {}, "execution_plan": {"passes": []}, "semantic_map_input": mapping,
            "evidence": {"source_family_profile": case["profile"], "exact_case_trace": core["trace"]},
        })
        cases.append(case)

    bundle = root / "stage4" / "bundle"
    layout = _write(bundle / "input_layout.json", {"branch_catalog": {}, "variable_contract": {
        "support_domain": {"status": "exact_cases", "cases": cases, "tolerances": TOLERANCES},
        "verified_cases": variants, "input_boundary": {"artifact": {"json_sha256": boundary["sha256"]}},
    }})
    model = _write(bundle / "model_manifest.json", {"schema_version": "step4.modular_model.v1",
                                                   "source_sha256": digest,
                                                   "files": {"input_layout.json": layout["sha256"]}})
    stage3 = None
    for stage in (1, 2, 3, 4):
        report = {"status": "ready_for_review"}
        if stage == 3:
            report["design"] = {"targets": targets}
        if stage == 4:
            report.update(schema_version="step4.generation_report.v1", bundle={
                "path": str(bundle), "files": {"input_layout.json": layout["sha256"],
                                               "model_manifest.json": model["sha256"]},
            })
        revision = workflow.append_stage_artifact(
            root, stage, "checkpoint.json", report, "Synthetic test checkpoint.",
            input_stages={3: stage3["artifact"]["json_sha256"]} if stage == 4 else None,
        )
        if stage == 3:
            stage3 = revision
        for role in ("agent", "human"):
            workflow.record_decision(root, stage, role, "approve", "Synthetic test approval.")
    specs = [(item["selector"], [], [_position(item["start_cells"][0])]) for item in targets]
    return root, source, specs, replay, cases


@LIVE
@pytest.mark.parametrize("shifted", [False, True])
def test_live_cli_native_batch_matches_changed_and_restored_targets(tmp_path, shifted):
    root, source, _, _, _ = _fixture(tmp_path, shifted)
    before = {path: path.read_bytes() for path in root.rglob("*") if path.is_file()}
    workbook_sha = workflow.hash_file(source)
    cli = CliRunner().invoke(app, ["workflow", "batch", "--workflow", str(root), "--engine", "formualizer"])
    result = json.loads(cli.stdout)
    assert cli.exit_code == 1 and result["status"] == "fallback", result
    assert result["reference"] == "approved_python_trace"
    assert result["stats"]["workbook_loads"] == 1 and result["stats"]["evaluate_cells_calls"] == 3
    assert result["stats"]["formualizer_cells"] == 9 and result["stats"]["python_cells"] == 3
    assert [row["targets"]["Premium"] for row in result["results"]] == [115, 148, 115]
    assert all(row["targets"]["Branch"] is flag
               for row, flag in zip(result["results"], (True, False, True), strict=True))
    for row in result["results"]:
        assert row["targets"]["TypedError"] == {"excel_error": "#DIV/0!"}
        assert row["targets"]["Lookup"] == {"excel_error": "#N/A"}
        assert list(row["fallbacks"].values()) == [{"reason": "result_mismatch", "native_value": 91}]
    assert workflow.hash_file(source) == workbook_sha
    assert {path: path.read_bytes() for path in root.rglob("*") if path.is_file()} == before


@LIVE
def test_live_sparse_requests_restore_omitted_literals_and_formulas(tmp_path):
    _, source, specs, replay, _ = _fixture(tmp_path, True)
    # The first case writes sparse literals and a formula cut. The next uses the stored values.
    case_id, edits, trace = replay[1]
    targets = specs[:2]
    source_evaluator = FormulaEvaluator(source)
    try:
        for _, _, (pos,) in targets:
            sheet, row, col = pos
            source_evaluator.evaluate_cell(sheet, row, col, dependency=False)
        restored = list(source_evaluator.cells.values())
    finally:
        source_evaluator.close()
    results, stats = _evaluate_cases(source, targets, [(case_id, edits, trace),
                                                      ("restored", {}, restored),
                                                      (case_id, edits, trace)], TOLERANCES)
    assert [row["targets"]["Premium"] for row in results] == [148, 145, 148]
    assert stats["formualizer_cells"] == 6 and stats["workbook_loads"] == 2


def test_missing_engine_returns_explicit_fallback_and_stale_evidence_blocks(tmp_path, monkeypatch):
    root, source, _, _, cases = _fixture(tmp_path)

    def unavailable():
        raise native.PinUnavailable("wheel unavailable")

    monkeypatch.setattr(native, "probe", unavailable)
    result = run_formualizer_batch(root)
    assert result["status"] == "fallback" and result["stats"]["formualizer_cells"] == 0
    assert result["stats"]["python_cells"] == 12
    assert result["results"][0]["fallbacks"]["Model!E4"] == {
        "reason": "native_unavailable", "detail": "wheel unavailable",
    }
    trace = Path(cases[0]["trace"]["path"])
    trace.write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="trace changed"):
        run_formualizer_batch(root)
    source.unlink()
    with pytest.raises(ValueError, match="source workbook is missing or changed"):
        run_formualizer_batch(root)



def test_unusable_native_results_keep_python_value_and_type(tmp_path, monkeypatch):
    root, _, _, _, _ = _fixture(tmp_path)
    book = SimpleNamespace(sheet_names=["Inputs", "Model", "Rates"], set_values=lambda *args: None,
                           evaluate_cells=lambda _positions: [10, 1, None, {"type": "Error", "kind": "NImpl"}])
    monkeypatch.setattr(native, "probe", object)
    monkeypatch.setattr(native, "load", lambda *_: book)
    result = run_formualizer_batch(root)
    first = result["results"][0]
    assert first["targets"] == {"Premium": 115, "Branch": True, "TypedError": {"excel_error": "#DIV/0!"},
                                "Lookup": {"excel_error": "#N/A"}}
    assert first["targets"]["Branch"] is True
    assert {address: data["reason"] for address, data in first["fallbacks"].items()} == {
        "Model!E4": "result_mismatch", "Model!F4": "result_mismatch",
        "Model!G4": "missing_or_unresolved", "Model!H4": "unsupported_result",
    }
    assert result["stats"]["formualizer_cells"] == 0
