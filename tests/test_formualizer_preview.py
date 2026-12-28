"""The optional native calculation cannot stand in for approved discovery."""

import json
import os
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step4.discovery import discover_active_trace
from excel_to_act.views import studio_actions


def _approved_model(tmp_path, flag=2, formula="=IF(Scenario=2,D5,K9)"):
    source = tmp_path / "input" / "quarter.xlsx"
    source.parent.mkdir(parents=True)
    with_workflow = tmp_path / "project" / "workflow"
    book = Workbook()
    inputs = book.active
    inputs.title = "Plan inputs"
    inputs["H7"] = flag
    model = book.create_sheet("O'Brien Model")
    model["D5"], model["K9"] = 17, 29
    model["F12"] = formula
    model["G12"] = "=IF(Scenario=2,F12,1/0)"
    book.defined_names.add(DefinedName("Scenario", attr_text="'Plan inputs'!$H$7"))
    book.defined_names.add(DefinedName("Margin", attr_text="'O''Brien Model'!$F$12"))
    book.save(source)
    book.close()
    workflow.create_workflow(with_workflow, {
        "source_id": "independent-demo", "run_id": "test",
        "workbook_path": str(source), "workbook_sha256": workflow.hash_file(source),
    })
    for stage in (1, 2, 3):
        report = {"status": "ready_for_review"}
        if stage == 3:
            report["design"] = {"targets": [
                {"target_id": "margin", "selector": "Margin", "shape": [], "result_order": 0},
                {"target_id": "comparison", "selector": "'O''Brien Model'!F12:G12",
                 "shape": [1, 2], "result_order": 1},
            ]}
        workflow.append_stage_artifact(with_workflow, stage, "checkpoint.json", report, "Synthetic checkpoint.")
        for role in ("agent", "human"):
            workflow.record_decision(with_workflow, stage, role, "approve", "Synthetic checkpoint approval.")
    return with_workflow, source


def _contents(root: Path):
    return {file.relative_to(root): file.read_bytes() for file in root.rglob("*") if file.is_file()}


def test_cli_and_studio_use_same_read_only_preview(tmp_path, monkeypatch):
    from excel_to_act import formualizer_engine as native

    root, source = _approved_model(tmp_path)
    before = _contents(root)
    calls = []

    def evaluate(positions):
        calls.append(positions)
        return [17 if col == 6 else 18 for _sheet, _row, col in positions]

    monkeypatch.setattr(native, "probe", object)
    monkeypatch.setattr(native, "load", lambda _wb, path: (
        calls.append(path) or SimpleNamespace(evaluate_cells=evaluate)
    ))
    cli = CliRunner().invoke(app, ["step4", "discover", "--workflow", str(root), "--formualizer-preview"])
    browser = studio_actions.run_action(root, {"origin": "native"}, "step4-numeric-preview", {}, None,
                                        lambda _: None)
    result = json.loads(cli.stdout)
    assert cli.exit_code == 1  # One result differs.
    assert result == browser
    assert result["status"] == "mismatch" and result["mode"] == "numeric_only"
    assert result["engine"] == "formualizer" and not result["fallback"]
    assert result["engine_version"] == native.PIN and result["source_sha256"] == workflow.hash_file(source)
    assert result["targets"]["margin"]["matches"] is True
    assert result["targets"]["comparison"] == {
        "selector": "'O''Brien Model'!F12:G12", "python": [[17, 17]], "formualizer": [[17, 18]],
        "matches": False,
    }
    assert calls == [source, [("O'Brien Model", 12, 6), ("O'Brien Model", 12, 7)]] * 2
    assert _contents(root) == before
    assert not (root / "stage4").exists()
    assert discover_active_trace(root)["status"] == "pass"


def test_preview_reports_missing_engine_and_preserves_python_blocker(tmp_path, monkeypatch):
    from excel_to_act import formualizer_engine as native

    root, source = _approved_model(tmp_path / "supported")
    blocked, _ = _approved_model(tmp_path / "blocked", formula="=UNSUPPORTED()")
    calls = []

    def unavailable():
        calls.append(True)
        raise native.PinUnavailable("wheel unavailable")

    monkeypatch.setattr(native, "probe", unavailable)
    fallback = discover_active_trace(root, formualizer_preview=True)
    assert fallback["status"] == "fallback" and fallback["requested_engine"] == "formualizer"
    assert fallback["engine"] == "python" and fallback["fallback"]
    assert fallback["source_sha256"] == workflow.hash_file(source)
    assert fallback["targets"]["margin"]["python"] == 17
    assert fallback["reason"] == "wheel unavailable"
    workflow.record_decision(root, 3, "agent", "reject", "Withdraw approval before the next run.", return_to=3)
    unapproved = discover_active_trace(root, formualizer_preview=True)
    assert unapproved["status"] == "blocked" and "approval" in unapproved["reason"]
    rejected = discover_active_trace(blocked, formualizer_preview=True)
    assert rejected["status"] == "blocked" and "UNSUPPORTED" in rejected["reason"]
    assert calls == [True]
    assert not (root / "stage4").exists() and not (blocked / "stage4").exists()


def test_preview_discards_results_when_source_changes(tmp_path, monkeypatch):
    from excel_to_act import formualizer_engine as native

    root, source = _approved_model(tmp_path)

    def changed_source(positions):
        source.write_bytes(b"changed after Python evaluation")
        return [17] * len(positions)

    monkeypatch.setattr(native, "probe", object)
    monkeypatch.setattr(native, "load", lambda *_: SimpleNamespace(evaluate_cells=changed_source))
    result = discover_active_trace(root, formualizer_preview=True)
    assert result["status"] == "blocked" and "source workbook changed" in result["reason"]
    assert "targets" not in result and not (root / "stage4").exists()


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_FORMUALIZER") != "1", reason="opt-in native wheel")
@pytest.mark.parametrize(("flag", "value", "branch_error"), [(2, 17, 17), (4, 29, {"excel_error": "#DIV/0!"})])
def test_live_wheel_on_shifted_and_renamed_model(tmp_path, flag, value, branch_error):
    root, _ = _approved_model(tmp_path, flag)
    result = discover_active_trace(root, formualizer_preview=True)
    assert result["status"] == "match", result
    assert result["targets"]["margin"]["formualizer"] == value
    assert result["targets"]["comparison"]["formualizer"] == [[value, branch_error]]
    assert not (root / "stage4").exists()
