from __future__ import annotations

from contextlib import closing
import hashlib
import json
import os
import shutil
from pathlib import Path
from types import SimpleNamespace

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps.step3 import calculation
from excel_to_act.steps.step3.calculation import CalculationBlocked, ExcelError, FormulaEvaluator


def _formula_workbook(path: Path) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet["A10"], sheet["B10"] = "key", "value"
    sheet["A11"], sheet["B11"] = 1, 10
    sheet["A12"], sheet["B12"] = 1, 20
    sheet["A13"], sheet["B13"] = 3, None
    sheet["A14"], sheet["B14"] = 4, 40
    sheet["D1"] = "=IF(FALSE,1/0,7)"
    sheet["D2"] = "=IFERROR(1/0,3)"
    sheet["D3"] = "=IFERROR(UNSUPPORTED(),3)"
    sheet["D14"] = "=IFNA(#N/A,4)"
    sheet["D15"] = "=IFERROR('[External.xlsx]Sheet1'!A1,3)"
    sheet["D4"] = "=VLOOKUP(1,A10:B14,2,FALSE)"
    sheet["D5"] = "=VLOOKUP(1,A10:B14,2,TRUE)"
    sheet["D6"] = "=VLOOKUP(2,A10:B14,2,TRUE)"
    sheet["D7"] = "=VLOOKUP(3,A10:B14,2,TRUE)"
    sheet["D8"] = "=VLOOKUP(0,A10:B14,2,TRUE)"
    sheet["D9"] = "=VLOOKUP(9,A10:B14,2,FALSE)"
    sheet["D10"] = "=MATCH(1,A11:A12,0)"
    sheet["D11"] = "=SUMPRODUCT((A11:A14>1)*(B11:B14))"
    sheet["D12"] = "=SUM(A11:OFFSET(A11,2,0))"
    sheet["D13"] = '=INDIRECT("B11")'
    sheet["E20"], sheet["E21"] = 5, 6
    sheet["G20"] = ArrayFormula(ref="G20:H20", text="=TRANSPOSE(E20:E21)")
    sheet["A30"] = "=A30+1"

    premium = workbook.create_sheet("Premium")
    premium["H1"] = "=2+3"
    premium["H2"] = "=1"
    premium["H3"] = "=6"
    premium["J1"] = "=H3/(H1-H2)"
    main = workbook["Main"]
    for cell, value in {"C3": 0, "C4": "Male", "C6": 30, "C7": 10, "C8": 1000,
                        "J48": 0.035, "O26": "Yes"}.items():
        main[cell] = value
    workbook.save(path)
    return path


def _baseline_for(path: Path) -> Path:
    source_hash = hashlib.sha256(path.read_bytes()).hexdigest()
    baseline = {
        "schema_version": "gp.excel_oracle.v1",
        "tool": "step5.oracle",
        "status": "pass",
        "engine": "Microsoft Excel",
        "source_sha256": source_hash,
        "source_copy_sha256": source_hash,
        "macros_executed": False,
        "engine_settings": {"xlm_preflight": "clear", "automation_security": 3, "events_enabled": False},
        "input_overrides": [],
        "primary_inputs": {
            "C3": {"value": 0}, "C4": {"value": "Male"}, "C6": {"value": 30},
            "C7": {"value": 10}, "C8": {"value": 1000}, "J48": {"value": 0.035},
            "O26": {"value": "Yes"},
        },
        "after_full_rebuild": {
            "H1": {"value": 5, "formula": "=2+3"},
            "H2": {"value": 1, "formula": "=1"},
            "H3": {"value": 6, "formula": "=6"},
            "J1": {"value": 1.5, "formula": "=H3/(H1-H2)"},
        },
        "premium_values_B9_CD115": [[None] * 81 for _ in range(107)],
        "premium_formulas_B9_CD115": [[""] * 81 for _ in range(107)],
    }
    baseline_dir = path.parent / "baseline"
    baseline_dir.mkdir()
    baseline_path = baseline_dir / "excel_oracle.json"
    baseline_path.write_text(json.dumps(baseline), encoding="utf-8")
    return baseline_path


def test_lazy_branches_lookup_modes_arrays_and_source_errors(tmp_path: Path) -> None:
    source = _formula_workbook(tmp_path / "formula.xlsx")
    evaluator = FormulaEvaluator(source)
    try:
        assert evaluator.evaluate_formula("=IF(FALSE,1/0,7)", "Main", "test") == 7
        assert evaluator.evaluate_formula("=IFERROR(1/0,3)", "Main", "test") == 3
        assert evaluator.evaluate_formula("=IFNA(#N/A,4)", "Main", "test") == 4
        assert evaluator.evaluate_formula("=VLOOKUP(1,A10:B14,2,FALSE)", "Main", "test") == 10
        assert evaluator.evaluate_formula("=VLOOKUP(1,A10:B14,2,TRUE)", "Main", "test") == 20
        assert evaluator.evaluate_formula("=VLOOKUP(2,A10:B14,2,TRUE)", "Main", "test") == 20
        assert evaluator.evaluate_formula("=VLOOKUP(3,A10:B14,2,TRUE)", "Main", "test") == 0
        assert evaluator.evaluate_formula("=VLOOKUP(0,A10:B14,2,TRUE)", "Main", "test") == ExcelError("#N/A")
        assert evaluator.evaluate_formula("=VLOOKUP(9,A10:B14,2,FALSE)", "Main", "test") == ExcelError("#N/A")
        assert evaluator.evaluate_formula("=MATCH(1,A11:A12,0)", "Main", "test") == 1
        assert evaluator.evaluate_formula("=SUMPRODUCT((A11:A14>1)*(B11:B14))", "Main", "test") == 40
        assert evaluator.evaluate_formula("=SUM(A11:OFFSET(A11,2,0))", "Main", "test") == 5
        assert evaluator.evaluate_formula('=INDIRECT("B11")', "Main", "test") == 10
        assert evaluator.evaluate_cell("Main", 20, 8, dependency=False) == 6
        assert evaluator.evaluate_cell("Main", 20, 7, dependency=False) == 5
        assert any(edge["consumer"] == "Main!H20" and edge["prerequisite"] == "Main!G20"
                   and edge["relationship"] == "array_formula_anchor" for edge in evaluator.edges.values())
        assert evaluator.evaluate_cell("Main", 30, 1, dependency=False) is not None
    except CalculationBlocked as exc:
        assert "active formula cycle" in str(exc)
    else:
        raise AssertionError("a direct active self-cycle must block")
    finally:
        evaluator.close()

    blocked = FormulaEvaluator(source)
    try:
        try:
            blocked.evaluate_formula("=IFERROR(UNSUPPORTED(),3)", "Main", "test")
        except CalculationBlocked as exc:
            assert "unsupported active function" in str(exc)
        else:
            raise AssertionError("IFERROR must not catch an evaluator capability blocker")
    finally:
        blocked.close()

    external = FormulaEvaluator(source)
    try:
        assert external.evaluate_formula("=IF(FALSE,'[External.xlsx]Sheet1'!A1,7)", "Main", "test") == 7
        for formula in ("=IF(TRUE,'[External.xlsx]Sheet1'!A1,7)",
                        "=IFERROR('[External.xlsx]Sheet1'!A1,3)"):
            try:
                external.evaluate_formula(formula, "Main", "test")
            except CalculationBlocked as exc:
                assert "external reference syntax" in str(exc)
            else:
                raise AssertionError(f"an active external dependency must block: {formula}")
    finally:
        external.close()


def test_external_cut_override_stops_formula_traversal_and_keeps_edge(tmp_path: Path) -> None:
    source = _formula_workbook(tmp_path / "cut.xlsx")
    from openpyxl import load_workbook
    workbook = load_workbook(source, data_only=False)
    workbook["Main"]["E1"] = "=E2"
    workbook["Main"]["E2"] = "=E2+1"
    workbook["Main"]["F1"] = "=E1+2"
    workbook["Main"]["F2"] = "=SUM(E1:E1)"
    workbook.save(source)
    workbook.close()
    formula = "=E2"
    formula_hash = hashlib.sha256(formula.encode("utf-8")).hexdigest()
    evaluator = FormulaEvaluator(source, external_overrides={
        "Main!E1": {"boundary_variable_id": "external.fixture", "value": 11,
                    "source_formula": formula, "source_formula_sha256": formula_hash,
                    "capture_artifact_sha256": "a" * 64},
    })
    try:
        assert evaluator.evaluate_cell("Main", 1, 6, dependency=False) == 13
        assert "Main!E2" not in evaluator.cells
        assert evaluator.cells["Main!E1"]["role"] == "external_boundary_input"
        assert evaluator.cells["Main!E1"]["formula_sha256"] == formula_hash
        assert any(edge["consumer"] == "Main!F1" and edge["prerequisite"] == "Main!E1"
                   for edge in evaluator.edges.values())
        evaluator.workbook["Main"]["E1"] = "=E2+1"
        with pytest.raises(CalculationBlocked, match="external boundary source formula changed: Main!E1"):
            evaluator.evaluate_cell("Main", 2, 6)
    finally:
        evaluator.close()


def test_reused_formula_tree_keeps_sheet_scope_active_ranges_and_edits(tmp_path: Path) -> None:
    workbook = Workbook()
    main = workbook.active
    main.title = "Main"
    other = workbook.create_sheet("Other")
    inputs = workbook.create_sheet("Input's")
    inputs["A1"], inputs["A3"] = 2, 5
    formula = "=IF(A1,SUM('iNPUT''s'!A1:A3),B1)"
    main["A1"], main["B1"] = True, 4
    main["C1"], main["C2"], main["C3"] = formula, formula, formula
    other["A1"], other["B1"], other["C1"] = False, 11, formula
    source = tmp_path / "scope.xlsx"
    workbook.save(source)
    workbook.close()

    with closing(FormulaEvaluator(source, track_branch_sites=True)) as evaluator:
        assert [evaluator.evaluate_cell("mAIN", row, 3) for row in (1, 2)] == [7, 7]
        assert evaluator.evaluate_cell("Other", 1, 3) == 11
        assert list(evaluator.edges) == [
            ("Main!C1", "Main!A1"), ("Main!C1", "Input's!A1:A3"),
            ("Main!C2", "Main!A1"), ("Main!C2", "Input's!A1:A3"),
            ("Other!C1", "Other!A1"), ("Other!C1", "Other!B1"),
        ]
        assert evaluator.edges["Main!C2", "Input's!A1:A3"]["relationship"] == "range_read"
        assert "Main!B1" not in evaluator.cells
        assert evaluator.cells["Input's!A2"]["value"] is None

        evaluator.workbook["Main"]["A1"] = False
        evaluator.cache.clear()
        assert evaluator.evaluate_cell("Main", 3, 3) == 4
        assert ("Main!C3", "Input's!A1:A3") not in evaluator.edges

        evaluator.workbook["Main"]["C1"] = "=B1+1"
        evaluator.cache.clear()
        assert evaluator.evaluate_cell("Main", 1, 3) == 5
        assert [(branch["formula_cell"], branch["site"], branch["selected_argument"])
                for branch in evaluator.branches] == [
            ("Main!C1", "1:if", 1), ("Main!C2", "1:if", 1),
            ("Other!C1", "1:if", 2), ("Main!C3", "1:if", 2),
        ]

        evaluator.workbook["Main"]["C1"] = formula
        evaluator.workbook["Main"]["B1"] = 28
        evaluator.workbook.save(source)

    with closing(FormulaEvaluator(source, track_branch_sites=True)) as reopened:
        assert reopened.evaluate_cell("Main", 1, 3) == 28
        assert not any("Input's!" in edge["prerequisite"] for edge in reopened.edges.values())


def test_external_cut_override_rejects_array_overlap_and_stale_formula(tmp_path: Path) -> None:
    source = _formula_workbook(tmp_path / "cut-array.xlsx")
    formula = "=TRANSPOSE(E20:E21)"
    formula_hash = hashlib.sha256(formula.encode("utf-8")).hexdigest()
    evaluator = FormulaEvaluator(source, external_overrides={
        "Main!H20": {"boundary_variable_id": "external.fixture", "value": 1,
                     "source_formula": formula, "source_formula_sha256": formula_hash,
                     "capture_artifact_sha256": "b" * 64},
    })
    try:
        try:
            evaluator.evaluate_cell("Main", 20, 8, dependency=False)
        except CalculationBlocked as exc:
            assert "overlaps a source array formula" in str(exc)
        else:
            raise AssertionError("an external cut must not split a source array formula")
    finally:
        evaluator.close()

    evaluator = FormulaEvaluator(source, external_overrides={
        "Main!D1": {"boundary_variable_id": "external.fixture", "value": 1,
                    "source_formula": "=1", "source_formula_sha256": hashlib.sha256(b"=1").hexdigest(),
                    "capture_artifact_sha256": "c" * 64},
    })
    try:
        try:
            evaluator.evaluate_cell("Main", 1, 4, dependency=False)
        except CalculationBlocked as exc:
            assert "source formula changed" in str(exc)
        else:
            raise AssertionError("a cut override must verify current formula text")
    finally:
        evaluator.close()


def test_transpose_materializes_only_blank_references_as_zero(tmp_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet["A2"] = '=""'
    sheet["A3"] = "=1/0"
    sheet["B1"] = ArrayFormula(ref="B1:D1", text="=TRANSPOSE(A1:A3)")
    source = tmp_path / "transpose.xlsx"
    workbook.save(source)
    workbook.close()
    evaluator = FormulaEvaluator(source)
    try:
        assert [evaluator.evaluate_cell("Main", 1, column) for column in (2, 3, 4)] == [
            0, "", ExcelError("#DIV/0!"),
        ]
        assert evaluator.cells["Main!A1"]["value"] is None
    finally:
        evaluator.close()


def test_formula_signature_normalizes_only_the_ifna_function_alias() -> None:
    signature = calculation._formula_signature
    assert signature('=_xlfn.IFNA(A1,"_xlfn.IFNA(")') == signature('=IFNA(A1,"_xlfn.IFNA(")')
    assert signature("=ifna(B1,0)") == signature("=_xlfn.IFNA(B1,0)")
    assert signature('=_xlfn.IFNA(A1,"_xlfn.IFNA(")') != signature('=IFNA(A1,"IFNA(")')
    assert signature("=IFNA(A1,1)") != signature("=IFNA(A2,1)")
    assert signature("=_xlfn.SUM(A1)") != signature("=SUM(A1)")
    assert signature("=SUM(_xlfn.IFNA)") != signature("=SUM(IFNA)")


def test_ifna_checks_the_error_in_a_scalar_reference(tmp_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Main"
    sheet["A1"], sheet["A2"] = "#N/A", "#DIV/0!"
    sheet["B1"], sheet["B2"] = "=_xlfn.IFNA(A1,4)", "=_xlfn.IFNA(A2,4)"
    source = tmp_path / "ifna.xlsx"
    workbook.save(source)
    workbook.close()
    evaluator = FormulaEvaluator(source)
    try:
        assert evaluator.evaluate_cell("Main", 1, 2) == 4
        assert evaluator.evaluate_cell("Main", 2, 2) == ExcelError("#DIV/0!")
        assert [record["selected_argument"] for record in evaluator.branches] == [2, 1]
    finally:
        evaluator.close()


def test_gp_baseline_binding_reconciliation_and_cli_artifacts(tmp_path: Path) -> None:
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    source = _formula_workbook(source_dir / "workbook.xlsx")
    baseline = _baseline_for(source)
    out = tmp_path / "runtime"

    result = calculation.calculate_gp(source, baseline, out)
    assert result["status"] == "pass"
    assert result["computed"] == {"AnnuityDue": 5, "PVLoading": 1, "PVFB": 6, "GP": 1.5}
    assert result["reconciliation"]["compared_premium_formulas"] == 0
    for artifact in ("gp_result.json", "gp_result.md", "active_trace.json", "active_trace.md"):
        assert (out / artifact).is_file()
    saved = json.loads((out / "gp_result.json").read_text(encoding="utf-8"))
    assert saved["status"] == "pass"
    assert "formula caches are never loaded" in saved["formula_cache_policy"]
    trace = json.loads((out / "active_trace.json").read_text(encoding="utf-8"))
    completion = trace["completion_order"]
    assert max(completion.index(f"Premium!{cell}") for cell in ("H1", "H2", "H3")) < completion.index("Premium!J1")
    assert any(edge["consumer"] == "Premium!J1" and edge["prerequisite"] == "Premium!H1"
               for edge in trace["edges"])
    assert all(item["consumer"].startswith("Premium!") or item["consumer"].startswith("Main!")
               for item in trace["edges"])

    removed_gp_command = CliRunner().invoke(app, ["step3", "gp", "--workbook", str(source), "--baseline", str(baseline),
                                                  "--out", str(tmp_path / "cli-runtime")])
    removed_oracle_command = CliRunner().invoke(app, ["step3", "oracle", "--workbook", str(source), "--out", str(tmp_path / "oracle")])
    assert removed_gp_command.exit_code != 0
    assert removed_oracle_command.exit_code != 0
    assert CliRunner().invoke(app, ["step4", "tools"]).exit_code == 0
    assert CliRunner().invoke(app, ["step5", "tools"]).exit_code == 0


def test_stale_baseline_does_not_overwrite_existing_result(tmp_path: Path) -> None:
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    source = _formula_workbook(source_dir / "workbook.xlsx")
    baseline = _baseline_for(source)
    baseline_data = json.loads(baseline.read_text(encoding="utf-8"))
    baseline_data["source_sha256"] = "0" * 64
    baseline.write_text(json.dumps(baseline_data), encoding="utf-8")
    out = tmp_path / "runtime"
    out.mkdir()
    prior = out / "gp_result.json"
    prior.write_text('{"status":"previous"}', encoding="utf-8")

    result = calculation.calculate_gp(source, baseline, out)
    assert result["status"] == "blocked"
    assert "source hash" in result["reason"]
    assert prior.read_text(encoding="utf-8") == '{"status":"previous"}'


def test_unsuccessful_or_incomplete_oracle_baselines_do_not_overwrite_result(tmp_path: Path) -> None:
    cases = [
        ("blocked", lambda data: data.update(status="blocked"), "successful"),
        ("missing-copy-hash", lambda data: data.pop("source_copy_sha256"), "source-copy hash"),
        ("incomplete-inputs", lambda data: data["primary_inputs"].pop("O26"), "all seven saved primary inputs"),
        ("input-without-value", lambda data: data["primary_inputs"].update(O26={}),
         "all seven saved primary inputs"),
    ]
    for index, (case, mutate, expected_reason) in enumerate(cases):
        source_dir = tmp_path / f"source-{index}"
        source_dir.mkdir()
        source = _formula_workbook(source_dir / "workbook.xlsx")
        baseline = _baseline_for(source)
        baseline_data = json.loads(baseline.read_text(encoding="utf-8"))
        mutate(baseline_data)
        baseline.write_text(json.dumps(baseline_data), encoding="utf-8")
        out = tmp_path / f"runtime-{case}"
        out.mkdir()
        prior = out / "gp_result.json"
        prior.write_text('{"status":"previous"}', encoding="utf-8")

        result = calculation.calculate_gp(source, baseline, out)

        assert result["status"] == "blocked", case
        assert expected_reason in result["reason"], case
        assert prior.read_text(encoding="utf-8") == '{"status":"previous"}', case


def test_native_range_error_codes_are_compared_as_excel_errors() -> None:
    values = [[None] * 81 for _ in range(107)]
    formulas = [[""] * 81 for _ in range(107)]
    errors = [[None] * 81 for _ in range(107)]
    errors[0][0] = "#N/A"
    baseline = {
        "premium_values_B9_CD115": values,
        "premium_formulas_B9_CD115": formulas,
        "ranges": {
            "Premium!B9:CD115": {"values": values, "formulas": formulas, "excel_errors": errors}
        },
    }
    actual_values, actual_formulas = calculation._baseline_matrices(baseline)
    assert actual_values[0][0] == {"excel_error": "#N/A"}
    assert actual_formulas == formulas


def test_oracle_requires_a_bounded_request_and_packaged_script(tmp_path: Path) -> None:
    from importlib.resources import files

    script = files("excel_to_act.steps.step5").joinpath("native_excel_oracle.ps1")
    assert script.is_file()
    result = calculation.capture_excel_oracle(Path(__file__), tmp_path / "oracle", targets=[], ranges=[])
    assert result["status"] == "blocked"
    assert "at least one" in result["reason"]


@pytest.mark.skipif(os.name != "nt" or not shutil.which("powershell.exe"),
                    reason="requires Windows Excel automation")
def test_native_oracle_writes_mixed_literal_types(tmp_path: Path) -> None:
    source = tmp_path / "mixed.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Inputs"
    sheet["A1"], sheet["A2"], sheet["A3"] = 0, "A", 0.125
    sheet["A4"], sheet["A5"] = "filled", False
    sheet["B1"] = "=A1+A3"
    workbook.defined_names.add(DefinedName("Answer", attr_text="Inputs!$B$1"))
    workbook.save(source)
    workbook.close()

    result = calculation.capture_excel_oracle(
        source, tmp_path.parent / f"{tmp_path.name}-oracle", targets=["Answer"],
        ranges=["Inputs!A1:A5"], input_overrides=[
            {"address": "Inputs!A1", "value": 2},
            {"address": "Inputs!A2", "value": "B"},
            {"address": "Inputs!A3", "value": 0.123456},
            {"address": "Inputs!A4", "value": None},
            {"address": "Inputs!A5", "value": True},
        ], input_sha256="a" * 64, scenario_id="mixed-literals")
    assert result["status"] == "pass", result
    captured = json.loads(Path(result["artifacts"][0]).read_text(encoding="utf-8"))
    assert [captured["applied_inputs"][f"Inputs!A{row}"]["value"]
            for row in range(1, 6)] == [2, "B", 0.123456, None, True]
    assert captured["named_targets"]["Answer"]["value"] == pytest.approx(2.123456)


@pytest.mark.skipif(os.name != "nt" or not shutil.which("powershell.exe"),
                    reason="requires Windows Excel automation")
def test_native_rate_blocks_preserve_gaps_formulas_and_errors(tmp_path: Path) -> None:
    source = tmp_path / "blocks.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Rates"
    sheet["A1"], sheet["A2"], sheet["A3"], sheet["A4"] = "=1", "=2", "=A1+A2", "=4"
    sheet["B1"], sheet["B2"] = "=1/0", "label"
    workbook.save(source)
    workbook.close()
    replacements = [{"address": f"Rates!A{n}", "source_formula": f"={n}", "value": n / 7}
                    for n in (1, 2, 4)]
    result = calculation.capture_excel_oracle(
        source, tmp_path.parent / f"{tmp_path.name}-oracle", targets=[],
        ranges=["Rates!A1:B4", "Rates!A3"], rate_overrides=replacements)
    assert result["status"] == "pass", result
    data = json.loads(Path(result["artifacts"][0]).read_text(encoding="utf-8"))
    block = data["ranges"]["Rates!A1:B4"]
    assert [block["values"][i][0] for i in (0, 1, 3)] == [1 / 7, 2 / 7, 4 / 7]
    assert block["formulas"][2][0] == "=A1+A2"
    assert data["ranges"]["Rates!A3"]["values"][0][0] == pytest.approx(3 / 7)
    assert block["excel_errors"][0][1] == "#DIV/0!"
    assert block["values"][1][1] == "label"
    assert block["values"][3][1] is None


def test_native_oracle_resolves_requested_sheet_names_case_insensitively(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active.title = "AMR_Table"
    workbook.create_sheet("Premium")
    workbook.create_sheet("Qtable")
    workbook.create_sheet("输入参数")
    for name, reference in {
        "RowVector": "'AMR_Table'!$A$1:$B$1",
        "ColumnVector": "'AMR_Table'!$D$1:$D$2",
        "SingletonVector": "'AMR_Table'!$F$1",
        "Matrix": "'AMR_Table'!$A$4:$B$5",
        "RowTable": "'AMR_Table'!$D$4:$E$4",
        "ColumnTable": "'AMR_Table'!$G$4:$G$5",
    }.items():
        workbook.defined_names.add(DefinedName(name, attr_text=reference))
    workbook.save(source)
    workbook.close()

    calls = []
    requests = []
    target_shapes = {
        "RowVector": [2], "ColumnVector": [2], "SingletonVector": [1],
        "Matrix": [2, 2], "RowTable": [1, 2], "ColumnTable": [2, 1],
    }

    def fake_run(args, **_kwargs):
        calls.append(args)
        request_path = Path(args[args.index("-RequestPath") + 1])
        output_path = Path(args[args.index("-OutputPath") + 1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        requests.append(request)
        ranges = {}
        for record in request["ranges"]:
            start, *end = record["address"].split(":")
            from openpyxl.utils.cell import range_boundaries

            min_col, min_row, max_col, max_row = range_boundaries(
                start if not end else f"{start}:{end[0]}"
            )
            shape = [[None for _ in range(max_col - min_col + 1)]
                     for _ in range(max_row - min_row + 1)]
            ranges[record["qualified_address"]] = {
                "values": shape,
                "formulas": [["" for _ in row] for row in shape],
                "excel_errors": [[None for _ in row] for row in shape],
            }
        output_path.write_text(json.dumps({
            "engine": "Microsoft Excel",
            "engine_settings": {"version": "16.0", "xlm_preflight": "clear", "automation_security": 3,
                                "events_enabled": False},
            "full_rebuild_seconds": 0.1,
            "named_targets": {},
            "after_full_rebuild": {},
            "ranges": ranges,
        }), encoding="utf-8")
        return SimpleNamespace(returncode=0, stderr="", stdout="")

    # Replace this module's platform probe without mutating the shared ``os``
    # module used by pathlib and pytest on non-Windows hosts.
    monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(calculation.shutil, "which", lambda _name: "powershell.exe")
    monkeypatch.setattr(calculation.subprocess, "run", fake_run)
    oracle_dir = tmp_path.parent / f"{tmp_path.name}-oracle"
    result = calculation.capture_excel_oracle(
        source, oracle_dir,
        ranges=["amr_table!A1:B2", "premium!C3", "qtable!D5:D6"],
        targets=list(target_shapes), target_shapes=target_shapes,
        primary_input_addresses=["'amr_table'!$a$3", "QTABLE!d6", "'输入参数'!$B$2"],
    )

    assert result["status"] == "pass", result
    saved = json.loads(Path(result["artifacts"][0]).read_text(encoding="utf-8"))
    assert "macros_executed" not in saved and "macros_executed" not in result
    assert saved["requested_ranges"] == ["AMR_Table!A1:B2", "Premium!C3", "Qtable!D5:D6"]
    assert set(saved["ranges"]) == set(saved["requested_ranges"])
    assert requests[0]["target_shapes"] == target_shapes
    assert requests[0]["primary_input_addresses"] == [
        {"sheet": "AMR_Table", "address": "A3", "key": "AMR_Table!A3"},
        {"sheet": "Qtable", "address": "D6", "key": "Qtable!D6"},
        {"sheet": "输入参数", "address": "B2", "key": "输入参数!B2"},
    ]
    assert len(calls) == 1
    missing_sheet = calculation.capture_excel_oracle(
        source, tmp_path.parent / f"{tmp_path.name}-missing-sheet", targets=[], ranges=["not_a_sheet!A1"],
    )
    assert missing_sheet["status"] == "blocked"
    assert missing_sheet["reason"] == "worksheet does not exist: not_a_sheet"
    assert len(calls) == 1


def test_native_oracle_rate_replacement_requires_source_formula_and_literal_readback(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active.title = "Rates"
    workbook.active["A1"] = "=1/10"
    workbook.save(source)
    workbook.close()
    monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(calculation.shutil, "which", lambda _name: "powershell.exe")
    requests = []
    rate = 1.267605296480565e-05
    wire_value = {"binary64": "3eea95677421a7a0"}
    readback = {"original_formula": "=1/10", "value": wire_value, "has_formula": False, "excel_error": None}

    def fake_run(args, **_kwargs):
        request = json.loads(Path(args[args.index("-RequestPath") + 1]).read_bytes())
        requests.append(request)
        Path(args[args.index("-OutputPath") + 1]).write_text(json.dumps({
            "engine": "Microsoft Excel",
            "engine_settings": {"version": "16", "xlm_preflight": "clear", "automation_security": 3,
                                "events_enabled": False},
            "full_rebuild_seconds": 0.1, "calculation_state": 0,
            "rate_overrides": request["rate_overrides"],
            "rate_readback": {"Rates!A1": readback},
            "ranges": {"Rates!A1": {"values": [[readback["value"]]], "formulas": [["0.00001267605296480565"]],
                                    "excel_errors": [[None]]}},
        }), encoding="utf-8")
        return SimpleNamespace(returncode=0, stderr="", stdout="")

    monkeypatch.setattr(calculation.subprocess, "run", fake_run)
    override = {"address": "rates!A1", "value": rate, "source_formula": "=1/10"}

    def capture(suffix, item):
        return calculation.capture_excel_oracle(
            source, tmp_path.parent / f"{tmp_path.name}-{suffix}",
            targets=[], ranges=["Rates!A1"], rate_overrides=[item])

    passed = capture("passed", override)
    assert passed["status"] == "pass"
    assert requests[0]["input_overrides"] == []
    assert requests[0]["rate_overrides"] == [{"address": "A1", "sheet": "Rates", "qualified_address": "Rates!A1",
                                            "value": wire_value, "source_formula": "=1/10"}]
    artifact = json.loads(Path(passed["artifacts"][0]).read_bytes())
    assert artifact["rate_overrides"][0]["value"] == rate
    assert artifact["rate_readback"]["Rates!A1"]["value"] == rate
    assert artifact["ranges"]["Rates!A1"]["values"] == [[rate]]
    readback["has_formula"] = True
    stale = capture("unreplaced", override)
    assert stale["status"] == "blocked" and "readback mismatch" in stale["reason"]
    readback.update(has_formula=False, original_formula="=1/20")
    wrong_original = capture("wrong-original", override)
    assert wrong_original["status"] == "blocked" and "readback mismatch" in wrong_original["reason"]
    readback.update(original_formula="=1/10", value={"binary64": "3eea95677421a7a1"})
    wrong_value = capture("wrong-value", override)
    assert wrong_value["status"] == "blocked" and "readback mismatch" in wrong_value["reason"]
    stale = capture("stale", {**override, "source_formula": "=1/3"})
    assert stale["status"] == "blocked" and "original workbook" in stale["reason"]
    assert len(requests) == 4


def test_varied_native_oracle_rejects_formula_and_readback_mismatch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = tmp_path / "source.xlsx"
    workbook = Workbook()
    workbook.active.title = "Inputs"
    workbook.active["A1"] = 5
    workbook.active["B1"] = "=A1*2"
    workbook.save(source)
    workbook.close()
    monkeypatch.setattr(calculation, "os", SimpleNamespace(name="nt"))
    monkeypatch.setattr(calculation.shutil, "which", lambda _name: "powershell.exe")
    requested = []
    readback = {"value": 6}

    def fake_run(args, **_kwargs):
        request = json.loads(Path(args[args.index("-RequestPath") + 1]).read_text(encoding="utf-8"))
        requested.append(request)
        Path(args[args.index("-OutputPath") + 1]).write_text(json.dumps({
            "engine": "Microsoft Excel",
            "engine_settings": {"version": "16", "xlm_preflight": "clear", "automation_security": 3,
                                "events_enabled": False},
            "full_rebuild_seconds": 0.1, "calculation_state": 0,
            "named_targets": {}, "after_full_rebuild": {},
            "ranges": {"Inputs!B1": {"values": [[10]], "formulas": [["=A1*2"]],
                                      "excel_errors": [[None]]}},
            "applied_inputs": {"Inputs!A1": readback},
        }), encoding="utf-8")
        return SimpleNamespace(returncode=0, stderr="", stdout="")

    monkeypatch.setattr(calculation.subprocess, "run", fake_run)
    blocked = calculation.capture_excel_oracle(source, tmp_path.parent / f"{tmp_path.name}-bad",
        targets=[], ranges=["Inputs!B1"], input_overrides=[{"address": "Inputs!A1", "value": 7}],
        input_sha256="a" * 64, scenario_id="case-a")
    assert blocked["status"] == "blocked" and "readback mismatch" in blocked["reason"]
    assert requested[0]["input_overrides"][0]["qualified_address"] == "Inputs!A1"
    assert requested[0]["primary_input_addresses"] == []
    readback["value"] = 7
    accepted = calculation.capture_excel_oracle(source, tmp_path.parent / f"{tmp_path.name}-good",
        targets=[], ranges=["Inputs!B1"], input_overrides=[{"address": "Inputs!A1", "value": 7}],
        input_sha256="a" * 64, scenario_id="case-a")
    assert accepted["status"] == "pass"
    readback["formula"] = "=7"
    converted = calculation.capture_excel_oracle(source, tmp_path.parent / f"{tmp_path.name}-converted",
        targets=[], ranges=["Inputs!B1"], input_overrides=[{"address": "Inputs!A1", "value": 7}],
        input_sha256="a" * 64, scenario_id="case-a")
    assert converted["status"] == "blocked" and "readback mismatch" in converted["reason"]
    readback.pop("formula")
    formula = calculation.capture_excel_oracle(source, tmp_path.parent / f"{tmp_path.name}-formula",
        targets=[], ranges=["Inputs!B1"], input_overrides=[{"address": "Inputs!B1", "value": 7}],
        input_sha256="a" * 64, scenario_id="case-a")
    assert formula["status"] == "blocked" and "formula cell" in formula["reason"]


def test_power_program_keeps_excel_order_and_explicit_groups(tmp_path):
    from excel_to_act.schemas.step3_ontology import Formula
    from excel_to_act.steps.step3.operators import formula_program, lower_program

    source = tmp_path / "powers.xlsx"
    book = Workbook()
    ws = book.active
    ws.title = "Model"
    ws["D7"] = 2
    formulas = (
        ("=D7^2^3", 64),
        ("=(D7^2)^3", 64),
        ("=D7^(2^3)", 256),
        ("=-D7^2", 4),
        ("=-(D7^2)", -4),
        ("=-D7%^2", 0.0004),
        ("=IF(D7=2,7,(D7-2)^0)", 7),
        ("=IF(D7=2,7,(D7-2)^-1)", 7),
        ("=(D7-2)^0", ExcelError("#NUM!")),
        ("=(D7-2)^-1", ExcelError("#DIV/0!")),
        ("=(D7-3)^0.5", ExcelError("#NUM!")),
        ("=#N/A+#VALUE!", ExcelError("#N/A")),
        ("=#VALUE!+#N/A", ExcelError("#VALUE!")),
        ('="bad"+#N/A', ExcelError("#VALUE!")),
    )
    for row, (formula, _) in enumerate(formulas, 1):
        ws[f"H{row}"] = formula
    book.save(source)
    book.close()

    programs = [formula_program(formula, "Model!H1", projection=False) for formula, _ in formulas[:6]]
    ungrouped, left, right, *_ = [lower_program(Formula(
        family_id="powers", origin="Model!H1", fill="Model!H1", expression=formula, program=program,
    ).program, 1) for program, (formula, _) in zip(programs, formulas)]
    assert ungrouped == left
    assert ungrouped[2][:2] == ("binary", "^")
    assert right[3][:2] == ("binary", "^")
    assert programs[5]["args"][0]["op"] == "percent"
    assert programs[5]["args"][0]["args"][0]["op"] == "negative"
    with closing(FormulaEvaluator(source)) as evaluator:
        for row, (_, expected) in enumerate(formulas, 1):
            value = evaluator.evaluate_cell("Model", row, 8)
            assert value == (pytest.approx(expected) if type(expected) is float else expected)


@pytest.mark.parametrize("formula, saved, same", [
    ("=(D7-2)^0", 1.0, False),
    ("=(D7-2)^-1", {"excel_error": "#NUM!"}, False),
    ("=(D7-2)^2", 0.0, True),
    ("=(D7^2)^3", 64.0, True),
    ("=D7^(2^3)", 256.0, True),
])
def test_exact_v1_replay_exposes_changed_power_results(tmp_path, formula, saved, same):
    from excel_to_act.steps.step3.exact_cases import trace_calculation_version
    from excel_to_act.steps.step4.discovery import _match_saved_closure

    path = tmp_path / "legacy-exact.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["D7"], sheet["E7"] = 2, formula
    book.save(path)
    book.close()
    with closing(FormulaEvaluator(path, legacy_calculation=True)) as evaluator:
        evaluator.evaluate_cell("Sheet", 7, 5, dependency=False)
        fresh = {"cells": list(evaluator.cells.values()), "edges": list(evaluator.edges.values()),
                 "names": [], "lookups": [], "branches": [], "dynamic_ranges": []}
    sealed = {"calculation_version": 1, **fresh,
              "cells": [{**item, "value": saved} if item["address"] == "Sheet!E7" else item for item in fresh["cells"]]}
    assert trace_calculation_version(sealed) == 1
    targets = [{"selector": "Sheet!E7", "start_cells": ["Sheet!E7"]}]
    if same:
        _match_saved_closure(fresh, sealed, targets)
    else:
        with pytest.raises(ValueError, match="closure"):
            _match_saved_closure(fresh, sealed, targets)


def test_source_bounds_comparison_of_unparenthesized_power_values(tmp_path):
    path = tmp_path / "power-conditions.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Rates"
    sheet["D7"] = 3
    formulas = {
        "E7": "=(D7/10)^0.5^2",
        "F7": "=E7/1",
        "G7": "=0.3<=F7",
        "H7": "=IF(G7,7,1/(D7-3))",
        "I7": "=IF(F7,7,1/(D7-3))",
        "J7": "=IF(D7=3,(D7/10)^0.5^2,1/(D7-3))",
        "K7": "=IF(((D7/10)^0.5)^2>=0.2,7,0)",
        "L7": "=IF((D7/10)^(0.5^2)>=0.3,7,0)",
        "M7": "=IF((D7/10)^2^3<=0.000729,7,1/(D7-3))",
    }
    for address, formula in formulas.items():
        sheet[address] = formula
    book.save(path)
    book.close()

    with closing(FormulaEvaluator(path)) as evaluator:
        for col, address in ((7, "G7"), (8, "G7"), (9, "I7"), (13, "M7")):
            with pytest.raises(CalculationBlocked, match=rf"Rates!{address}.*unparenthesized power chain"):
                evaluator.evaluate_cell("Rates", 7, col)
        assert evaluator.evaluate_cell("Rates", 7, 5) == pytest.approx(0.3)
        assert evaluator.evaluate_cell("Rates", 7, 10) == pytest.approx(0.3)
        assert evaluator.evaluate_cell("Rates", 7, 11) == 7
        assert evaluator.evaluate_cell("Rates", 7, 12) == 7


def test_source_checks_resolved_power_decision_inputs(tmp_path):
    path = tmp_path / "resolved-power.xlsx"
    book = Workbook()
    source = book.active
    source.title = "Source"
    source["C12"], source["E11"], source["F12"] = 3, 0.4, 20
    source["E12"] = "=(C12/10)^0.5^2"
    sheet = book.create_sheet("Projection")
    for row, formula in enumerate((
        "=OFFSET(Source!E11,1,0)",
        "=IF(OFFSET(Source!E11,1,0)>=0.3,7,1/(Source!C12-3))",
        '=IF(INDIRECT("Source!E12")>=0.3,7,1/(Source!C12-3))',
        "=IF(K16>=0.3,7,1/(Source!C12-3))",
        '=SUMIF(Source!E12,">=0.3",Source!F12)',
        '=SUMIF(OFFSET(Source!E11,1,0),">=0.3",Source!F12)',
        "=IF(OFFSET(Source!E11,0,0)>=0.3,7,1/(Source!C12-3))",
        '=IF(INDIRECT("Source!E11")>=0.3,7,1/(Source!C12-3))',
        "=IF(Source!C12=3,7,IF(OFFSET(Source!E11,1,0)>=0.3,1,0))",
        '=SUMIF(Source!E11,">=0.3",OFFSET(Source!E11,1,0))',
        "=SUM(OFFSET(Source!E11,1,0), Source!F12)",
        '=SUMIF(Source!E11,">=0.3",Source!F12)',
        "=IF(OFFSET(Source!E11,99,-8)>=0.3,7,0)",
        '=IF(OFFSET(Source!E11,0,0)>=0.3,7,INDIRECT("Source!E12"))',
        "=IF(INDEX(Source!E11:E12,1)>=0.3,7,0)",
        "=INDEX(Source!E11:E12,10*Source!E12-1)",
        "=IF(INDEX(Source!E11:E12,2)>=0.3,7,0)",
    ), 16):
        sheet[f"K{row}"] = formula
    book.save(path)
    book.close()

    with closing(FormulaEvaluator(path, track_branch_sites=True)) as evaluator:
        assert evaluator.evaluate_cell("Projection", 16, 11) == pytest.approx(0.3)
        for row in range(17, 22):
            with pytest.raises(CalculationBlocked, match=rf"Projection!K{row}.*unparenthesized power chain"):
                evaluator.evaluate_cell("Projection", row, 11)
        expected = [7, 7, 7, 0.3, 20.3, 20, ExcelError("#REF!"), 7, 7, 0.3]
        for row, value in enumerate(expected, 22):
            actual = evaluator.evaluate_cell("Projection", row, 11)
            assert actual == (value if isinstance(value, ExcelError) else pytest.approx(value))
        with pytest.raises(CalculationBlocked, match=r"Projection!K32.*unparenthesized power chain"):
            evaluator.evaluate_cell("Projection", 32, 11)
