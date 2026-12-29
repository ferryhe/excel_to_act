import json
import os
from pathlib import Path
import shutil
import subprocess

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table
import pytest

from excel_parity_support import read_source, run_standalone, source_programs, standalone_plan
from test_rust_loops import rust_probe

from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import FormulaEvaluator, _json_value
from excel_to_act.steps.step4 import modular_runtime
from excel_to_act.steps.step4.modular_compiler import compile_formula_function
from excel_to_act.steps.step5 import rust_trial


SPECIAL = 'a"b\\c\t\n雪🙂 /* text */ any()'
ERROR = {"excel_error": "#N/A"}


def _workbook(path, flag, number):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet.append(["Left", "Right"])
    for row in [(2, 3), ("7", 9), (True, 6), (None, 10), (4, 2)]:
        sheet.append(row)
    sheet.add_table(Table(displayName="Orders", ref="A1:B6"))
    for address, value in {
        "D1": flag, "D2": number, "D3": SPECIAL, "D4": "#N/A", "D5": "#N/A",
        "D6": "#VALUE!", "E6": "#REF!", "E7": 1, "H1": 1e16, "I1": 1, "H2": -1e16,
        "I2": 1, "J1": 1, "K1": 1, "J2": 1, "K2": 1, "H3": 1e16, "I3": 1,
        "H4": 1, "I4": -1e16, "J3": 1, "K3": 1, "J4": 1, "K4": 1,
        "L1": 1, "M1": "#DIV/0!", "L2": "#REF!", "M2": 1,
        "N1": 1, "O1": 1, "N2": 1, "O2": 1, "H5": 1e200, "H6": 4, "I5": 1e200, "I6": 4,
        "E9": '=""', "H8": "Blank", "I8": "Error", "J8": "Number", "I9": "#DIV/0!", "J9": 7,
        "P1": 2, "R1": "=Q1", "S1": "#REF!", "T1": "=IF(TRUE,Q1,P1)", "Q2": 5,
    }.items():
        sheet[address] = value
    sheet["D4"].data_type = "s"
    sheet.add_table(Table(displayName="SingleRow", ref="H8:J9"))
    book.defined_names.add(DefinedName("BlankRate", attr_text="Model!$Q$1"))
    formulas = {
        "F1": '=D1&" total"', "F2": '=D2/1&" total"', "F3": '=D3&":""雪"""&D8',
        "F4": '=D4&""', "F5": '=D5&""', "F6": '=SUMPRODUCT(Orders[Left],Orders[Right])',
        "F7": '=SUMPRODUCT(A2:B2,E6:E7)', "F8": '=SUMPRODUCT(A2:B2,A2:A3)',
        "F9": '="7"=7', "F10": '="7">7', "F11": '=1=TRUE', "F12": '=D4=D5',
        "F13": '=SUMPRODUCT(D5:D6,E6:E7)', "F14": '=SUMPRODUCT(H1:I2,J1:K2)',
        "F15": '=SUMPRODUCT(A5:D5,B2:B5)', "F16": '=SUMPRODUCT(A5:A5,B2:B2)',
        "F17": '=SUMPRODUCT(H3:I4,J3:K4)', "F18": '=SUMPRODUCT(E6:E7,D5:D6)',
        "F19": '=D3', "F20": '="#N/A"', "F21": '=#N/A',
        "F22": '=0.000001&""', "F23": '=0.0000001&""', "F24": '=1E19&""',
        "F25": '=SUMPRODUCT(D4:D5,E6:E7)', "F26": '=SUMPRODUCT(D4:D5,E6:F6)',
        "F27": '=SUMPRODUCT(L1:M2,N1:O2)', "F28": '=SUMPRODUCT(H5:H6,I5:I6)',
        "F29": '=SUMPRODUCT(D8:D8,E6:E6)', "F30": '=SUMPRODUCT(E6:E6,D8:D8)',
        "F31": '=SUMPRODUCT(D8:D8,D5:D6)', "F32": '=SUMPRODUCT(D5:D6,D8:D8)',
        "F33": '=SUMPRODUCT(E6:E6,D5:D6)', "F34": '=SUMPRODUCT(D5:D6,E6:E6)',
        "F35": '=SUMPRODUCT(E9:E9,B2:B2)', "F36": '=SUMPRODUCT(E9:E9,E6:E6)',
        "F37": '=SUMPRODUCT(SingleRow[Blank],SingleRow[Error])',
        "F38": '=SUMPRODUCT(SingleRow[Error],SingleRow[Blank])',
        "F39": '=SUMPRODUCT(D5:D6,SingleRow[Error])',
        "F40": '=SUMPRODUCT(SingleRow[Blank],SingleRow[Number])',
        "F41": "=SUMPRODUCT(P1:P1,R1:R1)", "F42": "=SUMPRODUCT(R1:R1,S1:S1)",
        "F43": "=SUMPRODUCT(P1:P1,Q1:Q1)", "F44": "=SUMPRODUCT(P1:P1,T1:T1)",
        "F45": '=R1&" total"', "F46": '=Q1&" total"', "F47": '=E9&" total"',
        "F48": "=SUMPRODUCT(R1:R1,Q1:Q2)", "F49": "=SUMPRODUCT(R1:R1,D5:D6)",
        "F50": "=SUMPRODUCT(D5:D6,R1:R1)", "F51": "=SUMPRODUCT(D5:D6,T1:T1)",
        "F52": "=R1", "F53": '=T1&" total"',
    }
    for row, formula in enumerate(("=IFERROR(Q1,7)", "=IFERROR(#N/A,Q1)", "=_xlfn.IFNA(Q1,7)",
                                   "=_xlfn.IFNA(#N/A,Q1)", "=BlankRate"), 2):
        sheet[f"R{row}"] = formula
        target = 54 + 4 * (row - 2)
        formulas.update({f"F{target}": f"=R{row}",
                         f"F{target + 1}": f"=SUMPRODUCT(P1:P1,R{row}:R{row})",
                         f"F{target + 2}": f"=SUMPRODUCT(R{row}:R{row},S1:S1)",
                         f"F{target + 3}": f'=R{row}&" total"'})
    for address, formula in formulas.items():
        sheet[address] = formula
    book.save(path)
    book.close()
    return [f"Model!{address}" for address in formulas]


def _expected(flag, number):
    return {f"Model!F{i}": value for i, value in enumerate([
        f"{str(flag).upper()} total", f"{number:g} total", SPECIAL + ':"雪"', "#N/A", ERROR, 14,
        {"excel_error": "#REF!"}, {"excel_error": "#VALUE!"}, False, True, False, ERROR,
        ERROR, 1, ERROR, {"excel_error": "#VALUE!"}, 0, {"excel_error": "#REF!"}, SPECIAL,
        "#N/A", ERROR, "0.000001", "0.0000001", "10000000000000000000",
        ERROR, ERROR, {"excel_error": "#DIV/0!"}, {"excel_error": "#NUM!"},
        {"excel_error": "#VALUE!"}, {"excel_error": "#REF!"},
        {"excel_error": "#VALUE!"}, {"excel_error": "#VALUE!"},
        {"excel_error": "#REF!"}, {"excel_error": "#REF!"}, 0, {"excel_error": "#REF!"},
        {"excel_error": "#VALUE!"}, {"excel_error": "#DIV/0!"},
        {"excel_error": "#DIV/0!"}, {"excel_error": "#VALUE!"},
        0, {"excel_error": "#REF!"}, {"excel_error": "#VALUE!"}, 0,
        "0 total", " total", " total", {"excel_error": "#VALUE!"}, ERROR, ERROR, ERROR,
        0, "0 total",
        *([0, 0, {"excel_error": "#REF!"}, "0 total"] * 5),
    ], 1)}


@pytest.mark.parametrize(("flag", "number"), [(True, 1.0), (False, 2.25)])
def test_step3_and_generated_concat_and_reference_product(tmp_path, flag, number):
    path = tmp_path / "source.xlsx"
    targets = _workbook(path, flag, number)
    outputs, trace = read_source(path, targets, complete_arrays=True)
    raw = {item["address"]: item["value"] for item in trace["cells"] if item["role"] == "source_value"}
    result = run_standalone(path, standalone_plan(trace, raw), trace, source_programs(trace), raw,
                            targets, "base", tmp_path)
    expected = _expected(flag, number)
    assert {address: _json_value(value) for address, value in outputs.items()} == expected
    assert result["targets"] == expected


def test_capability_report_distinguishes_generic_and_numeric_paths(tmp_path):
    path = tmp_path / "source.xlsx"
    _workbook(path, True, 1.0)
    targets = ["Model!D4", "Model!F1", "Model!F6", "Model!F8"]
    backends = capability_report(path, targets=targets)["backends"]
    assert backends["rust_generic"]["selected_targets"]["supported"] == len(targets)
    assert backends["python_modular"]["selected_targets"]["supported"] == len(targets)
    for name in ("python_selector", "rust_selector", "cuda_hybrid_cpu"):
        assert backends[name]["selected_targets"]["unsupported"] == len(targets)


def test_historical_calculation_preserves_sealed_trace_values(tmp_path):
    path = tmp_path / "source.xlsx"
    _workbook(path, True, 1.0)
    expected_by_version = [
        (True, {"F1": "True total", "F42": {"excel_error": "#REF!"}, "R1": None, "F45": " total"}),
        (False, {"F1": "TRUE total", "F42": {"excel_error": "#REF!"}, "R1": 0, "F45": "0 total"}),
    ]
    for legacy, expected in expected_by_version:
        evaluator = FormulaEvaluator(path, legacy_calculation=legacy)
        try:
            for address, value in expected.items():
                cell = evaluator.workbook["Model"][address]
                evaluator.evaluate_cell("Model", cell.row, cell.column, dependency=False)
                assert evaluator.cells[f"Model!{address}"]["value"] == value
            assert evaluator.cells["Model!Q1"]["value"] is None
        finally:
            evaluator.close()


@pytest.mark.parametrize(("legacy", "reference"), [(True, "D1"), (False, "E1")])
def test_compiler_selects_the_branch_for_its_calculation_version(legacy, reference):
    source = compile_formula_function(
        "calculate", '=IF(A1/1&" total"="10.0 total",D1,E1)', "Model", "Model!C1",
        lambda ref, *_: f"values[{ref.address!r}]", lambda *_: pytest.fail("Unexpected name"),
        legacy_calculation=legacy,
    )
    namespace = {"runtime": modular_runtime}
    exec(compile(source, "formula.py", "exec"), namespace)
    assert namespace["calculate"]({"Model!A1": 10, f"Model!{reference}": 160}) == 160


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1", reason="Requires native Excel")
def test_native_excel_concat_and_reference_product(tmp_path):
    from excel_to_act.steps.step5.scenario_excel import capture_scenarios

    path = tmp_path / "source.xlsx"
    targets = _workbook(path, True, 1.0)
    scenarios = [{"case_id": f"case{i}", "inputs": {"Model!D1": flag, "Model!D2": number},
                  "rates": {}, "targets": dict(zip(targets, targets, strict=True))}
                 for i, (flag, number) in enumerate([(True, 1.0), (False, 2.25)])]
    capture_scenarios(path, scenarios, [], output=tmp_path)
    for scenario in scenarios:
        native = json.loads((tmp_path / f'{scenario["case_id"]}.json').read_bytes())
        assert native["targets"] == _expected(*scenario["inputs"].values())


@pytest.mark.skipif(not (shutil.which("cargo") and shutil.which("rustc")), reason="Requires Rust and Cargo")
def test_standalone_rust_text_and_reference_product(tmp_path):
    for i, (flag, number) in enumerate([(True, 1.0), (False, 2.25)]):
        path = tmp_path / f"case{i}.xlsx"
        project = tmp_path / f"rust{i}"
        targets = _workbook(path, flag, number)
        _, trace = read_source(path, targets, complete_arrays=True)
        rust_probe(trace, source_programs(trace), targets, project)
        path.unlink()
        cargo = ["cargo", "build", "--locked"]
        if i:
            cargo.append("--no-default-features")
        subprocess.run(cargo, cwd=project, check=True, timeout=180)
        binary = project / Path(os.environ.get("CARGO_TARGET_DIR", "target"))
        binary = binary / "debug" / ("excel-to-act-model.exe" if os.name == "nt" else "excel-to-act-model")
        request = project / "requests/0.json"
        output = subprocess.check_output([binary, request], cwd=project, timeout=30).decode("utf-8")
        assert rust_trial._read_result(output, "base", dict.fromkeys(targets))["targets"] == _expected(flag, number)


def test_rust_reconciliation_preserves_text_and_error_identity(tmp_path, monkeypatch):
    case = {"id": "case", "request_sha256": "d"}
    values = {"Text": "#N/A", "Error": ERROR}
    specs = {name: {"target_id": name, "shape": []} for name in values}
    output = {"schema_version": "excel_to_act.rust_result.v1", "case_id": "case", "targets": values}
    read = rust_trial._read_result(json.dumps(output), "case", specs)
    (tmp_path / "python.json").write_bytes(workflow.json_bytes({"targets": values}))
    (tmp_path / "excel.json").write_bytes(workflow.json_bytes({"named_targets": {
        "Text": {"value": "#N/A"}, "Error": {"value": "#N/A", **ERROR},
    }}))
    receipts = {"case": {"validation": {"path": tmp_path / "validation.json"},
                         "model_result": {"path": tmp_path / "python.json"},
                         "native_oracle": {"path": tmp_path / "excel.json"}}}
    monkeypatch.setattr(rust_trial, "verified_receipts", lambda *_: (receipts, {"absolute": 1e-6, "relative": 1e-9}))
    monkeypatch.setattr(rust_trial, "_track", lambda _files, path, *_: path)
    assert rust_trial._compare(tmp_path, {}, {}, {}, None, {}, [case], [read], specs)["status"] == "pass"
    swapped = {**read, "targets": {"Text": ERROR, "Error": "#N/A"}}
    result = rust_trial._compare(tmp_path, {}, {}, {}, None, {}, [case], [swapped], specs)
    assert result["mismatch_count"] == 2
    assert {(row["python_status"], row["excel_status"]) for row in result["cases"][0]["outputs"]} == {("fail", "fail")}
