import json
import os
import shutil
import subprocess

from openpyxl import Workbook
import pytest

from excel_parity_support import read_source, run_standalone, source_programs, standalone_plan
from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps.step3.calculation import CalculationBlocked, _json_value, _Parser
from excel_to_act.steps.step4 import gpu_program, ruby_project, rust_project
from excel_to_act.steps.step4.selector_model import write_selector_model
from tools.research.samples24.project_replay import bound_projection, rust_probe


def error(code):
    return {"excel_error": code}


DIRECT_PRODUCTS = [
    ("A1:A2,B1:B2,C1:C2", 7459),
    ("A1:A1,B1:B1,C1:C1", 30),
    ("A1:B2,B1:C2,C1:D2", 20237),
    ("H1:H4,I1:I4,J1:J4", 42),
    ("I5:I6,H5:H6,J5:J6", error("#DIV/0!")),
    ("A1:A2", 19),
    ("A1:A2,B1:B2,C1:C2,D1:D2", 215651),
    ("N1:N4,O1:O4,O1:O4", 1),
    ("S1:S1,T1:T1,U1:U1", error("#NUM!")),
    ("S1:S1,U1:U1,T1:T1", 1e200),
    ("S1:S1,T1:T1,H2:H2", error("#NUM!")),
    ("H4:H4", error("#VALUE!")),
]
SHAPE_ERRORS = [
    ("A1:B2,C1:C4,D1:D4", error("#VALUE!")),
    ("H5:H6,I5:J5,J5:J6", error("#N/A")),
    ("I5:J5,H5:H6,J5:J6", error("#DIV/0!")),
    ("H5:H6,H4:H4,I5:I5", error("#VALUE!")),
    ("H5:H6,I5:I5,H4:H4", error("#DIV/0!")),
]
PYTHON_PRODUCTS = [("A1:A2+1,B1:B2,C1:C2", 7911)]


def product_workbook(path, products):
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    for row in ([2, 3, 5, 7], [17, 19, 23, 29], [41, 43, 47, 53], [67, 71, 73, 79]):
        sheet.append(row)
    for address, value in {
        "H1": 2, "H2": "7", "H3": True, "H5": "#N/A", "H6": "#REF!",
        "I1": 3, "I2": 4, "I3": 5, "I4": 6, "I5": "#DIV/0!", "I6": "#VALUE!",
        "J1": 7, "J2": 8, "J3": 9, "J4": 10, "J5": 1, "J6": "#NUM!",
        "N1": 1e16, "N2": 1, "N3": -1e16, "N4": 1, "O1": 1, "O2": 1, "O3": 1, "O4": 1,
        "S1": 1e200, "T1": 1e200, "U1": 1e-200,
    }.items():
        sheet[address] = value
    expected = {}
    for row, (arguments, value) in enumerate(products, 1):
        sheet[f"W{row}"] = f"=SUMPRODUCT({arguments})"
        expected[f"Model!W{row}"] = value
    book.save(path)
    book.close()
    return expected


@pytest.mark.parametrize("backend", ["python", "rust", "ruby"])
def test_direct_sumproduct_from_bound_plan(tmp_path, backend):
    tool = {"rust": "cargo", "ruby": "ruby"}.get(backend)
    if tool and not shutil.which(tool):
        pytest.skip(f"Requires {tool}")
    path = tmp_path / "source.xlsx"
    # Ruby rejects shape mismatches before writing. The expression argument requires Python.
    products = DIRECT_PRODUCTS
    if backend in {"python", "rust"}:
        products = products + SHAPE_ERRORS
    if backend == "python":
        products = products + PYTHON_PRODUCTS
    expected = product_workbook(path, products)
    source, trace = read_source(path, expected, complete_arrays=True)
    assert {address: _json_value(value) for address, value in source.items()} == expected
    programs = source_programs(trace)
    if backend == "python":
        raw = {item["address"]: item["value"] for item in trace["cells"] if item["role"] == "source_value"}
        result = run_standalone(path, standalone_plan(trace, raw), trace, programs, raw, expected, "base", tmp_path)
    else:
        project = tmp_path / "generated"
        if backend == "rust":
            rust_probe(trace, programs, expected, project)
            command = ["cargo", "run", "--locked", "--quiet", "--", "requests/0.json"]
        else:
            ruby_project.write_model(project, None, *bound_projection(trace, programs, expected))
            command = ["ruby", "model.rb", "requests/0.json"]
        path.unlink()
        result = json.loads(subprocess.check_output(command, cwd=project, timeout=180))
    assert result["targets"] == expected


@pytest.mark.parametrize("arguments", ["", ",".join(["A1"] * 256)])
def test_invalid_sumproduct_arity_has_matching_preflight_and_generation(tmp_path, arguments):
    path = tmp_path / "source.xlsx"
    targets = list(product_workbook(path, [(arguments, None)]))
    report = capability_report(path, targets=targets)
    unsupported = {gap["backend"] for gap in report["gaps"] if gap["code"] == "unsupported_arguments"}
    assert {"python_modular", "rust_generic", "ruby", "python_selector", "rust_selector", "cuda_device"} <= unsupported
    with pytest.raises(CalculationBlocked, match="invalid active SUMPRODUCT argument count"):
        read_source(path, targets)
    tree = _Parser(f"=SUMPRODUCT({arguments})", "Model").parse()
    for emit in (gpu_program._cuda_source, ruby_project._expression, lambda tree: rust_project._expression(tree, str, str)):
        with pytest.raises(ValueError, match="one to 255 arguments"):
            emit(tree)
    with pytest.raises(ValueError, match="one to 255 arguments"):
        write_selector_model(path, tmp_path / "selector.py", "Model!A1", targets, 1, 4)


@pytest.mark.skipif(os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1", reason="Requires native Excel")
def test_native_direct_sumproduct(tmp_path):
    from excel_to_act.steps.step5.scenario_excel import capture_scenarios

    path = tmp_path / "source.xlsx"
    expected = product_workbook(path, DIRECT_PRODUCTS + SHAPE_ERRORS + PYTHON_PRODUCTS)
    case = {"case_id": "sumproduct", "inputs": {"Model!A1": 2}, "rates": {},
            "targets": dict(zip(expected, expected, strict=True))}
    capture_scenarios(path, [case], [], output=tmp_path)
    assert json.loads((tmp_path / "sumproduct.json").read_bytes())["targets"] == expected
