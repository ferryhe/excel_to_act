"""Run both generated artifacts in isolation, including changes outside the saved trace."""

import json
import os
import runpy
import shutil
import subprocess
import sys

from openpyxl import Workbook
from openpyxl.worksheet.formula import ArrayFormula
import pytest

from excel_to_act.report.capabilities import capability_report
from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step4.selector_model import write_selector_model


def _selector_command(output):
    if output.suffix == ".py":
        return [sys.executable, "-I", "-S", output]
    binary = output.with_suffix(".exe")
    subprocess.run(["rustc", "--edition=2021", output, "-o", binary], check=True)
    return [binary]


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_switch_standalone_without_workbook(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet["A1"] = 1
    sheet["B1"] = "=MOD(A1-1,2)+1"
    sheet["C1"] = "=INDEX(Data!A1:B2,B1,(A1-B1)/2+1)"
    sheet["D1"] = "=IF(A1=1,0,ROUND(C1^2/2,0))"
    sheet["E1"] = "=MOD(-A1,3)"
    sheet["F1"] = "=MOD(A1,-3)"
    sheet["G1"] = "=SUMPRODUCT(C1:D1,E1:F1)"
    sheet["H1"] = "=IF(A1=1,0,J1)"
    sheet["I1"] = "=ROUND(IF(A1=1,1.005,-1.005),2)"
    sheet["J1"] = "=MOD(5,A1-1)"
    data = book.create_sheet("Data")
    data.append([3, 5])
    data.append([7, 9])
    source = tmp_path / "input.xlsx"
    book.save(source)
    targets = [f"Sheet!{c}1" for c in "CDEFGHI"]
    output = tmp_path / f"model.{suffix}"
    write_selector_model(source, output, "Sheet!A1", targets, 1, 4)
    source.unlink()
    if suffix == "py":
        command = [sys.executable, "-I", "-S", output]
        run = runpy.run_path(str(output))["run_model"]
        assert run({"Sheet!A1": 4})["targets"]["Sheet!C1"] == 9
        for bad in ({}, {"Sheet!A1": True}, {"Sheet!A1": 1.5}, {"Sheet!A1": 2, "other": 2}):
            with pytest.raises(ValueError):
                run(bad)
    else:
        command = [tmp_path / "model.exe"]
        subprocess.run(["rustc", "--edition=2021", output, "-o", *command], check=True)
    first = [3, 0, 2, -2, 6, 0, 1.01]
    rows = subprocess.check_output(command, input=b"1\n4\n2\n3\n1\n", cwd=tmp_path)
    assert list(map(json.loads, rows.splitlines())) == [
        first, [9, 41, 2, -2, -64, 2, -1.01], [7, 25, 1, -1, -18, 0, -1.01],
        [5, 13, 0, 0, 0, 1, -1.01], first]
    for bad in (b"0\n", b"5\n", b"1.5\n"):
        assert subprocess.run(command, input=bad, capture_output=True).returncode != 0

    sheet["K1"] = "=MIN(10,1/(A1-1))"
    book.save(source)
    write_selector_model(source, output, "Sheet!A1", ["Sheet!K1"], 1, 4)
    source.unlink()
    if suffix == "rs":
        subprocess.run(["rustc", "--edition=2021", output, "-o", *command], check=True)
    assert json.loads(subprocess.check_output(command, input=b"2\n")) == [1]
    assert subprocess.run(command, input=b"1\n", capture_output=True).returncode != 0


@pytest.mark.parametrize("formula", ["=SUM(B1:B2)", "=SUMPRODUCT(B1:B2,C1:C2)",
                                     "=SUMPRODUCT(B1:B2,C1:C2,A1:A2)"])
def test_numeric_selector_rejects_logical_ranges(tmp_path, formula):
    book = Workbook()
    book.active.append([1, "=A1=1", 5, formula])
    book.active.append([None, "=A1=2", 9])
    source = tmp_path / "input.xlsx"
    book.save(source)
    report = capability_report(source, targets=["Sheet!D1"], selector="Sheet!A1", bounds=(1, 2))
    for backend in ("python_selector", "rust_selector"):
        assert report["backends"][backend]["selected_targets"]["unsupported"] == 1
    for suffix in ("py", "rs"):
        with pytest.raises(ValueError, match="only as IF conditions"):
            write_selector_model(source, tmp_path / f"model.{suffix}", "Sheet!A1", ["Sheet!D1"], 1, 2)


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_selector_sumproduct_reads_distinct_live_rectangles(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet.append([2, 3, 5, 7])
    sheet.append([17, 19, 23, 29])
    sheet["X1"] = sheet["Y1"] = 1e200
    arguments = ["A1:A2,B1:B2,C1:C2", "A1:A1,B1:B1,C1:C1", "A1:B2,B1:C2,C1:D2",
                 "A1:A2", "A1:A2,B1:B2", "A1:A2,B1:B2,C1:C2,D1:D2"]
    for row, args in enumerate(arguments, 1):
        sheet[f"W{row}"] = f"=SUMPRODUCT({args})"
    sheet["W7"] = "=MIN(10,SUMPRODUCT(X1:X1,A1:A1,Y1:Y1))"
    source, output = tmp_path / "input.xlsx", tmp_path / f"model.{suffix}"
    book.save(source)
    book.close()

    def standalone(targets):
        write_selector_model(source, output, "Sheet!A1", targets, 1, 4)
        return _selector_command(output)

    command = standalone([f"Sheet!W{row}" for row in range(1, 7)])
    assert list(map(json.loads, subprocess.check_output(command, input=b"2\n4\n").splitlines())) == [
        [7459, 30, 20237, 19, 329, 215651], [7489, 60, 20267, 21, 335, 215861]]
    command = standalone(["Sheet!W7"])
    source.unlink()
    failed = subprocess.run(command, input=b"2\n", capture_output=True)
    assert failed.returncode != 0 and b"SUMPRODUCT requires a finite numeric result" in failed.stderr


@pytest.mark.parametrize("suffix, backend", [("py", "python_selector"), ("rs", "rust_selector")])
def test_selector_dependency_excludes_only_known_inactive_if_arms(tmp_path, suffix, backend):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet.append([1, 3, 4, 5])
    sheet.append([1, 1, None, 1])
    sheet["C2"], sheet["F1"], sheet["F2"] = "=C1+0", 0, 1
    sheet["F3"], sheet["F4"] = "=0", "=1"
    product = "SUMPRODUCT(A1:A1,B1:B1,D1:D1)"
    two_positions = "SUMPRODUCT(A1:A2,B1:B2,D1:D2)"
    for row, formula in enumerate([
        f"=IF(0,{product},7)", "=IF(0,E3,7)", f"=IF(1,{product},7)",
        f"=IF(C2,{product},7)", "=IF(0,SUMPRODUCT(A1:A2,B1:C1,D1:D2),A1)", "=A1-A1",
        f"=IF(F1,{product},7)", f"=IF(F2,{product},7)", f"=IF(-0,{product},7)", f"=IF(+F1,{product},7)",
        f"=IF(F1>0,{product},7)", f"=IF(F2>0,{product},7)", f"=IF(0<F1,{product},7)", f"=IF(C2>0,{product},7)",
        f"=IF(1-1,{two_positions},7)", f"=IF(F3,{two_positions},7)",
        f"=IF(2-1,{two_positions},7)", f"=IF(F4,{two_positions},7)",
    ], 1):
        sheet[f"E{row}"] = formula
    source, output = tmp_path / "input.xlsx", tmp_path / f"model.{suffix}"
    book.save(source)
    book.close()
    selector = "Sheet!A1"
    inactive_rows = (1, 2, 7, 9, 10, 11, 13, 15, 16)
    contexts = {}
    for row in inactive_rows:
        targets = [f"Sheet!E{row}"]
        report = capability_report(source, targets=targets, selector=selector, bounds=(1, 2))
        contexts[row] = (report["backends"][backend]["selector_context"], backend in report["recommendation"]["candidates"])
    assert contexts == dict.fromkeys(inactive_rows, ("selector_dependency_not_established", False))
    for row in inactive_rows:
        with pytest.raises(ValueError, match="no output depends on the selector"):
            write_selector_model(source, output, selector, [f"Sheet!E{row}"], 1, 2)
        assert not output.exists()
    with pytest.raises(ValueError, match="equally shaped direct rectangles"):
        write_selector_model(source, output, selector, ["Sheet!E5"], 1, 2)
    targets = [f"Sheet!E{row}" for row in (3, 4, 6, 8, 12, 14, 17, 18)]
    report = capability_report(source, targets=targets, selector=selector, bounds=(1, 2))
    assert backend in report["recommendation"]["candidates"]
    write_selector_model(source, output, selector, targets, 1, 2)
    source.unlink()
    rows = subprocess.check_output(_selector_command(output), input=b"1\n2\n", cwd=tmp_path)
    assert list(map(json.loads, rows.splitlines())) == [
        [15, 15, 0, 15, 15, 15, 16, 16], [30, 30, 0, 30, 30, 30, 31, 31]]


@pytest.mark.parametrize("suffix, backend", [("py", "python_selector"), ("rs", "rust_selector")])
@pytest.mark.parametrize("formula, left, right, status, expected", [
    pytest.param("=MIN(10,{product})", 1e200, 1e200, "unsupported", [None, None], id="always-overflows"),
    pytest.param("=MIN(10,{product})", 1e308, 1e-307, "unverified", [10, None], id="mixed-endpoints"),
    pytest.param("=MIN(10,{product})", 1e200, 1e-200, "supported", [1, 2], id="finite"),
    pytest.param("=IF(0,{product},A1)", 1e200, 1e200, "supported", [1, 2], id="inactive"),
    pytest.param("=IF(0,{product},A1)", "=A1+2", 4, "supported", [1, 2], id="inactive-formula"),
    pytest.param("=IF(A1=1,{product},A1)", 1e200, 1e200, "unverified", [None, 2], id="guarded"),
    pytest.param("=IF(0,F1,A1)", 1e200, 1e200, "supported", [1, 2], id="inactive-precedent"),
])
def test_selector_sumproduct_preflight_matches_finite_runtime_guard(
        tmp_path, suffix, backend, formula, left, right, status, expected):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet.append([1, left, right])
    product = "SUMPRODUCT(A1:A1,B1:B1,C1:C1)"
    sheet["E1"] = formula.format(product=product)
    if "F1" in formula:
        sheet["F1"] = f"={product}"
    source, output = tmp_path / "input.xlsx", tmp_path / f"model.{suffix}"
    book.save(source)
    book.close()
    selector, targets = "Sheet!A1", ["Sheet!E1"]
    report = capability_report(source, targets=targets, selector=selector, bounds=(1, 2))
    assert report["backends"][backend]["selected_targets"][status] == 1
    assert (backend in report["recommendation"]["candidates"]) == (status == "supported")
    if status != "supported":
        assert any(gap["operation"] == "SUMPRODUCT" and gap["backend"] == backend
                   and "finite numeric result" in gap["reason"] for gap in report["gaps"])
    write_selector_model(source, output, selector, targets, 1, 2)
    source.unlink()
    command = _selector_command(output)
    for value, result in enumerate(expected, 1):
        run = subprocess.run(command, cwd=tmp_path, input=f"{value}\n", text=True, capture_output=True)
        if result is None:
            assert run.returncode and "SUMPRODUCT requires a finite numeric result" in run.stderr
            assert not run.stdout
        else:
            assert run.returncode == 0, run.stderr
            assert json.loads(run.stdout) == pytest.approx([result])


@pytest.mark.parametrize("suffix, backend", [("py", "python_selector"), ("rs", "rust_selector")])
@pytest.mark.parametrize("rows, selector_row, expected, status", [
    pytest.param([(1, 1e200, 1e200), (1, 1, 1)], 1, {1: None, 2: None}, "unsupported", id="term-overflow"),
    pytest.param([(1, 4.5e307, 2), (1, 4.5e307, 2)], 1, {1: None, 2: None}, "unsupported", id="sum-overflow"),
    pytest.param([(1, -1e308, 1), (1, 5e307, 1), (1, -1.4e308, 1)], 2, {1: None, 2: -1.4e308, 4: None},
                 "unverified", id="mixed-signs"),
    pytest.param([(1, "=1E200", 1e200), (1, 1, 1)], 1, {1: None, 2: None}, "unsupported", id="literal-overflow"),
    pytest.param([(1, "=F1", 1e200), (1, 1, 1)], 1, {1: None, 2: None}, "unverified", id="referenced-coefficient"),
    pytest.param([(1, "=A1+2", 4), (1, 1, 1)], 1, {1: 13, 2: 33}, "unverified", id="dynamic-coefficient"),
    pytest.param([(1, "=3", 4), (1, 1, 1)], 1, {1: 13, 2: 25}, "supported", id="finite-literal"),
])
def test_selector_sumproduct_reports_multiposition_results(tmp_path, suffix, backend, rows, selector_row, expected, status):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    for row in rows:
        sheet.append(row)
    end = len(rows)
    sheet["E1"] = f"=SUMPRODUCT(A1:A{end},B1:B{end},C1:C{end})"
    sheet["F1"] = 1e200
    source, output = tmp_path / "input.xlsx", tmp_path / f"model.{suffix}"
    book.save(source)
    book.close()
    selector, targets = f"Sheet!A{selector_row}", ["Sheet!E1"]
    report = capability_report(source, targets=targets, selector=selector, bounds=(1, max(expected)))
    assert report["backends"][backend]["selected_targets"][status] == 1
    assert (backend in report["recommendation"]["candidates"]) == (status == "supported")
    assert any(gap["operation"] == "SUMPRODUCT" and gap["backend"] == backend and gap["status"] == status
               for gap in report["gaps"]) == (status != "supported")
    write_selector_model(source, output, selector, targets, 1, max(expected))
    source.unlink()
    command = _selector_command(output)
    for value, result in expected.items():
        run = subprocess.run(command, cwd=tmp_path, input=f"{value}\n", text=True, capture_output=True)
        if result is None:
            assert run.returncode and "SUMPRODUCT requires a finite numeric result" in run.stderr
            assert not run.stdout
        else:
            assert run.returncode == 0, run.stderr
            assert json.loads(run.stdout) == pytest.approx([result])


def test_static_index_rejects_dynamic_data(tmp_path):
    book = Workbook()
    book.active["A1"] = 1
    book.active["B1"] = "=INDEX(A1:A2,A1)"
    source = tmp_path / "input.xlsx"
    book.save(source)
    with pytest.raises(ValueError, match="selector inside"):
        write_selector_model(source, tmp_path / "model.py", "Sheet!A1", ["Sheet!B1"], 1, 2)


def test_selector_report_preserves_limit_for_unstored_array_follower(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = ArrayFormula("A1:A2", "=ROW(A1:A2)")
    sheet["B1"], sheet["C1"] = 2, 3
    sheet["D1"] = "=SUMPRODUCT(A2:A2,B1:B1,C1:C1)"
    source = tmp_path / "input.xlsx"
    book.save(source)
    book.close()
    selector, targets = "Sheet!B1", ["Sheet!D1"]

    report = capability_report(source, targets=targets, selector=selector, bounds=(1, 2))
    for backend, suffix in (("python_selector", "py"), ("rust_selector", "rs")):
        assert report["backends"][backend]["selected_targets"]["unsupported"] == 1
        assert backend not in report["recommendation"]["candidates"]
        assert any(gap["backend"] == backend and gap["code"] == "unsupported_shape"
                   and gap["operation"] == "array_formula" and gap["examples"] == ["Sheet!A1"]
                   for gap in report["gaps"])
        output = tmp_path / f"model.{suffix}"
        with pytest.raises(ValueError, match="expected a finite numeric literal"):
            write_selector_model(source, output, selector, targets, 1, 2)
        assert not output.exists()


def test_frozen_rust_mod(tmp_path):
    def mod(a, b):
        return ("call", "MOD", [("literal", a), ("literal", b)])

    assert rust_project._expression(mod(-4, 3), str, str) == 'binary("MOD", Number(-4.0), Number(3.0))'
    if not shutil.which("cargo"):
        pytest.skip("requires cargo")
    programs = {"sheet!A1": mod(-4, 3), "sheet!A2": mod(4, -3), "sheet!A3": mod(2, 0)}
    plan = {"order": list(programs), "recurrences": []}
    layout = {"raw_bindings": [], "target_bindings": {a: a for a in programs}}
    cells = [{"address": a, "variable_id": a, "indices": [], "role": "ordinary_formula"} for a in programs]
    request = {"input_overrides": []}
    case = {"id": "base", "trace": {"cells": [], "edges": []}, "request": json.dumps(request).encode(),
            "raw_request": request, "metadata": {"formula_cells": cells, "named_bindings": {}, "fixed_raw_bindings": []}}
    project = tmp_path / "generated"
    rust_project.write_project(project, plan, layout, [case], programs)
    result = subprocess.check_output(["cargo", "run", "--locked", "--quiet", "--", "requests/0.json"], cwd=project)
    assert json.loads(result)["targets"] == {"sheet!A1": 2, "sheet!A2": -2, "sheet!A3": {"excel_error": "#DIV/0!"}}


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_selector_power_order_and_active_errors_at_shifted_coordinates(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet.title = "Powers"
    sheet["D7"] = 1
    formulas = {
        "J10": "=D7^2^3", "J11": "=(D7^2)^3", "J12": "=D7^(2^3)",
        "J13": "=IF(D7=2,7,(D7-2)^0)", "J14": "=IF(D7=2,7,(D7-2)^-1)",
        "J15": "=(D7-2)^0", "J16": "=(D7-2)^-1", "J17": "=(D7-2)^(1/2)",
        "J18": "=MIN(5,(((D7-2)*1E+308)*1E+308)^(1+1))",
        "J19": "=D7+(1+0.25)^(2/2)",
    }
    for address, formula in formulas.items():
        sheet[address] = formula
    source = tmp_path / "powers.xlsx"
    book.save(source)
    book.close()
    cases = {
        "pass": ["J10", "J11", "J12", "J13", "J14", "J19"],
        "zero_zero": ["J15"],
        "zero_negative": ["J16"],
        "negative_fraction": ["J17"],
        "overflow": ["J18"],
    }
    commands = {}
    for name, addresses in cases.items():
        output = tmp_path / f"{name}.{suffix}"
        write_selector_model(source, output, "Powers!D7", [f"Powers!{a}" for a in addresses], 1, 3)
        commands[name] = _selector_command(output)
    source.unlink()

    rows = subprocess.check_output(commands["pass"], input="1\n2\n3\n1\n", text=True).splitlines()
    results = [json.loads(row) for row in rows]
    for result, expected in zip(results, (
        [1, 1, 1, 1, -1, 2.25], [64, 64, 256, 7, 7, 3.25],
        [729, 729, 6561, 1, 1, 4.25], [1, 1, 1, 1, -1, 2.25],
    ), strict=True):
        assert result == pytest.approx(expected)
    for name, value, address, error in (
        ("zero_zero", 2, "J15", "#NUM!"),
        ("zero_negative", 2, "J16", "#DIV/0!"),
        ("negative_fraction", 1, "J17", "#NUM!"),
        ("overflow", 1, "J18", "#NUM!"),
    ):
        result = subprocess.run(commands[name], input=f"{value}\n", capture_output=True, text=True)
        assert result.returncode != 0 and not result.stdout
        assert f"Powers!{address}" in result.stderr
        assert error in result.stderr


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_selector_literal_round_and_guarded_divide(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet["E2"] = 1
    sheet["B7"] = "=ROUND(IF(E2=1,1.005,-1.005),2)"
    sheet["B8"] = "=(E2-2)^2"
    sheet["B9"] = "=IF(E2=2,7,1/(E2-2))"
    sheet["B10"] = "=1/(E2-2)"
    source = tmp_path / "numeric.xlsx"
    book.save(source)
    book.close()
    targets = [f"Sheet!B{i}" for i in range(7, 10)]
    output = tmp_path / f"model.{suffix}"
    write_selector_model(source, output, "Sheet!E2", targets, 1, 3)
    active = tmp_path / f"active.{suffix}"
    write_selector_model(source, active, "Sheet!E2", ["Sheet!B10"], 1, 3)
    source.unlink()

    lines = subprocess.check_output(_selector_command(output), input="1\n2\n3\n", text=True).splitlines()
    assert list(map(json.loads, lines)) == [[1.01, 1, -1], [-1.01, 0, 7], [-1.01, 1, 1]]
    failure = subprocess.run(_selector_command(active), input="2\n", capture_output=True, text=True)
    assert failure.returncode != 0 and not failure.stdout
    assert "Sheet!B10" in failure.stderr and "#DIV/0!" in failure.stderr


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_selector_preserves_first_active_operand_error_across_references(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    book = Workbook()
    sheet = book.active
    sheet["D7"] = 1
    sheet["E7"] = "=1/(D7-2)"
    cases = {
        "F7": ("=(D7-2)^0+E7", 0, "Sheet!F7: ^ #NUM!"),
        "F8": ("=E7+(D7-2)^0", 0, "Sheet!E7: / #DIV/0!"),
        "F9": ("=IF(D7=2,(D7-2)^0,1)+E7", 0, "Sheet!F9: ^ #NUM!"),
        "F10": ("=MIN((D7-2)^0,E7)", -1, "Sheet!F10: ^ #NUM!"),
    }
    for address, (formula, _, _) in cases.items():
        sheet[address] = formula
    sheet["F11"] = "=IF(D7=2,7,(D7-2)^0+E7)"
    source = tmp_path / "operands.xlsx"
    book.save(source)
    book.close()
    commands = {}
    for address in (*cases, "F11"):
        output = tmp_path / f"{address}.{suffix}"
        write_selector_model(source, output, "Sheet!D7", [f"Sheet!{address}"], 1, 3)
        commands[address] = _selector_command(output)
    source.unlink()

    for address, (_, success, error) in cases.items():
        assert json.loads(subprocess.check_output(commands[address], input="1\n", text=True)) == [success]
        run = subprocess.run(commands[address], input="2\n", capture_output=True, text=True)
        assert run.returncode != 0 and not run.stdout
        assert error in run.stderr
    assert json.loads(subprocess.check_output(commands["F11"], input="2\n", text=True)) == [7]


def test_selector_does_not_admit_unverified_round_precision(tmp_path):
    source = tmp_path / "round-places.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["D7"], sheet["C4"] = 2, 2
    cases = (
        "=ROUND(2.675-D7,C4)",
        "=ROUND(D7-2.675,C4)",
        "=IF(ROUND(2.675-D7,C4)>=0.68,1,0)",
        "=ROUND(25+D7,-2147483649)",
        "=ROUND(25+D7,+3)",
        "=ROUND(25+D7,-1)",
        "=ROUND(25+D7,D7)",
    )
    for row, formula in enumerate(cases, 1):
        sheet[f"F{row}"] = formula
    for places in (2, 1, 2):
        sheet["C4"] = places
        book.save(source)
        for row in range(1, len(cases) + 1):
            target = f"Sheet!F{row}"
            report = capability_report(source, targets=[target], selector="Sheet!D7", bounds=(1, 3))
            for backend in ("python_selector", "rust_selector"):
                assert report["backends"][backend]["selected_targets"]["unsupported"] == 1
            output = tmp_path / "blocked.py"
            with pytest.raises(ValueError, match=fr"{target}.*ROUND"):
                write_selector_model(source, output, "Sheet!D7", [target], 1, 3)
            assert not output.exists()
    book.close()


def test_selector_defers_unverified_abs_and_percent(tmp_path):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source = tmp_path / "unverified-operators.xlsx"
    book = Workbook()
    ws = book.active
    ws["D7"] = 2
    ws["E7"] = "=ROUND(2.675-D7,2)"
    ws["E8"] = "=ABS(2.675-D7)"
    ws["E9"] = "=267.5%-D7"
    ws["E10"] = "=E7"
    ws["F7"] = "=ABS(2.3-D7)"
    ws["F8"] = "=230%-D7"
    blocked = (
        ("=ABS(ROUND(2.675-D7,2))", "ABS", None),
        ("=ROUND(ABS(2.675-D7),2)", "ABS", None),
        ("=ROUND(267.5%-D7,2)", "%", None),
        ("=ROUND(2.675-D7,2)%", "%", None),
        ("=IF(ABS(ROUND(2.675-D7,2))>=0.68,1,0)", "ABS", None),
        ("=IF(ROUND(267.5%-D7,2)>=0.68,1,0)", "%", None),
        ("=ABS(E10)", "ABS", None),
        ("=ROUND(E8,2)", "ABS", "E8"),
        ("=ROUND(E9,2)", "%", "E9"),
        ("=E10%", "%", None),
        ("=IF(E7>=0.68,E8,E9)", "ABS", "E8"),
        ("=E8+E7", "ABS", "E8"),
        ("=IF(ABS(2.3-D7)>=0.3,1,0)", "ABS", None),
        ("=IF(ABS(2.3-D7)=0.3,1,0)", "ABS", None),
        ("=IF((230%-D7)>=0.3,1,0)", "%", None),
        ("=IF(ABS(2.3-D7)>=0.3,7,1/(D7-2))", "ABS", None),
        ("=IF((230%-D7)>=0.3,7,1/(D7-2))", "%", None),
        ("=IF(F7>=0.3,1,0)", "ABS", "F7"),
        ("=IF(F8>=0.3,7,1/(D7-2))", "%", "F8"),
        ("=ABS(2.3-D7)", "ABS", None),
        ("=D7%", "%", None),
    )
    for i, (formula, _, _) in enumerate(blocked, 1):
        ws[f"G{i}"] = formula
    ws["H1"] = "=ROUND(IF(D7=2,1.005,-1.005),2)"
    ws["H2"] = "=(D7-2)^2"
    ws["H3"] = "=D7/100"
    ws["H4"] = "=H1+E10*0"
    book.save(source)
    book.close()

    targets = [f"Sheet!G{i}" for i in range(1, len(blocked) + 1)]
    report = capability_report(source, targets=targets, selector="Sheet!D7", bounds=(1, 3))
    for backend in ("python_selector", "rust_selector"):
        assert report["backends"][backend]["selected_targets"]["unsupported"] == len(blocked)
        for operation, example in (("ABS", "Sheet!F7"), ("%", "Sheet!F8")):
            assert any(row["backend"] == backend and row["code"] == "unsupported_operation"
                       and row["operation"] == operation and example in row["examples"]
                       for row in report["gaps"])
    for target, (_, operation, origin) in zip(targets, blocked, strict=True):
        location = f"Sheet!{origin}" if origin else target
        for writer, name in ((write_selector_model, "invalid.py"), (write_selector_model, "invalid.rs"),
                             (write_selector_hybrid, "invalid-hybrid")):
            output = tmp_path / name
            with pytest.raises(ValueError, match=fr"{location}.*unsupported selector expression .* {operation}"):
                writer(source, output, "Sheet!D7", [target], 1, 3)
            assert not output.exists()

    targets = [f"Sheet!H{i}" for i in range(1, 5)]
    report = capability_report(source, targets=targets, selector="Sheet!D7", bounds=(1, 3))
    for backend in ("python_selector", "rust_selector"):
        assert report["backends"][backend]["selected_targets"]["supported"] == len(targets)
    output = tmp_path / "supported.py"
    write_selector_model(source, output, "Sheet!D7", targets, 1, 3)
    source.unlink()
    run = subprocess.check_output(_selector_command(output), input="2\n", text=True)
    assert json.loads(run) == [1.01, 0, 0.02, 1.01]


@pytest.mark.parametrize("suffix", ["py", "rs"])
def test_selector_locates_active_mod_error_and_keeps_first_fault(tmp_path, suffix):
    if suffix == "rs" and not shutil.which("rustc"):
        pytest.skip("requires rustc")
    source = tmp_path / "mod-errors.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["D7"] = 1
    formulas = {
        "F7": "=MOD(7,D7-2)",
        "F8": "=IF(D7=2,7,MOD(7,D7-2))",
        "F9": "=(D7-2)^0",
        "F10": "=MOD(7,D7-2)+(D7-2)^0",
        "F11": "=F7+(D7-2)^0",
        "F12": "=(D7-2)^0+F7",
    }
    for address, formula in formulas.items():
        sheet[address] = formula
    book.save(source)
    book.close()
    commands = {}
    for address in formulas:
        output = tmp_path / f"{address}.{suffix}"
        write_selector_model(source, output, "Sheet!D7", [f"Sheet!{address}"], 1, 4)
        commands[address] = _selector_command(output)
    source.unlink()
    assert json.loads(subprocess.check_output(commands["F8"], input="2\n", text=True)) == [7]
    assert json.loads(subprocess.check_output(commands["F7"], input="4\n", text=True)) == [1]
    for address, error in {
        "F7": "Sheet!F7: MOD #DIV/0!", "F9": "Sheet!F9: ^ #NUM!",
        "F10": "Sheet!F10: MOD #DIV/0!", "F11": "Sheet!F7: MOD #DIV/0!", "F12": "Sheet!F12: ^ #NUM!",
    }.items():
        run = subprocess.run(commands[address], input="2\n", capture_output=True, text=True)
        assert run.returncode != 0 and not run.stdout
        assert error in run.stderr


@pytest.mark.parametrize("suffix", ["py", "rs", "hybrid"])
def test_selector_bounds_unparenthesized_power_consumers(tmp_path, suffix):
    from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid

    source = tmp_path / "power-conditions.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Rates"
    sheet["D7"] = 3
    sheet["G11"] = "=(D7/10)^0.5^2"
    sheet["G12"] = "=G11+0"
    sheet["G13"] = "=IF(0.3<=G12,7,1/(D7-3))"
    sheet["G14"] = "=IF((D7/10)^0.5^2>=0.3,7,0)"
    sheet["G15"] = "=IF(((D7/10)^0.5^2)>=0.3,7,0)"
    sheet["G16"] = "=IF(G12,7,1/(D7-3))"
    sheet["G17"] = "=IF((D7/10)^2^3<=0.000729,7,1/(D7-3))"
    sheet["G18"] = "=IF(G12>=0.3,7,0)"
    sheet["G19"] = "=IF(D7=3,(D7/10)^0.5^2,1/(D7-3))"
    sheet["G20"] = "=IF(((D7/10)^0.5)^2>=0.2,7,0)"
    sheet["G21"] = "=IF((D7/10)^(0.5^2)>=0.3,7,0)"
    for row, value in enumerate((11, 22, 33, 44), 9):
        sheet[f"H{row}"] = value
    sheet["G22"] = "=INDEX(H9:H12,G12*10)"
    sheet["G23"] = "=INDEX(H9:H12,D7)"
    sheet["G24"] = "=INDEX(H9:H12,MIN(3,G12*10))"
    sheet["G25"] = "=INDEX(H9:K9,1,G12*10)"
    sheet["I9"], sheet["J9"], sheet["K9"] = 22, 33, 44
    book.save(source)
    book.close()

    writer = write_selector_hybrid if suffix == "hybrid" else write_selector_model
    output = tmp_path / ("model" if suffix == "hybrid" else f"model.{suffix}")
    for address in (22, 24, 25, 13, 14, 15, 16, 17, 18):
        target = f"Rates!G{address}"
        report = capability_report(source, targets=[target], selector="Rates!D7", bounds=(1, 4))
        for backend in ("python_selector", "rust_selector"):
            assert report["backends"][backend]["selected_targets"]["unsupported"] == 1
        with pytest.raises(ValueError, match=rf"{target}.*unparenthesized power chain"):
            writer(source, output, "Rates!D7", [target], 1, 4)
        assert not output.exists()
    writer(source, output, "Rates!D7", [f"Rates!G{i}" for i in (11, 12, 19, 20, 21, 23)], 1, 4)
    source.unlink()
    if suffix == "hybrid":
        command = [sys.executable, "-B", "-S", "batch.py", "cpu"]
        cwd = output
    else:
        if suffix == "rs" and not shutil.which("rustc"):
            return
        command = _selector_command(output)
        cwd = None
    rows = subprocess.check_output(command, cwd=cwd, input="3\n", text=True).splitlines()
    assert json.loads(rows[0]) == pytest.approx([0.3, 0.3, 0.3, 7, 7, 33])
    if suffix == "hybrid" and os.environ.get("EXCEL_TO_ACT_TEST_HYBRID"):
        stats = tmp_path / "cuda.json"
        command = [sys.executable, "-B", "batch.py", "require-device", stats]
        rows = subprocess.check_output(command, cwd=cwd, input="3\n3\n", text=True).splitlines()
        assert all(json.loads(row) == pytest.approx([0.3, 0.3, 0.3, 7, 7, 33]) for row in rows)
        observed = json.loads(stats.read_bytes())
        assert observed["device"] == "cuda" and observed["kernel_count"] == 1
