"""Run both generated artifacts in isolation, including changes outside the saved trace."""

import json
import runpy
import shutil
import subprocess
import sys

from openpyxl import Workbook
import pytest

from excel_to_act.steps.step4 import rust_project
from excel_to_act.steps.step4.selector_model import write_selector_model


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


@pytest.mark.parametrize("formula", ["=SUM(B1:B2)", "=SUMPRODUCT(B1:B2,C1:C2)"])
def test_numeric_selector_rejects_logical_ranges(tmp_path, formula):
    book = Workbook()
    book.active.append([1, "=A1=1", 5, formula])
    book.active.append([None, "=A1=2", 9])
    source = tmp_path / "input.xlsx"
    book.save(source)
    for suffix in ("py", "rs"):
        with pytest.raises(ValueError, match="only as IF conditions"):
            write_selector_model(source, tmp_path / f"model.{suffix}", "Sheet!A1", ["Sheet!D1"], 1, 2)


def test_static_index_rejects_dynamic_data(tmp_path):
    book = Workbook()
    book.active["A1"] = 1
    book.active["B1"] = "=INDEX(A1:A2,A1)"
    source = tmp_path / "input.xlsx"
    book.save(source)
    with pytest.raises(ValueError, match="selector inside"):
        write_selector_model(source, tmp_path / "model.py", "Sheet!A1", ["Sheet!B1"], 1, 2)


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
