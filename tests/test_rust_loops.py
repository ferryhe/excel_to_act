"""Compile generated crates and compare every target without the source workbook."""

import json
from pathlib import Path
import shutil
import subprocess
import sys

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_parity_support import build_plan, read_source, source_programs
from excel_to_act.steps.step4 import rust_project
from test_step4_modular_compiler import _markov_recurrence_fixture

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.samples24.project_replay import rust_probe
finally:
    sys.path.pop(0)


def generate(directory, book, targets, **options):
    path = directory / "source.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, targets, complete_arrays=True)
    path.unlink()
    rust_probe(trace, source_programs(trace), targets, directory / "rust", **options)
    return (directory / "rust/src/main.rs").read_text(encoding="utf-8").split("fn run_0()", 1)[1].split("const TARGETS")[0]


def execute(directory, expected, *cargo_flags):
    if not shutil.which("cargo"):
        pytest.skip("Requires Cargo to build the generated standalone model")
    output = subprocess.check_output(["cargo", "run", "--locked", "--quiet", *cargo_flags, "--", "requests/0.json"],
                                     cwd=directory / "rust")
    actual = json.loads(output)["targets"]
    assert actual == expected
    assert all(type(actual[k]) is bool for k, v in expected.items() if type(v) is bool)


@pytest.mark.parametrize("years", [106, 1060])
def test_copied_projection_has_one_computation_and_one_loop(tmp_path, years):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    for row in range(1, years + 1):
        sheet.append([row, f"=A{row}+10"])
    expected = {f"Main!B{i}": i + 10 for i in range(1, years + 1)}
    source = generate(tmp_path, book, list(expected))
    assert source.count("for i in ") == source.count("binary(") == 1
    assert f"for i in 0..{years} " in source
    assert "let mut values = vec![" in source
    assert "if " not in source and "match " not in source
    project = tmp_path / "rust"
    runtime = (project / "src/main.rs").read_text(encoding="utf-8")
    assert "fn concatenate(" not in runtime and "fn reference_sumproduct(" not in runtime
    assert "[features]" not in (project / "Cargo.toml").read_text(encoding="utf-8")
    execute(tmp_path, expected, "--all-features")


def test_snapshot_projection_runs_all_104_periods(tmp_path):
    plan, trace = _markov_recurrence_fixture(104)
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    left, right = 1, 2
    sheet["C1"], sheet["D1"] = left, right
    for row in trace["cells"]:
        sheet[row["address"].split("!")[1]] = row["formula"]
    expected = {}
    for row in range(2, 106):
        left, right = right + 1, left + 2
        expected.update({f"Main!C{row}": left, f"Main!D{row}": right})
    assert expected["Main!D2"] != expected["Main!C2"] + 2
    source = generate(tmp_path, book, list(expected), semantic_plan=plan)
    assert source.count("for i in ") == 1
    assert source.count("binary(") == 2
    assert source.rindex("binary(") < source.index("pending.drain")
    execute(tmp_path, expected)


@pytest.mark.parametrize("change", [0, 30, 0], ids=["original", "changed", "restored"])
def test_override_gap_absolute_reference_and_other_sheet(tmp_path, change):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    other = book.create_sheet("Other")
    sheet["A1"], sheet["B1"], other["A1"] = 4, "=A1", 100
    book.defined_names.add(DefinedName("BaseRate", attr_text="'Other'!$A$1"))
    expected = {"Main!B1": 4}
    for row in (2, 3, 4, 5, 6, 8, 9, 10):
        amount = row + (change if row == 3 else 0)
        sheet[f"A{row}"], other[f"A{row}"] = amount, row * 10
        if row == 4:
            formula, answer = "=Other!A4+BaseRate", 140
        elif row == 10:
            formula, answer = "=Other!A10+$A$1", 104
        else:
            formula, answer = f"=A{row}+$A$1", amount + 4
        sheet[f"B{row}"] = formula
        expected[f"Main!B{row}"] = answer
    source = generate(tmp_path, book, list(expected))
    assert "main!B7" not in source
    assert "main!A3" in source and "other!A4" in source
    execute(tmp_path, expected)


def test_same_period_lag_and_scalar_between_loops(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    sheet["B1"] = 10
    sheet["D1"] = "=C4+1"
    expected = {"Main!D1": 15}
    for row in range(2, 5):
        sheet[f"A{row}"] = row
        sheet[f"B{row}"] = f"=B{row-1}+1"
        sheet[f"C{row}"] = f"=B{row}+1"
        sheet[f"E{row}"] = f"=C{row}+$D$1"
        expected.update({f"Main!B{row}": row + 9, f"Main!C{row}": row + 10, f"Main!E{row}": row + 25})
    source = generate(tmp_path, book, list(expected))
    assert source.count("for i in ") == 2
    assert "let mut values = [" in source and "Ok(vec![load(&values" in source
    execute(tmp_path, expected)


@pytest.mark.parametrize("separate_sheets", [False, True], ids=["axis", "checked-cell-order"])
def test_previous_and_current_period_alternate_in_member_order(tmp_path, separate_sheets):
    book = Workbook()
    left = book.active
    left.title = "Left" if separate_sheets else "Main"
    right = book.create_sheet("Right") if separate_sheets else left
    column = "B" if separate_sheets else "C"
    right[f"{column}1"] = 1
    expected = {}
    for row in range(2, 6):
        left[f"B{row}"] = f"=Right!B{row-1}+1" if separate_sheets else f"=C{row-1}+1"
        right[f"{column}{row}"] = f"=Left!B{row}+1" if separate_sheets else f"=B{row}+1"
        expected[f"{left.title}!B{row}"] = 2 * row - 2
        expected[f"{right.title}!{column}{row}"] = 2 * row - 1
    source = generate(tmp_path, book, list(expected))
    schedule, = json.loads((tmp_path / "rust/schedule.json").read_bytes())
    assert schedule["members"] == 8
    if separate_sheets:
        assert "for i in " not in source and source.count("values.push(") == 8
        assert schedule["fallbacks"] == {"checked cell order": 8}
    else:
        # B2 reads the scalar seed C1. The following B cells read the previous computed C.
        assert source.count("for i in 0..4 ") == 1 and source.count("binary(") == 3
        assert "pending" not in source and schedule["fallbacks"] == {"isolated member or variant": 1}
    execute(tmp_path, expected)


def test_member_order_and_reviewed_plan_must_both_satisfy_edges():
    cells = [{"address": f"main!{key}1", "variable_id": key, "indices": [], "role": "ordinary_formula"}
             for key in ("B", "C")]
    steps = [{"loop_axis": None, "nodes": [{"families": [(c["variable_id"], [c])]}]} for c in cells]
    edges = [{"consumer": "Main!C1", "prerequisite": "Main!B1"}]
    plan = {"order": ["B", "C"], "recurrences": []}
    for reviewed, actual in [(None, steps[::-1]), (plan, steps[::-1]), ({**plan, "order": ["C", "B"]}, steps)]:
        with pytest.raises(ValueError, match=r"main!C1.*main!B1 before"):
            rust_project._scheduled_cells(reviewed, cells, edges, actual)


def test_grouped_lazy_reads_typed_errors_blank_bool_and_mod(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    expected = {}
    for i, (a, b, remainder) in enumerate(((-4, 3, 2), (4, -3, -2), (4, 0, {"excel_error": "#DIV/0!"})), 1):
        sheet[f"A{i}"], sheet[f"B{i}"] = a, b
        for column, formula, answer in [
            ("C", f"=IF(A{i}<>0,MOD(A{i},B{i}),Z{i})", remainder),
            ("D", f"=IFERROR(C{i},9)", 9 if not b else remainder),
            ("E", f"=IFNA(#N/A,A{i})", a),
            ("F", f"=IFNA(C{i},99)", remainder),
            ("G", f"=IF(A{i}<0,TRUE,FALSE)", a < 0),
            ("H", f"=I{i}+1", 1),
            ("J", f"=IF(A{i}=0,Z{i},1/0)", {"excel_error": "#DIV/0!"}),
        ]:
            sheet[f"{column}{i}"] = formula
            expected[f"Main!{column}{i}"] = answer
    generate(tmp_path, book, list(expected))
    execute(tmp_path, expected)


def test_members_must_be_unique_complete_and_correctly_bound():
    cells = [{"address": "main!B1", "indices": [0], "variable_id": "out"}]
    call = {**cells[0], "schedule_point": 0, "logical_offset": 0}

    def transfer(calls):
        step = {"loop_axis": "year", "loop_start": 0, "loop_stop": 1,
                "nodes": [{"families": [("family", calls)]}]}
        return rust_project._step_order([step], cells)

    assert transfer([call]) == cells
    for wrong in ([], [call, call], [{**call, "address": "other!B1"}],
                  [{**call, "indices": [1]}], [{**call, "schedule_point": 1}]):
        with pytest.raises(ValueError, match="B1"):
            transfer(wrong)


def test_unsupported_operation_is_not_a_pass_for_a_shared_pattern(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Summary"
    sheet.append([1, 2])
    sheet.append([2, 3])
    sheet["B3"] = "=SUM(A1:A2*B1:B2)"
    with pytest.raises(ValueError, match=r"Case base at summary!B3: unsupported Rust operation SUM"):
        generate(tmp_path, book, ["Summary!B3"])
    assert not (tmp_path / "rust").exists()


@pytest.mark.parametrize("cycle", [False, True])
def test_active_cycle_or_future_index_cannot_become_a_loop(tmp_path, cycle):
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    sheet["B1"], sheet["B2"] = "=B2+1", "=B1+1" if cycle else "=1"
    plan, _ = build_plan({"source_sha256": "fixture"}, {}, {"state": "Main!B1:B2"})
    with pytest.raises(ValueError, match="active formula cycle|future-row formula prerequisite"):
        generate(tmp_path, book, ["Main!B1", "Main!B2"], semantic_plan=plan)
    assert not (tmp_path / "rust").exists()

def test_research_rust_groups_without_rendering_python(tmp_path, monkeypatch):
    from excel_to_act.steps.step4 import modular_compiler

    def unexpected(*args, **kwargs):
        pytest.fail("Rust tried to render a Python formula")

    monkeypatch.setattr(modular_compiler, "compile_formula_function", unexpected)
    book = Workbook()
    sheet = book.active
    sheet.title = "Main"
    for row in range(1, 4):
        sheet.append([row, f"=A{row}+1"])
    source = generate(tmp_path, book, ["Main!B1", "Main!B2", "Main!B3"])
    assert source.count("for i in ") == source.count("binary(") == 1
    execute(tmp_path, {f"Main!B{row}": row + 1 for row in range(1, 4)})
