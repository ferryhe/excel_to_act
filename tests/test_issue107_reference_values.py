from contextlib import closing

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table

from excel_to_act.graph.builder import RegexFormulaGraphBuilder
from excel_to_act.ingest.openpyxl_reader import OpenpyxlWorkbookReader
from excel_to_act.inventory.extractor import OpenpyxlInventoryExtractor
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator, _json_value
from excel_parity_support import build_plan, read_source, run_generated, run_standalone, source_programs


def test_rows_geometry_and_sparse_count(tmp_path):
    path = tmp_path / "shape.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Grid"
    sheet["A1"] = 11
    sheet["A3"] = "17"
    sheet["A4"] = True
    sheet["A5"] = "#N/A"
    sheet["B1"] = "=ROWS(B1:B3)+ROWS(A:A)"
    sheet["B2"] = "=ROWS(A4:A5)+COUNT(A:A)"
    sheet["B3"] = '=COUNT(TRUE,"4",#N/A,A4,A5,11)'
    sheet["C1"] = "=UNSUPPORTED()"
    sheet["D1"] = "=ROWS(C1:C20)"
    sheet["D2"] = "=COUNT(,A:A)"
    sheet["D3"] = "=COUNT(,)"
    sheet["D4"] = '=COUNT(A:A,"12:30","25:61")'
    sheet["B4"] = "=ROWS(5:7)"
    sheet["B5"] = "=ROWS($5:$7)"
    sheet["B6"] = "=ROWS(IF(A1>0,B6:B7,C1:C3))"
    sheet["D5"] = "=SUM(5:7)"
    book.save(path)

    manifest = OpenpyxlWorkbookReader().read_manifest(path)
    graph = RegexFormulaGraphBuilder().build(OpenpyxlInventoryExtractor().extract(path, manifest))
    assert {(edge.target, edge.relationship) for edge in graph.edges if edge.source == "cell:Grid!B2"} == {
        ("range:Grid!A4:A5", "reference_geometry"), ("range:Grid!A1:A1048576", "references"),
    }

    with closing(FormulaEvaluator(path)) as model:
        assert model.evaluate_cell("Grid", 1, 2) == 1_048_579
        assert model.evaluate_cell("Grid", 1, 4) == 20
        assert set(model.cells) == {"Grid!B1", "Grid!D1"}
        assert not model.edges
        assert model.evaluate_cell("Grid", 2, 2) == 3
        assert model.evaluate_cell("Grid", 3, 2) == 3
        assert {edge["prerequisite"] for edge in model.edges.values() if edge["consumer"] == "Grid!B2"} == {
            "Grid!A1", "Grid!A3", "Grid!A4", "Grid!A5",
        }
        assert model.evaluate_cell("Grid", 2, 4) == 2
        assert model.evaluate_cell("Grid", 3, 4) == 2
        assert model.cells["Grid!B1"]["geometry_reads"] == ["Grid!B1:B3", "Grid!A1:A1048576"]
        assert model.evaluate_cell("Grid", 4, 4) == 2
        assert model.evaluate_cell("Grid", 4, 2) == model.evaluate_cell("Grid", 5, 2) == 3
        assert model.evaluate_cell("Grid", 6, 2) == 2
        assert {edge["prerequisite"] for edge in model.edges.values() if edge["consumer"] == "Grid!B6"} == {"Grid!A1"}
        with pytest.raises(CalculationBlocked, match="Grid!D5"):
            model.evaluate_cell("Grid", 5, 4)
        assert len(model.workbook["Grid"]._cells) == 16

    targets = ["Grid!B1", "Grid!B2", "Grid!B3", "Grid!D1", "Grid!D2", "Grid!D3", "Grid!D4",
               "Grid!B4", "Grid!B5", "Grid!B6"]
    expected = dict(zip(targets, (1_048_579, 3, 3, 20, 2, 2, 2, 3, 3, 2), strict=True))
    values, trace = read_source(path, targets)
    assert values == expected
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    raw["Grid!A1048576"] = None
    plan, bindings = build_plan(trace, {f"x{i}": key for i, key in enumerate(raw)},
                               {f"y{i}": address for i, address in enumerate(targets)})
    programs = source_programs(trace)
    for edit, expected_count in ((99, 4), ("19", 3), (False, 3), ("#N/A", 3), (None, 3)):
        with closing(FormulaEvaluator(path)) as model:
            model.workbook["Grid"]["A1048576"] = edit
            assert model.evaluate_cell("Grid", 2, 2) == expected_count
        override = {"excel_error": edit} if edit == "#N/A" else edit
        edited = {**raw, "Grid!A1048576": override}
        assert run_generated(plan, trace, programs, bindings, edited) == {
            **expected, "Grid!B2": expected_count, "Grid!D2": expected_count - 1, "Grid!D4": expected_count - 1,
        }
    assert run_generated(plan, trace, programs, bindings, {**raw, "Grid!A1": -1}) == {**expected, "Grid!B6": 3}


@pytest.mark.parametrize("typed", [False, True])
def test_count_scalar_results_and_literal_indirect_geometry_export(tmp_path, typed):
    path = tmp_path / "mixed.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Proof Grid"
    sheet["A1"] = True
    sheet["A2"] = 7
    sheet["A3"] = "=1/0"
    sheet["A5"] = '="025"'
    sheet["A6"] = "5:30 PM"
    sheet["F1"] = "=UNSUPPORTED()"
    formulas = [
        ("=COUNT(A:A)", 1),
        ("=COUNT(A:A,IF(TRUE,A1,A2))", 1),
        ("=COUNT(A:A,IFERROR(A1,0))", 2),
        ("=COUNT(A:A,IFERROR(A4,0))", 2),
        ("=COUNT(A:A,IFNA(A1,0))", 2),
        ("=COUNT(A:A,IFERROR(A5,0))", 2),
        ('=COUNT(A:A,"5:30 PM")', 2),
        ("=COUNT(A:A,IF(TRUE,IFERROR(A1,0),A2))", 2),
        ('=ROWS(INDIRECT("F1:F4"))', 4),
    ]
    expected = {}
    for row, (formula, count) in enumerate(formulas, 1):
        cell = sheet.cell(row, 4, formula)
        expected[f"{sheet.title}!{cell.coordinate}"] = count
    targets = list(expected)
    book.save(path)

    values, trace = read_source(path, targets)
    assert values == expected
    assert all(edge["consumer"] != targets[-1] for edge in trace["edges"])
    assert "Proof Grid!F1" not in {cell["address"] for cell in trace["cells"]}
    assert next(cell for cell in trace["cells"] if cell["address"] == targets[-1])["geometry_reads"] == [
        "Proof Grid!F1:F4",
    ]
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    outputs = [cell["address"] for cell in trace["cells"] if cell["role"] == "calculated_formula"]
    plan, _ = build_plan(trace, {f"x{i}": key for i, key in enumerate(raw)},
                         {f"y{i}": address for i, address in enumerate(outputs)})
    result = run_standalone(path, plan, trace, source_programs(trace) if typed else None, raw, targets, "base", tmp_path)
    cells = {key.casefold(): value for key, value in result["cells"].items()}
    assert {key: cells[key.casefold()] for key in targets} == expected


@pytest.mark.parametrize("typed", [False, True])
def test_approved_static_name_geometry_exports_without_reading_values(tmp_path, typed):
    path = tmp_path / "names.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Input Grid"
    book.defined_names.add(DefinedName("NumericColumn", attr_text="'Input Grid'!$J:$J"))
    sheet.defined_names.add(DefinedName("SelfDimensions", attr_text="'Input Grid'!$B$1:$B$4"))
    sheet["B1"] = "=ROWS(SelfDimensions)"
    sheet["B2"] = "=ROWS(NumericColumn)"
    sheet["B3"] = "=ROWS(ApprovedCell)"
    sheet["J2"] = "=UNSUPPORTED()"
    sheet["J3"] = "#N/A"
    book.defined_names.add(DefinedName("ApprovedCell", attr_text="'Input Grid'!$J$3"))
    book.save(path)

    targets = ["Input Grid!B1", "Input Grid!B2", "Input Grid!B3"]
    expected = dict(zip(targets, (4, 1_048_576, 1), strict=True))
    values, trace = read_source(path, targets)
    assert values == expected
    assert not trace["edges"]
    assert {cell["address"] for cell in trace["cells"]} == set(targets)
    plan, _ = build_plan(trace, {"approved_cell": "Input Grid!J3"},
                         dict(zip(("finite", "whole", "scalar"), targets, strict=True)))
    plan["reference_resolution"] = {"named_references": [
        {"name": "NumericColumn", "kind": "range", "scope": "workbook", "source_ref": "Input Grid!$J:$J"},
        {"name": "SelfDimensions", "kind": "range", "scope": "Input Grid", "source_ref": "Input Grid!$B$1:$B$4"},
        {"name": "ApprovedCell", "kind": "scalar", "source_ref": "Input Grid!J3", "variable_id": "approved_cell"},
    ]}
    raw = {"Input Grid!J3": {"excel_error": "#N/A"}}
    result = run_standalone(path, plan, trace, source_programs(trace) if typed else None, raw, targets, "base", tmp_path)
    assert result["cells"] == {"input grid!B1": 4, "input grid!B2": 1_048_576, "input grid!B3": 1}


@pytest.mark.parametrize("title,name,first,totals", [
    ("Item Data", "Warehouse_2026", "G13", True),
    ("Owner's Inputs", "ClaimsLedger", "J5", False),
])
def test_table_columns_compile_and_replay_without_workbook(tmp_path, title, name, first, totals):
    path = tmp_path / "table.xlsx"
    book = Workbook()
    report = book.active
    report.title = "Report"
    table_sheet = book.create_sheet(title)
    top = table_sheet[first].row
    left = table_sheet[first].column
    header = "Item count"
    for row, values in enumerate(((header, "Net rate"), (2, 5), (None, 100), (4, 7)), top):
        for col, value in enumerate(values, left):
            table_sheet.cell(row, col, value)
    if totals:
        table_sheet.cell(top + 4, left, 300)
        table_sheet.cell(top + 4, left + 1, 400)
    end = table_sheet.cell(top + 3 + totals, left + 1).coordinate
    table_sheet.add_table(Table(displayName=name, ref=f"{first}:{end}", totalsRowCount=1 if totals else None))
    report["B1"] = f"=SUM({name.lower()}[{header.upper()}])"
    report["B2"] = f"=SUMPRODUCT({name}[{header}],{name}[Net rate])"
    report["B3"] = f"=ROWS({name}[{header}])"
    report["B4"] = f"=SUM({name}[Missing])"
    report["B5"] = f"=SUM({name}[[#Headers],[{header}]])"
    book.save(path)

    targets = [f"Report!B{i}" for i in (1, 2, 3)]
    expected = dict(zip(targets, (6, 38, 3), strict=True))
    values, trace = read_source(path, targets)
    assert values == expected
    participating_raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    plan, bindings = build_plan(trace, {f"x{i}": key for i, key in enumerate(participating_raw)},
                               {f"y{i}": address for i, address in enumerate(targets)})
    programs = source_programs(trace)
    first_value = f"{title}!{table_sheet.cell(top + 1, left).coordinate}"
    edited = {**participating_raw, first_value: 3}
    for raw, comparison in ((participating_raw, expected),
                            (edited, dict(zip(targets, (7, 43, 3), strict=True))),
                            (participating_raw, expected)):
        assert run_generated(plan, trace, programs, bindings, raw) == comparison

    assert run_generated(plan, trace, None, bindings, edited) == dict(zip(targets, (7, 43, 3), strict=True))

    with closing(FormulaEvaluator(path)) as model:
        for row, operand in ((4, f"{name}[Missing]"), (5, f"{name}[[#Headers],[{header}]]")):
            with pytest.raises(CalculationBlocked, match=f"Report!B{row}") as error:
                model.evaluate_cell("Report", row, 2)
            assert operand in str(error.value)

    standalone = run_standalone(path, plan, trace, programs, participating_raw, targets, "base", tmp_path)
    assert {key.casefold(): value for key, value in standalone["cells"].items()} == {
        key.casefold(): value for key, value in expected.items()
    }


@pytest.mark.parametrize("typed", [False, True])
def test_finite_count_indirect_and_array_error_replacement(tmp_path, typed):
    path = tmp_path / "range.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "Input Grid"
    sheet["A2"] = 7
    sheet["E2"], sheet["E3"], sheet["E4"] = 4, "#N/A", 8
    sheet["F2"], sheet["F3"] = "#DIV/0!", True
    formulas = [
        ('=COUNT(A:A,INDIRECT("E2:E4"))', 3),
        ('=COUNT(A:A,INDIRECT("F3"))', 1),
        ("=COUNT(A:A,IFERROR(E2:E4,0))", 4),
        ("=COUNT(A:A,IFNA(E2:E4,0))", 4),
        ('=COUNT(A:A,IFERROR(E2:E4,"12"))', 3),
        ("=COUNT(A:A,IFNA(E2:E4,TRUE))", 3),
        ("=COUNT(A:A,IFNA(F2:F4,TRUE))", 2),
        ("=COUNT(A:A,IFERROR(F2:F4,0))", 3),
    ]
    expected = {}
    for row, (formula, result) in enumerate(formulas, 1):
        cell = sheet.cell(row, 4, formula)
        expected[f"{sheet.title}!{cell.coordinate}"] = result
    targets = list(expected)
    book.save(path)

    values, trace = read_source(path, targets)
    assert values == expected
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    plan, _ = build_plan(trace, {f"x{i}": key for i, key in enumerate(raw)},
                         {f"y{i}": address for i, address in enumerate(targets)})
    result = run_standalone(path, plan, trace, source_programs(trace) if typed else None, raw, targets, "base", tmp_path)
    assert {key.casefold(): value for key, value in result["cells"].items()} == {
        key.casefold(): value for key, value in expected.items()
    }


@pytest.mark.parametrize(("insert_placeholder", "totals"), [(False, False), (True, True)])
def test_single_table_row_blank_and_insert_placeholder(tmp_path, insert_placeholder, totals):
    path = tmp_path / "single.xlsx"
    book = Workbook()
    report = book.active
    report.title = "Report"
    sheet = book.create_sheet("Order Data")
    sheet["G13"], sheet["H13"], sheet["H14"] = "Net price", "Item count", 2
    if totals:
        sheet["G15"], sheet["H15"] = 90, 100
    sheet.add_table(Table(displayName="Orders", ref=f"G13:H{14 + totals}", insertRow=insert_placeholder,
                          totalsRowCount=int(totals)))
    formulas = [
        ("=SUM(Orders[Net price])", 0),
        ("=COUNT(Orders[Net price])", 0),
        ("=ROWS(Orders[Net price])", 1),
        ("=SUMPRODUCT(Orders[Net price],Orders[Item count])", {"excel_error": "#VALUE!"}),
    ]
    expected = {}
    for row, (formula, result) in enumerate(formulas, 1):
        cell = report.cell(row, 2, formula)
        expected[f"{report.title}!{cell.coordinate}"] = result
    targets = list(expected)
    book.save(path)

    values, trace = read_source(path, targets)
    assert {key: _json_value(value) for key, value in values.items()} == expected
    raw = {cell["address"]: cell["value"] for cell in trace["cells"] if cell["role"] == "source_value"}
    if insert_placeholder:
        assert raw == {}
        assert not trace["edges"]
    else:
        assert raw == {"Order Data!G14": None, "Order Data!H14": 2}
        assert any(item["prerequisite"] == "Order Data!G14" for item in trace["edges"])
    plan, bindings = build_plan(trace, {f"x{i}": key for i, key in enumerate(raw)},
                                {f"y{i}": address for i, address in enumerate(targets)})
    programs = source_programs(trace)
    if not insert_placeholder:
        edited = {**raw, "Order Data!G14": 5}
        assert run_generated(plan, trace, programs, bindings, edited) == dict(zip(targets, (5, 1, 1, 10), strict=True))
        as_text = {**raw, "Order Data!G14": "5"}
        assert run_generated(plan, trace, programs, bindings, as_text) == dict(zip(targets, (0, 0, 1, 0), strict=True))
        assert run_generated(plan, trace, programs, bindings, raw)[targets[-1]].code == "#VALUE!"
    result = run_standalone(path, plan, trace, programs, raw, targets, "base", tmp_path)
    assert {key.casefold(): value for key, value in result["cells"].items()} == {
        key.casefold(): value for key, value in expected.items()
    }
