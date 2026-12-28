from datetime import datetime

from openpyxl import Workbook
from openpyxl.utils import quote_sheetname
from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, to_excel
import pytest

from excel_parity_support import build_plan, read_source, run_standalone, source_programs


@pytest.mark.parametrize(("data_name", "main_name", "top", "left", "horizontal"), [
    ("Shaded ' data", "Pricing model", 7, 3, False),
    ("Tier rates", "Rules ' results", 19, 10, True),
])
def test_index_and_array_product_standalone(tmp_path, data_name, main_name, top, left, horizontal):
    book = Workbook()
    output = book.active
    output.title = main_name
    data = book.create_sheet(data_name)

    def local(row, col):
        r, c = (col, row) if horizontal else (row, col)
        return f"{get_column_letter(left + c)}{top + r}"

    def span(col):
        return f"{local(0, col)}:{local(2, col)}"

    def ref(col):
        return f"{quote_sheetname(data_name)}!{span(col)}"

    for row, items in enumerate((("Alfa", 37, 6), ("Beta", 91, 0), ("Delta", 43, 9))):
        for col, value in enumerate(items):
            data[local(row, col)] = value
    data[local(0, 3)], data[local(2, 3)] = 1, 3
    output["B5"] = "Beta"
    blank = f"INDEX({ref(3)},{'1,2' if horizontal else '2'})"
    direction = f'1,MATCH($B$5,{ref(0)},0)' if horizontal else f'MATCH($B$5,{ref(0)},0)'
    equations = {
        "cycled": ('INDEX({-7,12,20,31},MOD(-5,4)+1)', 31),
        "column": ('INDEX({4;6;10;14},3)', 10),
        "matrix": ('INDEX({4,6;10,14},2,1)', 10),
        "omitted": ('SUM(INDEX({4,6;10,14},,2))', 20),
        "bounds": ('INDEX({4,6,10,14},7)', {"excel_error": "#REF!"}),
        "negative": ('INDEX({4,6,10,14},-0.5)', {"excel_error": "#VALUE!"}),
        "zero": ('MOD(3,0)', {"excel_error": "#DIV/0!"}),
        "sign": ('MOD(9,-4)', -3),
        "lookup": (f'INDEX({ref(1)},{direction})', 91),
        "product": (f'SUMPRODUCT({ref(1)},--ISNUMBER(MATCH({ref(0)},{{"ALFA","Delta"}},0)),'
                    f'--({ref(2)}>=6))', 80),
        "row_compare": ('SUMPRODUCT(--({3;6}={3,6}))', 2),
        "bad_shape": ('SUMPRODUCT({1,2,4},{1;2;4})', {"excel_error": "#VALUE!"}),
        "typed_lookup": ('MATCH(1,{"1",TRUE,#N/A,1},0)', 4),
        "wildcard": ('MATCH("a*",{"zero","abcd"},0)', 2),
        "utf16_wildcard": ('MATCH("?",{"😀","b"},0)', 2),
        "typed_test": ('ISNUMBER(INDEX({7,#N/A,9},2))', False),
        "blank_if": (f'IF(TRUE,{blank},1/0)', 0),
        "blank_iferror": (f'IFERROR({blank},99)', 0),
        "blank_isnumber": (f'ISNUMBER({blank})', False),
        "typed_error": ('SUMPRODUCT(--({3,2,#N/A}>1))', {"excel_error": "#N/A"}),
        "lazy": ('IF(TRUE,23,1/0)', 23),
    }
    outputs, expected = {}, {}
    for row, (name, (formula, value)) in enumerate(equations.items(), 5):
        output[f"H{row}"] = "=" + formula
        outputs[name] = f"{main_name}!H{row}"
        expected[outputs[name]] = value

    path = tmp_path / "inputs.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, outputs.values())
    observed = {cell["address"]: cell["value"] for cell in trace["cells"]}
    assert {addr: observed[addr] for addr in expected} == expected
    reads = {edge["prerequisite"] for edge in trace["edges"] if edge["consumer"] == outputs["lookup"]}
    assert reads == {f"{main_name}!B5", f"{data_name}!{span(0)}", f"{data_name}!{local(1, 1)}"}

    raw_extents = {"key": f"{main_name}!B5"}
    raw_extents.update({name: f"{data_name}!{span(col)}"
                        for col, name in enumerate(("keys", "weights", "rank", "blanks"))})
    plan, _ = build_plan(trace, raw_extents, outputs)
    raw = {item["address"]: item["value"] for item in trace["cells"] if item["role"] == "source_value"}
    result = run_standalone(path, plan, trace, source_programs(trace), raw, outputs.values(),
                            "conditional-array-formulas", tmp_path)
    assert result["targets"] == expected


@pytest.mark.parametrize("epoch", [CALENDAR_WINDOWS_1900, CALENDAR_MAC_1904])
def test_array_operations_use_the_source_date_system(tmp_path, epoch):
    book = Workbook()
    book.epoch = epoch
    sheet = book.active
    sheet.title = "Lease start"
    source_dates = [datetime(2026, 9, day) for day in (1, 2, 4)]
    for row, (date_value, weight) in enumerate(zip(source_dates, (4, 5, 6), strict=True), 3):
        sheet.cell(row, 1, date_value)
        sheet.cell(row, 2, to_excel(date_value, epoch))
        sheet.cell(row, 3, weight)
        sheet.cell(row, 4, str(int(to_excel(date_value, epoch))))
    formulas = {
        "G3": "=SUMPRODUCT(--(A3:A5>=B4),C3:C5)",
        "G4": "=SUMPRODUCT(--(B3:B5>=A4),C3:C5)",
        "G5": "=SUMPRODUCT(--(A3:A5=B4),C3:C5)",
        "G6": "=SUMPRODUCT(C3:C5,--ISNUMBER(MATCH(A3:A5,B3:B5,0)))",
        "G7": "=SUMPRODUCT(C3:C5,--ISNUMBER(MATCH(B3:B5,A3:A5,0)))",
        "G8": "=SUMPRODUCT(C3:C5,--ISNUMBER(MATCH(A3:A5,A3:A5,0)))",
        "G9": "=SUMPRODUCT(C3:C5,--ISNUMBER(MATCH(A3:A5,D3:D5,0)))",
        "G10": "=SUMPRODUCT(C3:C5,--ISNUMBER(MATCH(D3:D5,A3:A5,0)))",
    }
    outputs = {f"result_{i}": f"Lease start!{cell}" for i, cell in enumerate(formulas)}
    for cell, formula in formulas.items():
        sheet[cell] = formula
    path = tmp_path / "calendar.xlsx"
    book.save(path)
    book.close()

    actual, trace = read_source(path, outputs.values())
    expected = dict(zip(outputs.values(), (11, 11, 5, 15, 15, 15, 0, 0), strict=True))
    assert actual == expected
    raw_extents = dict(dates="Lease start!A3:A5", serials="Lease start!B3:B5",
                       weights="Lease start!C3:C5", text="Lease start!D3:D5")
    plan, _ = build_plan(trace, raw_extents, outputs)
    raw = {item["address"]: item["value"] for item in trace["cells"] if item["role"] == "source_value"}
    result = run_standalone(path, plan, trace, source_programs(trace), raw, outputs.values(), "date serials", tmp_path)
    assert result["targets"] == expected


@pytest.mark.parametrize("formulas", [
    [
        ("INDEX({10;20;30}*2,D2)", 40),
        ("INDEX({10;20;30}>15,D2)", True),
        ("INDEX(B1:B4>15,D2)", True),
        ("INDEX({10,20,30}*2,1,D2)", 40),
        ("INDEX(--ISNUMBER(MATCH({2;3;4},{2,4},0)),D2)", 0),
        ("IFERROR(INDEX({10;20;30}*2,D2),99)", 40),
        ("SUMPRODUCT(--ISNUMBER(MATCH(B1:B4,{10;20;30}/2,0)))", 1),
    ],
    [
        ("MATCH(20,INDEX({10;20;30},D2),0)", 1),
        ("MATCH(20,INDEX(B1:B4,D2),0)", 1),
        ("SUMPRODUCT(--ISNUMBER(MATCH(B1:B4,INDEX({10;20;30},1),0)))", 1),
        ("MATCH(10,10,0)", {"excel_error": "#N/A"}),
        ("MATCH(10,B1,0)", 1),
        ("MATCH(10,{10},0)", 1),
        ("INDEX({10;20;30},D2)", 20),
        ("MATCH(10,INDEX({#DIV/0!},1),0)", {"excel_error": "#DIV/0!"}),
        ("MATCH(10,IFERROR(INDEX({#DIV/0!},1),{10}),0)", 1),
        ("MATCH(10,IFERROR(INDEX({10},1),5),0)", {"excel_error": "#N/A"}),
        ("MATCH(10,IF(TRUE,INDEX({10},1),1/0),0)", {"excel_error": "#N/A"}),
    ],
    [
        ("MATCH(20,INDEX({10,20,30},D2),0)", {"excel_error": "#N/A"}),
        ("MATCH(20,INDEX({10;20;30},D2,1),0)", {"excel_error": "#N/A"}),
        ("MATCH(20,INDEX({10;20;30},D2,0),0)", 1),
        ("MATCH(20,INDEX({10;20;30},D2)+0,0)", 1),
        ("MATCH(20,INDEX({10,20,30},1,D2)+0,0)", {"excel_error": "#N/A"}),
        ("MATCH(20,IF(TRUE,INDEX({10;20;30},D2),1/0),0)", 1),
        ("MATCH(20,IFERROR(INDEX({10;20;30},D2),{20}),0)", 1),
        ("MATCH(20,IF(TRUE,INDEX(B1:B4,D2),1/0),0)", 1),
        ("MATCH(20,IFERROR(INDEX(B1:B4,D2),{20}),0)", {"excel_error": "#N/A"}),
        ("MATCH(20,IFERROR(#DIV/0!,B2),0)", {"excel_error": "#N/A"}),
        ("MATCH(20,IFNA(INDEX(B1:B4,D2),{20}),0)", {"excel_error": "#N/A"}),
        ("MATCH(20,IFNA(INDEX({10;20;30},D2),{20}),0)", 1),
        ("MATCH(10,INDEX({10},0),0)", 1),
        ("MATCH(10,INDEX({10},1,0),0)", 1),
        ("SUMPRODUCT(--ISNUMBER(MATCH(B1:B4,INDEX({10},1),0)))", 0),
        ("MATCH(10,INDEX({10;#DIV/0!;30},2),0)", {"excel_error": "#N/A"}),
        ("MATCH(10,IFERROR(INDEX({10;#DIV/0!;30},2),{10}),0)", 1),
        ("MATCH(10,IFERROR(INDEX({10;#DIV/0!;30},2),10),0)", 1),
        ("MATCH(20,IFNA(INDEX({10;#N/A;30},2),20),0)", 1),
        ("SUMPRODUCT(B1:B4,--ISNUMBER(MATCH(B1:B4,INDEX({10},1),0)))", 0),
        ("SUMPRODUCT(--MATCH({#DIV/0!;20},10,0))", {"excel_error": "#DIV/0!"}),
        ("MATCH(#DIV/0!,10,0)", {"excel_error": "#DIV/0!"}),
    ],
    [
        ("SUMPRODUCT(--(D3:D3=TRUE))", 0),
        ("SUMPRODUCT(--(C1:C1>=1))", 1),
        ("SUMPRODUCT(--(C1:C1<D3))", 0),
        ("SUMPRODUCT(--(D3:D4=TRUE))", 0),
        ("SUMPRODUCT(--(C1:C2>=1))", 2),
        ("SUMPRODUCT(--({1}=TRUE))", 0),
        ('SUMPRODUCT(--({"10"}>=1))', 1),
        ("SUMPRODUCT(--(1=TRUE))", 0),
        ('IF(C1="10",7,1/0)', 7),
    ],
    [
        ("MOD(1,0.1)*10+1", 1.9999999999999996),
        ("INDEX({10,20,30},MOD(1,0.1)*10+1)", 20),
        ("INDEX({10,20,30},1.999)", 10),
        ("INDEX({10,20,30},2-2.3852E-7)", 20),
        ("INDEX({10,20,30},2-2.3855E-7)", 10),
        ("INDEX({10;20;30;40},4-2E-7)", 40),
        ("INDEX({10,20,30},4-1E-8)", {"excel_error": "#REF!"}),
        ("SUM(INDEX({10;20;30;40},-1.192E-7))", 100),
        ("SUM(INDEX({10;20;30;40},-1.193E-7))", {"excel_error": "#VALUE!"}),
        ("INDEX({10,20,30},-0.5)", {"excel_error": "#VALUE!"}),
    ],
    [
        ("SUMPRODUCT(B1:B2,--ISNUMBER(MATCH({11;22},{11,22},D5)))", 30),
        ("SUMPRODUCT(B1:B2,--ISNUMBER(MATCH({11;22},{11,22},D6)))", 30),
        ("SUMPRODUCT(B1:B2,--ISNUMBER(MATCH({11;22},{11,22},D7)))", 0),
        ("SUMPRODUCT(B1:B2,--ISNUMBER(MATCH({11;22},{11,22},D8)))", 30),
        ("SUMPRODUCT(B1:B2,--ISNUMBER(MATCH({11;22},{11,22},D9)))", 30),
        ("MATCH(11,{11,22},D5)", 1),
        ("MATCH(11,{11,22},D7)", {"excel_error": "#VALUE!"}),
        ("MATCH(11,{11,22},#DIV/0!)", {"excel_error": "#DIV/0!"}),
        ('SUMPRODUCT(--ISNUMBER(MATCH({"11";"22"},{11,22},D5)))', 0),
        ('SUMPRODUCT(--ISNUMBER(MATCH({11;22},{"11","22"},D5)))', 0),
        ('SUMPRODUCT(--ISNUMBER(MATCH({TRUE;FALSE},{1,0},D5)))', 0),
    ],
], ids=["calculated-arrays", "one-item-lookup", "selection-origin", "singleton-comparison", "index-rounding", "text-mode"])
def test_index_match_composition_after_source_removal(tmp_path, formulas):
    book = Workbook()
    sheet = book.active
    sheet.title = "Renewals"
    for row, value in enumerate((10, 20, 30, 40), 1):
        sheet.cell(row, 2, value)
    sheet["D2"], sheet["D3"], sheet["D4"] = 2, 1, 2
    sheet["C1"], sheet["C2"] = "10", "20"
    for row, value in enumerate(("0", "0.0", "bad", 0, False), 5):
        sheet[f"D{row}"] = value
    outputs, expected = {}, {}
    for row, (formula, value) in enumerate(formulas, 1):
        sheet[f"G{row}"] = "=" + formula
        address = f"Renewals!G{row}"
        outputs[f"result_{row}"] = address
        expected[address] = value
    path = tmp_path / "array-composition.xlsx"
    book.save(path)
    book.close()
    _, trace = read_source(path, outputs.values())
    assert {item["address"]: item["value"] for item in trace["cells"]
            if item["role"] == "calculated_formula"} == expected

    raw = {item["address"]: item["value"] for item in trace["cells"] if item["role"] == "source_value"}
    inputs = {f"input_{i}": address for i, address in enumerate(raw)}
    plan, _ = build_plan(trace, inputs, outputs)
    generated = run_standalone(path, plan, trace, source_programs(trace), raw, outputs.values(),
                               "index-match-composition", tmp_path)
    assert generated["targets"] == expected
