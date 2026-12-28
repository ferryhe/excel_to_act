from contextlib import closing

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
import pytest

from excel_parity_support import build_plan, read_source, run_generated, run_standalone, source_programs, standalone_plan
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator, _json_value
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step5 import supplement


def replay(path, expected, typed):
    targets = list(expected)
    results, trace = read_source(path, targets, complete_arrays=True)
    assert {k: _json_value(v) for k, v in results.items()} == expected
    raw = {row["address"]: row["value"] for row in trace["cells"] if row["role"] == "source_value"}
    plan, bindings = build_plan(trace, {f"x{i}": k for i, k in enumerate(raw)},
                                {f"y{i}": k for i, k in enumerate(targets)})
    programs = source_programs(trace) if typed else None
    result = run_standalone(path, plan, trace, programs, raw, targets, "base", path.parent)
    assert result["status"] == "pass" and result["formula_count"] == len(expected)
    assert {k.upper(): v for k, v in result["cells"].items()} == {k.upper(): v for k, v in expected.items()}
    return trace, raw, plan, bindings, programs


@pytest.mark.parametrize("typed", [False, True])
def test_shifted_ranked_offsets_sumif_anchors_and_edited_group(tmp_path, typed):
    path = tmp_path / "payments.xlsx"
    book = Workbook()
    data = book.active
    data.title = "East wing"
    for row, items in enumerate([("A", 40, 13), ("B", 30, 97), ("A", 5, 15), ("A", 20, 23)], 7):
        for col, item in enumerate(items, 4):
            data.cell(row, col, item)
    for col in range(8, 11):
        data.cell(4, col, col - 7)
        data.cell(5, col, col - 4)
    data["E6"] = data["Z99"] = "=UNSUPPORTED()"
    sheet = book.create_sheet("Payout")
    mask = """('East wing'!$D$7:$D$10="A")*('East wing'!$E$7:$E$10>=20)"""
    positions = "ROW('East wing'!$E$7:$E$10)-ROW('East wing'!$E$6)"
    num = {"excel_error": "#NUM!"}
    expected = {}
    for r, (position, factor, amount) in enumerate([(1, 13, 520), (4, 23, 460), (num, "", "")], 12):
        sheet[f"C{r}"] = ArrayFormula(f"C{r}", f"=SMALL(IF({mask},{positions}),ROWS($A$12:A{r}))")
        sheet[f"D{r}"] = f'''=IF(ISNUMBER(C{r}),INDEX('East wing'!F7:F10,C{r}),"")'''
        sheet[f"E{r}"] = f'''=IF(OR(D{r}="",'East wing'!H4=""),"",OFFSET('East wing'!$E$6,C{r},0)*D{r})'''
        expected.update({f"Payout!C{r}": position, f"Payout!D{r}": factor, f"Payout!E{r}": amount})
    cases = [
        ("=AVERAGE(E12:E14)", 490), ("=AVERAGE(E14)", {"excel_error": "#DIV/0!"}),
        (ArrayFormula("G14", f"=LARGE(IF({mask},'East wing'!E7:E10),2)"), 20),
        ("""=SUMIF('East wing'!D7:D10,"A",'East wing'!F7)""", 51),
        ("""=SUMIF('East wing'!H4:J4,"<=2",'East wing'!H5)""", 9),
        ("""=SUMIF('East wing'!E7:E10,">20")""", 70),
        ("=ROW()", 18), ("=IF(FALSE,'East wing'!Z99,7)", 7), ("=IF(TRUE,H4,22)", 0),
        ('=IF("oops",1,2)', {"excel_error": "#VALUE!"}), ("=IF(FALSE,1,)", 0),
    ]
    for row, (formula, value) in enumerate(cases, 12):
        sheet[f"G{row}"] = formula
        expected[f"Payout!G{row}"] = value
    book.save(path)
    trace, raw, plan, bindings, programs = replay(path, expected, typed)
    assert {"East wing!E6", "East wing!Z99", "Payout!A12"}.isdisjoint(c["address"] for c in trace["cells"])
    assert [r["selected_range"] for r in trace["dynamic_ranges"] if r["function"] == "SUMIF"] == [
        "East wing!F7:F10", "East wing!H5:J5"]
    edited = run_generated(plan, trace, programs, bindings, {**raw, "East wing!D7": "B"})
    assert edited["Payout!C12"] == 4 and edited["Payout!C13"] == runtime.ExcelError("#NUM!")
    assert edited["Payout!E13"] == "" and edited["Payout!G12"] == 460
    assert edited["Payout!G14"] == runtime.ExcelError("#NUM!") and edited["Payout!G15"] == 38


@pytest.mark.parametrize("typed", [False, True])
def test_return_rates_rounding_and_error_kinds(tmp_path, typed):
    path = tmp_path / "flows.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["B3"], sheet["C3"], sheet["D3"] = -100, "=1/0", 110
    sheet["B4"], sheet["C4"], sheet["D4"] = 43000, 43100, 43365
    expected = {"Sheet!C3": {"excel_error": "#DIV/0!"}}
    cases = [
        ("IRR({-100,0,121})", pytest.approx(0.1)), ('IRR({-100,"5",TRUE,110})', pytest.approx(0.1)),
        ("IRR({-100,230,-132},0.25)", pytest.approx(0.2)), ("IRR({-100,1})", pytest.approx(-0.99)),
        ("IRR({1,2,3})", "#NUM!"), ("IRR(B3:D3)", "#VALUE!"),
        ("ROUND(XIRR(B3:D3,B4:D4),6)", "#DIV/0!"), ("XIRR({-100,5,110},B4:D4)", pytest.approx(0.1555330813)),
        ("ROUND(XIRR({-100,5,110},B4:D4),6)", 0.155533), ("XIRR({1,2,3},B4:D4)", "#NUM!"),
        ("XIRR({-100,110},B4:D4)", "#NUM!"), ("XIRR({-100,110},{1,1})", "#NUM!"),
        ("XIRR({-100,50},{1,366})", pytest.approx(-0.5)), ("XIRR({-100,110},{1,366},-0.1)", "#NUM!"),
        ("XIRR({-100,220,-120},{43000,43365,43730})", pytest.approx(0.199999994, abs=1e-9)),
        ("ROUND(XIRR({-100,220,-120},{1,366,731},0.01),5)", 0.2),
        ("ROUND(XIRR({100,-220,120},{1,366,731},0.25),5)", 0.2),
        ("ROUND(XIRR({-100,220,-120},{1,366,731},2),5)", 0.2),
        ("XIRR({-100,220,-120},{1,366,731},-0.1)", "#NUM!"),
        ("ROUND(XIRR({-100,100},{1,366}),5)", 0),
        ("XIRR({0,-100,90},{43000,43365,43730})", pytest.approx(2.9802322387695314e-9, abs=1e-18)),
        ("XIRR({0,100,-110},{1,366,731},0.25)", pytest.approx(3.725290298461914e-9, abs=1e-18)),
        ("XIRR({0,-100,90},{1,366,731},-0.1)", "#NUM!"), ("XIRR({0,100,90},{1,366,731})", "#NUM!"),
        ("ROUND(XIRR({0,-1000,178,207,146,1075},{45292,45674,46056,46398,46780,47122}),6)", 0),
        ("ROUND(XIRR({0,-2000,178,207,146,1075},{45292,45674,46056,46398,46780,47122}),6)", 0),
        ("ROUND(-2.5,0)", -3), ("ROUND(1.005,2)", 1.01), ("ROUND(15,-1)", 20),
        ("SMALL({1,2,3},0)", "#NUM!"), ("LARGE({1,2,3},1.1)", 2), ("SMALL({1,#N/A,3},1)", "#N/A"),
    ]
    for row, (formula, value) in enumerate(cases, 7):
        sheet[f"H{row}"] = "=" + formula
        expected[f"Sheet!H{row}"] = {"excel_error": value} if isinstance(value, str) else value
    book.save(path)
    replay(path, expected, typed)


@pytest.mark.parametrize("typed", [False, True])
def test_array_if_uses_unselected_dimensions_without_reading_cells_or_recording_hits(tmp_path, typed):
    path = tmp_path / "dimensions.xlsx"
    book = Workbook()
    sheet = book.active
    sheet["A1"] = sheet["A2"] = sheet["E1"] = sheet["F1"] = False
    sheet["C1"] = sheet["C2"] = True
    sheet["B1"], sheet["B2"], sheet["B3"] = 40, 70, 90
    sheet["D1"] = sheet["E2"] = "=SIN(1)"
    book.defined_names.add(DefinedName("Amounts", attr_text="Sheet!$B$1:$B$3"))
    cases = [
        ("IF(A1:A2,B1:B3,4)", 2), ("IF(A1:A2,B1:B3,4)", 3), ("IF(C1:C2,4,B1:B3)", 3),
        ("IF(A1:A2,Amounts,4)", 2), ("IF(A1:A2,{1;2;3},4)", 2), ("IF(A1:A2,OFFSET(B1,D1,0,3),4)", 2),
        ("IF(A1:A2,IF(TRUE,B1:B3,0),4)", 2), ("IF(E1:F1,E2:G2,4)", 2),
    ]
    expected = {}
    for row, (expression, rank) in enumerate(cases, 1):
        address = f"K{row}"
        sheet[address] = ArrayFormula(address, f"=SMALL({expression},{rank})")
        expected["Sheet!" + address] = {"excel_error": "#N/A"}
    sheet["K9"] = ArrayFormula("K9", "=SMALL(IF(A1:A2,B1:B2,4),2)")
    sheet["K10"] = ArrayFormula("K10", "=LARGE(IF(A1:A2,E2:G2,4),3)")
    expected.update({"Sheet!K9": 4, "Sheet!K10": 4})
    book.save(path)
    targets = list(expected)
    results, trace = read_source(path, targets, complete_arrays=True)
    assert {k: _json_value(v) for k, v in results.items()} == expected
    assert [event["selected_argument"] for event in trace["branches"]] == [2, 2, 1, 2, 2, 2, 2, 2, 2, 2]
    raw = {row["address"]: row["value"] for row in trace["cells"] if row["role"] == "source_value"}
    assert set(raw) == {"Sheet!A1", "Sheet!A2", "Sheet!C1", "Sheet!C2", "Sheet!E1", "Sheet!F1"}
    assert not trace["dynamic_ranges"]
    programs = source_programs(trace) if typed else None
    result = run_standalone(path, standalone_plan(trace, raw), trace, programs, raw, targets, "base", tmp_path)
    assert {k.upper(): v for k, v in result["cells"].items()} == {k.upper(): v for k, v in expected.items()}


def test_array_if_consumes_only_selected_arms_and_replays_both_masks(tmp_path):
    path = tmp_path / "decisions.xlsx"
    book = Workbook()
    sheet = book.active
    formula = "=SMALL(IF({TRUE;FALSE;TRUE},IF(TRUE,{4;#N/A;12},1/0),IF(FALSE,1/0,{99;8;99})),2)"
    sheet["C1"] = ArrayFormula("C1", formula)
    book.save(path)
    with closing(FormulaEvaluator(path, track_branch_sites=True)) as evaluator:
        assert evaluator.evaluate_cell("Sheet", 1, 3) == 8
        decisions = supplement._branches(evaluator.cells.values(), evaluator.branches)
    assert decisions == {("Sheet!C1", "1:if", "1"), ("Sheet!C1", "1:if", "2"),
                         ("Sheet!C1", "2:if", "1"), ("Sheet!C1", "3:if", "2")}
    hits = {}
    assert runtime.excel_if(lambda: [[True], [False]], lambda: [[4], [runtime.ExcelError("#N/A")]],
                            lambda: 8, hits=hits, site="mixed") == [[4], [8]]
    assert runtime.excel_if(lambda: [[False], [False]], lambda: 1/0, lambda: 8) == [[8], [8]]
    assert hits == {"mixed": 3}


@pytest.mark.parametrize("start,typed", [(1, True), (9, False)])
def test_array_if_reads_selected_range_coordinates_only(tmp_path, start, typed):
    path = tmp_path / "masked.xlsx"
    book = Workbook()
    sheet = book.active
    for row, items in enumerate([(100, "Include", "=SIN(1)"), ("=SIN(1)", "Exclude", 15),
                                 (170, "Include", "=SIN(1)")], start):
        for col, item in enumerate(items, 3):
            sheet.cell(row, col, item)
    end = start + 2
    condition = f'D{start}:D{end}="Include"'
    sheet["B6"] = ArrayFormula("B6", f"=SMALL(IF({condition},C{start}:C{end}),2)")
    sheet["B7"] = ArrayFormula("B7", f"=LARGE(IF({condition},C{start}:C{end},E{start}:E{end}),3)")
    book.save(path)
    expected = {"Sheet!B6": 170, "Sheet!B7": 15}
    with closing(FormulaEvaluator(path)) as evaluator:
        evaluator.workbook.active[f"D{start + 1}"] = "Include"
        with pytest.raises(CalculationBlocked, match="unsupported active function SIN"):
            evaluator.evaluate_cell("Sheet", 6, 2)
    trace, raw, plan, bindings, programs = replay(path, expected, typed)
    first, last, other = f"Sheet!C{start}", f"Sheet!C{end}", f"Sheet!E{start + 1}"
    assert set(raw) == {first, last, other, *(f"Sheet!D{i}" for i in range(start, end + 1))}
    shared = {first, last, f"Sheet!D{start}:D{end}"}
    assert [(event["formula_cell"], event["selected_argument"]) for event in trace["branches"]] == [
        ("Sheet!B6", 3), ("Sheet!B7", 3)]
    for owner, reads in [("Sheet!B6", shared), ("Sheet!B7", shared | {other})]:
        assert {e["prerequisite"] for e in trace["edges"] if e["consumer"] == owner} == reads
    for change, values in [({last: 120, other: 25}, {"Sheet!B6": 120, "Sheet!B7": 25}), ({}, expected)]:
        assert run_generated(plan, trace, programs, bindings, raw | change) == values
    with pytest.raises(runtime.CalculationBlocked, match="worksheet coordinate is missing"):
        run_generated(plan, trace, programs, bindings, raw | {f"Sheet!D{start + 1}": "Include"})


@pytest.mark.parametrize("selected,middle,typed", [(False, 6, True), (False, "=SIN(1)", False),
                                                    (True, 6, False), (True, "#DIV/0!", True)])
def test_named_sumif_anchor_and_masked_reference_arms(tmp_path, selected, middle, typed):
    path = tmp_path / "names.xlsx"
    book = Workbook()
    sheet = book.active
    for items in [(1, True, 4, 1, 0), (2, selected, middle, 2), (10, True, 9, 20)]:
        sheet.append(items)
    for name, area in [("Amount", "$D$1"), ("DataName", "$C$1:$C$3"), ("Anchor", "$C$1")]:
        book.defined_names.add(DefinedName(name, attr_text="Sheet!" + area))
    sheet["K1"] = f'=SUMIF(A1:A3,">{0 if selected else 1}",Amount)'
    expected = {"Sheet!K1": 23 if selected else 22}
    for row, arm in enumerate(["DataName", "OFFSET(C1,E1,0,3)", "OFFSET(C1,0,0,3)", "OFFSET(Anchor,E1,0,3)"], 2):
        address = f"K{row}"
        sheet[address] = ArrayFormula(address, f"=SMALL(IF(B1:B3,{arm}),2)")
        expected["Sheet!" + address] = ({"excel_error": middle} if middle == "#DIV/0!" else 6) if selected else 9
    book.save(path)
    if middle == "=SIN(1)":
        with closing(FormulaEvaluator(path)) as evaluator:
            evaluator.workbook.active["B2"] = True
            with pytest.raises(CalculationBlocked, match="unsupported active function SIN"):
                evaluator.evaluate_cell("Sheet", 2, 11)
    targets = list(expected)
    results, trace = read_source(path, targets, complete_arrays=True)
    assert {k: _json_value(v) for k, v in results.items()} == expected
    raw = {row["address"]: row["value"] for row in trace["cells"] if row["role"] == "source_value"}
    assert ("Sheet!C2" in raw) == ("Sheet!D1" in raw) == selected
    for target in targets[1:]:
        reads = {e["prerequisite"] for e in trace["edges"] if e["consumer"] == target}
        assert {"Sheet!C1", "Sheet!C3"} <= reads and ("Sheet!C2" in reads) == selected
    plan = standalone_plan(trace, raw)
    programs = source_programs(trace) if typed else None
    if typed:
        name = "Amount" if selected else "DataName"
        declaration = next(item for item in plan["reference_resolution"]["named_references"] if item["name"] == name)
        original = declaration["source_ref"]
        declaration["source_ref"] = "Sheet!H1" if selected else "Sheet!H1:H3"
        with pytest.raises(CalculationBlocked, match=f"named reference differs from current source: {name}"):
            run_standalone(path, plan, trace, programs, raw, targets, "stale", tmp_path)
        declaration["source_ref"] = original
    result = run_standalone(path, plan, trace, programs, raw, targets, "base", tmp_path)
    assert {k.upper(): v for k, v in result["cells"].items()} == {k.upper(): v for k, v in expected.items()}
