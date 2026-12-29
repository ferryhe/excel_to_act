import json
from pathlib import Path
import sys
from types import SimpleNamespace
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.utils.cell import get_column_letter, quote_sheetname
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

from excel_parity_support import read_source, run_standalone, standalone_plan

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.samples24.benchmark import CACHE, CELL, FORMULA, matches, uncached
    from tools.research.samples24.quality import standalone
    from tools.research.samples24.reference import ROOT, original, sources
    from tools.research.samples24.summarize import report
finally:
    sys.path.pop(0)


def test_exact_types_and_missing_results():
    assert matches(0, 1e-10)
    assert matches("", "")
    assert not matches("", None)
    assert not matches(None, None)
    assert not matches(True, 1)
    assert not matches({"excel_error": "#N/A"}, "#N/A")


def test_native_project_error_counts_as_a_result():
    from excel_to_act.steps.step3.calculation import ExcelError
    from tools.research.samples24.benchmark import evaluate

    model = SimpleNamespace(evaluate_cell=lambda *args: ExcelError("#DIV/0!"))
    assert evaluate("project", model, None, ["Sheet!A1"], 1) == {"Sheet!A1": {"excel_error": "#DIV/0!"}}


@pytest.mark.parametrize("row,col,input_name,report_name,selector,selection,second,scale", [
    (4, 2, "Entries", "Report", "ChosenRow", 0, "Second", 2),
    (18, 7, "Owner's Entries", "Shifted Report", "MovedRow", 1, "Revised", 3),
    (18, 7, "Owner's Entries", "Shifted Report", "MovedRow", 1, "#N/A", 3),
], ids=["original", "moved-and-edited", "excel-error"])
def test_standalone_quality_maps_arrays_and_returns_scalar_offsets(tmp_path, row, col, input_name, report_name,
                                                             selector, selection, second, scale):
    book = Workbook()
    inputs = book.active
    inputs.title = input_name
    report = book.create_sheet(report_name)
    text, numbers, setting = (get_column_letter(col + i) for i in range(3))
    inputs[f"{text}{row}"] = "First"
    inputs[f"{text}{row + 1}"] = second
    for idx, amount in enumerate((9, 15, 25), row):
        inputs[f"{numbers}{idx}"] = amount
    inputs[f"{setting}{row}"] = selection
    sheet = quote_sheetname(input_name)
    book.defined_names.add(DefinedName(selector, attr_text=f"{sheet}!${setting}${row}"))
    base = f"{sheet}!{text}{row}"
    start = f"{sheet}!{numbers}{row}"
    nums = f"{start}:{numbers}{row + 2}"
    picked = {"excel_error": "#N/A"} if second == "#N/A" else second
    selected = picked if selection else "First"
    expected = {}
    for idx, (formula, result) in enumerate([
        (f"=OFFSET({base},{selector},0)", selected),
        (f"=OFFSET({base},1,0)", picked),
        (f'=IF(TRUE,IFERROR(OFFSET({base},{selector},0),"unavailable"),"unused")',
         "unavailable" if isinstance(selected, dict) else selected),
        (f"=SUM(OFFSET(OFFSET({start},0,0),1,0,2,1))", 40),
        (f'=COUNTIF(OFFSET({base},0,0),"First")', 1),
    ], row):
        report[f"{setting}{idx}"] = formula
        expected[f"{report_name}!{setting}{idx}"] = result
    report[f"{numbers}{row}"] = ArrayFormula(f"{numbers}{row}:{numbers}{row + 2}", f"={nums}*{scale}")
    expected[f"{report_name}!{numbers}{row + 2}"] = 25 * scale
    report[f"{text}{row + 6}"] = ArrayFormula(f"{text}{row + 6}:{setting}{row + 6}", f"=TRANSPOSE({nums})")
    expected[f"{report_name}!{text}{row + 6}"] = 9
    path = tmp_path / "workbook.xlsx"
    book.save(path)
    book.close()

    assert standalone(path, expected, expected)
    assert path.exists()
    _, trace = read_source(path, expected, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan = standalone_plan(trace, raw)
    assert plan["coverage"]["array_formula_followers_mapped"] == 4
    assert plan["coverage"]["array_instance_count"] == 2
    package = run_standalone(path, plan, trace, None, raw, expected, "text parser", tmp_path)
    assert package["targets"] == expected
    assert package["formula_count"] == len(expected) + 4
    assert not path.exists()


def test_offset_blank_and_single_cell_if_keep_reference_semantics(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"], sheet["A3"], sheet["A4"], sheet["D1"] = "Start", 8, "#N/A", 1
    formulas = {
        "B1": ("=OFFSET(A1,D1,0)", 0),
        "B2": ("=IF(TRUE,OFFSET(A1,1,0),99)", 0),
        "B3": ("=IFERROR(OFFSET(A1,1,0),99)", 0),
        "B4": ("=IFNA(#N/A,OFFSET(A1,1,0))", 0),
        "B5": ("=IF(OFFSET(A1,D1,0),1,0)", 0),
        "B6": ("=IF(OFFSET(A1,2,0),1,0)", 1),
        "B7": ("=IFNA(OFFSET(A1,3,0),77)", 77),
        "B8": ('=COUNTIF(OFFSET(A1,1,0),"")', 1),
        "B9": (ArrayFormula("B9", "=OFFSET(A1,1,0)"), 0),
        "B10": ("=SUM(A2:OFFSET(A2,1,0))", 8),
        "B11": (ArrayFormula("B11:B12", "=IF(OFFSET(A1,1,0,2,1),22,9)"), 9),
    }
    for address, (formula, _) in formulas.items():
        sheet[address] = formula
    expected = {f"Sheet!{address}": value for address, (_, value) in formulas.items()} | {"Sheet!B12": 22}
    path = tmp_path / "blank-offset.xlsx"
    book.save(path)
    book.close()

    values, trace = read_source(path, expected, complete_arrays=True)
    assert values == expected
    assert standalone(path, expected, expected)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    package = run_standalone(path, standalone_plan(trace, raw), trace, None, raw, expected, "text parser", tmp_path)
    assert package["targets"] == expected


def test_uncached_preserves_literals_and_container_variants(tmp_path):
    rows = sources()
    for i, row in enumerate(rows, 1):
        work = tmp_path / str(i)
        work.mkdir()
        path = uncached(row, work)
        if i in (13, 14, 15, 17, 18, 21):
            assert path.read_bytes() == original(row).read_bytes()
        if i == 21:
            continue
        with ZipFile(path) as package:
            for name in package.namelist():
                if "/worksheets/" in name.replace("\\", "/") and name.endswith(".xml"):
                    for cell in CELL.findall(package.read(name)):
                        assert not (FORMULA.search(cell) and CACHE.search(cell))
    book = load_workbook(tmp_path / "19/input/mistakes.xlsx", data_only=True)
    assert book["Orders"]["B2"].value == 3
    assert book["Orders"]["E9"].value is None
    book.close()


def test_stored_observations_match_report():
    for directory in (ROOT, ROOT / "after108", ROOT / "after118"):
        raw = json.loads((directory / "measurements.json").read_bytes())
        assert report(raw["samples"]) == (directory / "report.md").read_text(encoding="utf8")
        assert sum(s["checked"] for s in raw["samples"]) == 16475
