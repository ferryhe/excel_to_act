from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.steps.step3.naming import apply_workbook_names
from excel_to_act.views import studio_actions, studio_codex
from excel_to_act.views.studio_candidates import output_candidates, scan
from excel_to_act.views.studio_excel import display_names
from excel_to_act.views.studio_live import Studio


def test_graph_names_use_exact_excel_ranges_before_explicit_column_labels(tmp_path):
    book = Workbook()
    ws = book.active
    ws.title = "Rate table"
    ws.append(["Names:", "Original", "DeathInc", "Ambiguous", "=1", "Other"])
    for name, ref in [("Rates", "B4:B9"), ("Part", "C4"), ("One", "D4:D9"), ("Two", "D4:D9")]:
        book.defined_names.add(DefinedName(name, attr_text=f"'Rate table'!{ref}"))
    path = tmp_path / "ranges.xlsx"
    book.save(path)
    book.close()
    calculations = {col: {"output": {"sources": [f"Rate table!{col}4:{col}9"]}} for col in "BCDE"}
    calculations["split"] = {"output": {"sources": ["Rate table!F4:F9", "Rate table!F12:F14"]}}
    assert display_names(path, wf.hash_file(path), calculations) == {
        "Rate table!B4:B9": ("Rates", ""),
        "Rate table!D4:D9": ("Rate_table_D4_D9", None),
        "Rate table!E4:E9": ("Rate_table_E4_E9", None),
        "Rate table!F4:F9|Rate table!F12:F14": ("Rate_table_F4_F9_Rate_table_F12_F14", None),
        "Rate table!C4": ("Part", ""),
        "Rate table!C4:C9": ("DeathInc", "Rate table!C1"),
    }
    assert display_names(path, "stale", calculations) == {}


def test_local_names_use_smallest_named_range_and_relative_indices(tmp_path):
    book = Workbook()
    for name, ref in [("Table", "C4:F9"), ("Rates", "C4:C9"), ("Term", "C5")]:
        book.defined_names.add(DefinedName(name, attr_text=f"Sheet!{ref}"))
    path = tmp_path / "ranges.xlsx"
    book.save(path)
    book.close()
    inputs = {ref: {"value": {"sources": [f"Sheet!{ref}"]}} for ref in ("C5", "C6", "D4:D9", "D5", "G2")}
    names = display_names(path, wf.hash_file(path), {}, inputs=inputs)
    assert names["Sheet!C5"] == ("Term", "")
    assert names["Sheet!C6"] == ("Rates_3", "Sheet!C4:C9")
    assert names["Sheet!D4:D9"] == ("Table_2", "Sheet!C4:F9")
    assert names["Sheet!D5"] == ("Table_2_2", "Sheet!C4:F9")
    assert names["Sheet!G2"] == ("Sheet_G2", None)
    rows = {"raw": {"name": "Sheet!C5", "sources": ["Sheet!C5"]},
            "calc": {"name": "calc", "sources": ["Sheet!D4:D9"]},
            "custom": {"name": "IssueAge", "sources": ["Sheet!C6"]}}
    apply_workbook_names(path, rows)
    assert [obj["name"] for obj in rows.values()] == ["Term", "Table_2", "IssueAge"]
    parts = {ref: {"output": {"sources": [f"Sheet!{ref}"]}} for ref in ("D7:D9", "D4:D6")}
    split = display_names(path, wf.hash_file(path), parts)
    assert split["Sheet!D4:D6"][0] == "Table_2_1_3"
    assert split["Sheet!D7:D9"][0] == "Table_2_4_6"


def test_module_output_without_history_and_display_copies(tmp_path):
    book = Workbook()
    unrelated = book.active
    for n in range(1, 45):
        unrelated[f"A{n}"] = f"=1+{n}"
        book.defined_names.add(DefinedName(f"Other_{n}", attr_text=f"Sheet!A{n}"))
    calc = book.create_sheet("Cost")
    calc.append(["Base", "=2*3"])
    calc.append(["Discount", "=1/3"])
    calc.append(["Total", "=Base*(1-Discount)"])
    calc["B4"] = "=Total*2"
    for key, cell in [("Base", "B1"), ("Discount", "B2"), ("Total", "B3")]:
        book.defined_names.add(DefinedName(key, attr_text=f"Cost!{cell}"))
    book.create_sheet("Display")["A1"] = "=Cost!$B$3"
    book.create_sheet("Forecast")["A1"] = "=IF(Total>0,Total*5,0)"
    path = tmp_path / "module.xlsx"
    book.save(path)
    book.close()
    outputs = scan(path, wf.hash_file(path))["outputs"]
    result = output_candidates(outputs, "推荐一个业务主输出", 1)[0]
    assert result["name"] == "Total" and not result["terminal"]
    assert result["sameSheetCalculations"] == 1 and result["otherSheetCalculations"] == {"Forecast": 1}
    assert result["directCopies"] == 1 and result["copyExample"] == "Display!A1"
    assert result["components"] == ["Cost!B1", "Cost!B2"]
    assert next(x for x in outputs if x["address"] == "Display!A1")["copyOf"] == "Cost!B3"
    assert output_candidates(outputs, "只要 Discount", 1)[0]["name"] == "Discount"
    assert output_candidates(outputs, "Forecast 的输入", 1)[0]["name"] == "Total"


def test_static_candidates_are_referenced_values_vectors_and_terminal_formulas(tmp_path):
    book = Workbook()
    raw = book.active
    raw.title = "Raw data"
    raw.append([31789, 0.05, 0.06, 0.07])
    raw.append([False, 12345])
    raw.append([42])
    raw.append([17])
    book.defined_names.add(DefinedName("Rates", attr_text="'Raw data'!$B$1:$D$1"))
    book.defined_names.add(DefinedName("Subtotal", attr_text="Calc!$A$1"))
    calc = book.create_sheet("Calc")
    calc["A1"] = "=SUM(rates)*'RAW DATA'!$A$1"
    calc["A2"] = "=subtotal+SUM('Raw data'!A2:A4)"
    calc["A3"] = "=A2+1"
    calc["B1"] = "=SUM(A:A)"
    calc["C1"] = '=INDIRECT("A"&3)'
    calc["A5"] = 100
    path = tmp_path / "candidates.xlsx"
    book.save(path)
    book.close()
    facts = scan(path, wf.hash_file(path))
    assert [i["address"] for i in facts["inputs"]] == ["Raw data!A1", "Calc!A5"]
    assert facts["inputs"][0]["usedBy"] == "Calc!A1"
    assert facts["inputs"][1]["referencedRangeUsedBy"] == "Calc!B1"
    assert {(v["name"], v["address"], v["length"], v["usedBy"]) for v in facts["vectors"]} == {
        ("Rates", "Raw data!B1:D1", 3, "Calc!A1"), ("", "Raw data!A2:A4", 3, "Calc!A2")}
    assert {o["address"]: o["terminal"] for o in facts["outputs"]} == {
        "Calc!B1": True, "Calc!C1": True, "Calc!A1": False}
    assert facts["unresolvedFormulas"] == 1
    assert "12345" not in repr(facts) and "31789" not in repr(facts)


def test_workbook_selection_and_ai_remain_bound_to_source(tmp_path, monkeypatch):
    book = Workbook()
    book.active.title = "Inputs"
    book.active["A1"] = 25
    ws = book.create_sheet("Net result")
    ws["AA42"] = "=Inputs!A1*2"
    ws["B2"] = "=Inputs!A1+1"
    ws["Z42"] = "Amount"
    for key, cell in [("Amount", "'Net result'!$AA$42"), ("Input", "Inputs!$A$1"),
                      ("Block", "'Net result'!$Z$42:$AA$42")]:
        book.defined_names.add(DefinedName(key, attr_text=cell))
    path = tmp_path / "source.xlsx"
    book.save(path)
    book.close()
    root = Path(studio_actions.create_project(path, tmp_path / "test", print)["workflow"])
    studio = Studio(tmp_path)
    digest = wf.hash_file(root / "workflow.json")

    def request(op="grid", **options):
        return studio.post("excel", {"project": "test", "manifest": digest, "op": op, **options})

    grid = request()
    assert grid["sheets"] == ["Inputs", "Net result"]
    assert grid["cells"][0]["value"] == "25"
    assert {i["name"] for i in grid["names"]} == {"Amount", "Input"}
    page = request(sheet="Net result", row=41, column=26)
    assert page["cells"][-1] == {"address": "Net result!AA42", "row": 42, "column": 27,
                                "formula": "=Inputs!A1*2", "value": "", "names": ["Amount"]}
    with pytest.raises(ValueError, match="Excel"):
        request(column=-1)
    with pytest.raises(ValueError, match="Excel"):
        request(sheet="missing")

    def invoke(task, *, response_schema):
        assert task["language"] == "en" and task["message"] == "show net amount"
        assert "prior_outputs" not in task
        assert "source.xlsx" not in repr(task) and "25" not in repr(task)
        assert task["candidates"]["1"]["labels"] == ["Amount"]
        assert task["candidates"]["2"]["address"] == "Net result!B2"
        assert response_schema["required"] == ["answer", "suggestions"]
        return {"answer": "Amount is a formula", "suggestions": [
            {"id": "404", "reason": "Not present"}, {"id": "1", "reason": "Doubles the amount"},
            {"id": "1", "reason": "Duplicate"}]}

    monkeypatch.setattr(studio_codex, "_invoke", invoke)
    result = request("suggest", sheet="Net result", row=1, column=1, locale="en", message="show net amount",
                     active="Net result!AA42")
    assert result["suggestions"] == [{"name": "Amount", "address": "Net result!AA42", "formula": "=Inputs!A1*2",
                                      "reason": "Doubles the amount"}]

    def suggest(task, *, response_schema):
        assert "prior_outputs" not in task
        return {"answer": "Selected", "suggestions": [{"id": key, "reason": "Amount"} for key in ("1", "2")]}

    monkeypatch.setattr(studio_codex, "_invoke", suggest)
    assert len(request("suggest")["suggestions"]) == 1
    assert len(request("suggest", message="Select both formulas")["suggestions"]) == 2
    assert wf.hash_file(root / "workflow.json") == digest
    source = Path(wf.load_workflow(root)[1]["source"]["step1_source_copy_path"])
    source.write_bytes(b"fixture changed")
    with pytest.raises(ValueError, match="变化"):
        request()
