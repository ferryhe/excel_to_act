"""Prepare verified input copies and independent Excel reference values outside Git."""
from datetime import datetime
import hashlib
import json
from pathlib import Path
import sys

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

ROOT = Path(__file__).resolve().parent
EDITS = {1: ("Data!B1", 22), 9: ("Sales!A2", 3),
         **dict.fromkeys([5, 6, *range(13, 19)], ("Data!A1", 11))}


def sources():
    return json.loads((ROOT / "catalog-export.json").read_bytes())["sources"]


def original(row):
    meta = row["publication"]
    repo = meta["source_url"].split("/")[4]
    path = ROOT / "fixtures" / repo / (meta["title"] + ".fixture")
    if (row["permissions"] != ["aggregates", "redistribution"]
            or "workbook:" + hashlib.sha256(path.read_bytes()).hexdigest() != row["sample_id"]):
        raise ValueError("Unapproved fixture")
    return path


def prepare(index, row, work):
    src = original(row)
    work.mkdir(parents=True, exist_ok=True)
    path = work / row["publication"]["title"]
    path.write_bytes(src.read_bytes())
    if index == 21:
        return path, [], []
    if index >= 20:
        return path, ["Model!B1"] if index == 22 else ["Model!B1", "Model!B2"], []
    book = load_workbook(path, keep_links=False)
    targets, ranges = [], []
    for sheet in book:
        cells = [c for c in sheet._cells.values() if c.data_type == "f"]
        if cells:
            targets.extend(f"{sheet.title}!{c.coordinate}" for c in cells)
            columns = [c.column for c in cells]
            rows = [c.row for c in cells]
            ranges.append(f"{sheet.title}!{get_column_letter(min(columns))}{min(rows)}:"
                          f"{get_column_letter(max(columns))}{max(rows)}")
    book.close()
    return path, targets, ranges


def capture(index, row, work, excel=None, after_capture=None):
    from excel_to_act.steps.step5.scenario_excel import (
        _capture_open_book, _macro_settings, capture_scenarios, require_xlm_free_workbook,
    )

    path, targets, ranges = prepare(index, row, work)
    (work / "targets.json").write_text(json.dumps(targets))
    if index in (7, 8, 11, 12):
        book = load_workbook(path, data_only=True)
        if index in (7, 8):
            jan = to_excel(datetime(2024, 1, 15), book.epoch)
            values = {"Dates!B1": 2024, "Dates!B2": 1904, "Dates!C1": jan + 1,
                      "Dates!D1": jan, "Dates!D2": to_excel(datetime(1904, 1, 2), book.epoch),
                      "Dates!E1": 15}
        else:
            # Independently calculated in the pinned Python golden generator.
            values = {}
            for addr in targets:
                sheet, coord = addr.split("!")
                c = book[sheet][coord]
                if c.data_type == "str" and c.value is None:
                    values[addr] = ""  # Explicit empty string in the golden XML.
                else:
                    values[addr] = {"excel_error": c.value} if c.data_type == "e" else c.value
        book.close()
        (work / "base.json").write_text(json.dumps({"cells": values}, allow_nan=False))
        return
    # Sheetgraph deliberately includes external workbooks, a mock connection
    # and VBA. Use the generators without opening those packages in Excel.
    if index in (2, 3, 4) or index >= 20:
        if index == 2:
            col = 12.5 + .25 + 1234567
            values = {"Inputs!L3": 2, "Calc!A1": 25, "Calc!A2": 26, "Calc!A3": 25,
                      "Calc!A4": sum(range(10, 15)), "Calc!A5": 3, "Calc!A6": 12.5,
                      "Calc!A7": col, "Calc!A8": col * 2, "Calc!A9": 10,
                      "Calc!B1": 12.5, "Calc!B2": "site", "Calc!B3": 25,
                      "Calc!B5": {"excel_error": "#DIV/0!"}, "Calc!B6": 1,
                      "Calc!B7": 0, "Calc!B8": .6}
        elif index == 3:
            sales = [(10 + i * 7) * (2.5 + i) for i in range(20)]
            values = {f"Data!F{i}": v for i, v in enumerate(sales, 2)}
            values.update({"Summary!B1": sum(sales), "Summary!B2": sum(sales[::4]),
                           "Summary!B3": sum(sales) * .08})
        elif index == 4:
            values = {f"Data!E{i+2}": (10 + i) * (4 + i) for i in range(8)}
            values.update({f"Data!F{i+2}": (1 + i) / (4 + i) for i in range(8)})
        else:
            values = {"Model!B1": 12} if index == 22 else {"Model!B1": 2, "Model!B2": 6}
        if targets:
            (work / "base.json").write_text(json.dumps({"cells": values}))
        return
    scenarios = [dict(case_id="base", inputs={}, rates={}, targets={})]
    if index in EDITS:
        addr, changed = EDITS[index]
        book = load_workbook(path, data_only=True)
        sheet, cell = addr.split("!")
        scenarios[0]["inputs"][addr] = book[sheet][cell].value
        book.close()
        scenarios.append(dict(case_id="edit", inputs={addr: changed}, rates={}, targets={}))
    if excel is None:
        capture_scenarios(path, scenarios, ranges, output=work, after_capture=after_capture)
        return
    require_xlm_free_workbook(path)
    _macro_settings(excel)
    book = excel.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True, IgnoreReadOnlyRecommended=True)
    try:
        _macro_settings(excel)
        _capture_open_book(excel, book, scenarios, ranges, work, row["sample_id"].split(":")[1])
    finally:
        book.Close(SaveChanges=False)


if __name__ == "__main__":
    out = Path(sys.argv[1]).resolve()
    if out.is_relative_to(ROOT.parents[2]) or out.exists():
        raise ValueError("Use a new directory outside the checkout")
    rows = sources()

    def remaining(excel, first):
        print("Excel", excel.Version, excel.Build, flush=True)
        for i, row in enumerate(rows[1:], 2):
            print(i, row["publication"]["title"], flush=True)
            capture(i, row, out / str(i), excel)

    capture(1, rows[0], out / "1", after_capture=remaining)
