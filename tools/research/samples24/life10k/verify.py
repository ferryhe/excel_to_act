"""Reopen the final workbook, change both stresses and restore them without saving."""

import json
from pathlib import Path
import sys
from zipfile import ZipFile

import numpy as np
from win32com.client import DispatchEx

from excel_run import check
from tools.research.issue94.assets import CASES, CHANGED


def verify(path, upstream):
    with ZipFile(path) as book:
        assert not any("vbaProject" in part or "/externalLinks/" in part for part in book.namelist())
        for i in range(1, 6):
            xml = book.read(f"xl/worksheets/sheet{i}.xml")
            assert b' t="e"' not in xml
            print(i, xml.count(b"<f>"), xml.count(b't="dataTable"'))
    app = DispatchEx("Excel.Application")
    workbook = None
    try:
        app.DisplayAlerts = app.ScreenUpdating = app.EnableEvents = False
        app.AutomationSecurity = 3
        workbook = app.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=True)
        page = workbook.Sheets("Results")
        rates = workbook.Sheets("Assumptions")
        assert page.Range("B5").Value2 == 1 and workbook.Sheets("Policies").Range("B10005").Value2 == 10000
        assert workbook.Sheets("Monthly").Range("B245").Value2 == 239
        for i, scenarios in enumerate((CASES, CHANGED, CASES)):
            meta = json.loads((upstream / f"sample-{i}.json").read_bytes())
            assert tuple(map(tuple, meta["cases"])) == scenarios
            with np.load(upstream / f"sample-{i}.npz") as reference:
                assert (reference["ids"] == np.arange(1, 10001)).all()
                if i:
                    rates.Range("C7").Value2 = scenarios[1][1]
                    rates.Range("D8").Value2 = scenarios[2][2]
                    app.Calculate()
                check(page.Range("C13:AC30012").Value2, reference["values"], scenarios)
        print("all scenarios, changed and restored", flush=True)
    finally:
        if workbook is not None:
            workbook.Close(False)
        app.Quit()


if __name__ == "__main__":
    verify(Path(sys.argv[1]), Path(sys.argv[2]))
