"""Reopen the final workbook, change both stresses and restore them without saving."""

from hashlib import sha256
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from tools.research.issue94.assets import CASES, CHANGED, external


def verify(path, upstream, template=None, destination=None):
    if destination:
        destination = external(destination)
        approved = json.loads(Path(__file__).with_name("results.json").read_bytes())["excel"]
        assert sha256(path.read_bytes()).hexdigest() == approved["batch_sha256"]
        assert sha256(template.read_bytes()).hexdigest() == approved["source_sha256"]
        destination.mkdir()

    import numpy as np
    from win32com.client import DispatchEx
    from excel_run import check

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
                if destination:
                    app.CalculateFull()
                    assert app.CalculationState == 0
                rows = page.Range("C13:AC30012").Value2
                check(rows, reference["values"], scenarios)
                if destination:
                    label = ("base", "changed", "restored")[i]
                    np.save(destination / f"{label}-excel.npy", np.asarray(rows, dtype=float))
                    if i == 1:
                        np.save(destination / "changed-reference.npy", reference["values"])
        if destination:
            workbook.Close(False)
            workbook = None
            workbook = app.Workbooks.Open(str(template.resolve()), UpdateLinks=0, ReadOnly=True)
            rates = workbook.Sheets("Assumptions")
            rates.Range("C7").Value2, rates.Range("D8").Value2 = CHANGED[1][1], CHANGED[2][2]
            app.CalculateFull()
            workbook.SaveAs(str((destination / "changed-template.xlsx").resolve()), FileFormat=51)
        print("all scenarios, changed and restored", flush=True)
    finally:
        if workbook is not None:
            workbook.Close(False)
        app.Quit()


if __name__ == "__main__":
    if len(sys.argv) not in (3, 5) or not __debug__:
        raise SystemExit("verify.py BATCH UPSTREAM [TEMPLATE NEW_PRIVATE_DIRECTORY] (assertions required)")
    verify(*map(Path, sys.argv[1:]))
