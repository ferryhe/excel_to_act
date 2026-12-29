"""Native Excel batch run. Keep the portable formula source separate from Excel's TABLE output."""

import hashlib
import json
from pathlib import Path
import sys
from time import perf_counter

import numpy as np
import pythoncom
from win32com.client import DispatchEx

from tools.research.issue94.assets import CASES, FIELDS, SIZE
from tools.research.issue94.reconcile import reconcile


def check(rows, expected, cases=CASES):
    matrix = np.asarray(rows, dtype=float).reshape(len(CASES), SIZE, 27)
    ids = np.broadcast_to(np.arange(1, SIZE + 1), (len(CASES), SIZE))
    assert np.array_equal(matrix[:, :, 0], ids)
    assert (matrix[:, :, 1] == np.arange(1, 4)[:, None]).all()
    layout = (cases, (FIELDS,) * len(cases))
    info = reconcile((matrix[:, :, 2:], ids, *layout), (expected, ids, *layout))
    print(info["passed"], info["largest_abs"], info["first_difference"], flush=True)
    if not info["passed"]:
        raise ValueError("Mismatch with lifelib")
    return info


def run(folder, destination):
    src = (folder / "model.xlsx").resolve()
    expected = np.load(folder / "expected.npy")
    app = DispatchEx("Excel.Application")
    book = None
    try:
        app.DisplayAlerts = app.ScreenUpdating = app.EnableEvents = False
        app.AutomationSecurity = 3
        app.Workbooks.Add()
        app.Calculation = -4135
        app.CalculateBeforeSave = False
        book = app.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True)
        print("Excel", app.Version, book.Sheets.Count, flush=True)
        results = book.Sheets("Results")
        selector = results.Range("B5")
        for idx in (1, 10000, 15071, 30000, 1):
            selector.Value2 = idx
            app.CalculateFull()
            row = results.Range("C12:AC12").Value2[0]
            print(idx, row[:3], row[-1], flush=True)
            np.testing.assert_allclose(row[2:], expected.reshape(-1, 25)[idx - 1], atol=1e-6, rtol=0)
        # Excel normalizes shared strings and sheet relationships for the converters.
        template = (folder / "template.xlsx").resolve()
        book.SaveAs(str(template), FileFormat=51)
        # Native one-input, multiple-output What-If Table. No external code is saved.
        results.Range("B13:B30012").Value2 = tuple((n,) for n in range(1, 30001))
        results.Range("E13:AC30012").NumberFormat = '#,##0.00;(#,##0.00);"-"'
        area = results.Range("B12:AC30012")
        area.Table(pythoncom.Empty, selector)
        print("batch", results.Range("C13").Formula, flush=True)
        start = perf_counter()
        app.CalculateFull()
        elapsed = perf_counter() - start
        print("calculated", elapsed, flush=True)
        info = check(results.Range("C13:AC30012").Value2, expected)
        np.save(folder / "excel.npy", np.asarray(results.Range("E13:AC30012").Value2))
        # Automatic except tables keeps the single calculation interactive.
        app.Calculation = 2
        book.SaveAs(str(destination.resolve()), FileFormat=51)
        book.Close(False)
        book = app.Workbooks.Open(str(destination.resolve()), UpdateLinks=0, ReadOnly=True)
        results = book.Sheets("Results")
        assert "TABLE(" in results.Range("C13").Formula
        check(results.Range("C13:AC30012").Value2, expected)
        assert results.Range("B5").Value2 == 1
        print("saved", destination, flush=True)
        evidence = dict(
            source_sha256=hashlib.sha256(template.read_bytes()).hexdigest(),
            batch_sha256=hashlib.sha256(destination.read_bytes()).hexdigest(),
            excel_version=app.Version,
            seconds=elapsed,
            checked=info["checked_values"],
            maximum=info["largest_abs"],
            scenarios=info["scenarios"],
        )
        (folder / "excel.json").write_text(json.dumps(evidence, indent=2))
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


if __name__ == "__main__":
    run(Path(sys.argv[1]), Path(sys.argv[2]))
