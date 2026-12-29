"""Cold-start the original Windows references and include their complete result export."""

import hashlib
import json
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

import psutil


def lifelib(root):
    from tools.research.issue94.assets import CASES, FIELDS
    from tools.research.issue94.upstream import Upstream

    model = Upstream(root)
    try:
        (values, ids, cases, fields), _ = model.call(CASES)
        assert cases == CASES and fields == (FIELDS,) * len(CASES)
        for scenario, rows in enumerate(values):
            for key, row in zip(ids[scenario], rows, strict=True):
                print(json.dumps([int(key), scenario + 1, *row], allow_nan=False))
    finally:
        model.close()


def excel(source, pid_file):
    import win32process
    from win32com.client import DispatchEx

    existing = set(psutil.pids())
    app = DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    if pid in existing:
        raise RuntimeError("Expected a dedicated Excel process")
    book = None
    try:
        psutil.Process(pid).cpu_affinity(psutil.Process().cpu_affinity())
        part = pid_file.with_suffix(".tmp")
        part.write_text(str(pid))
        part.replace(pid_file)
        app.DisplayAlerts = app.ScreenUpdating = app.EnableEvents = False
        app.AutomationSecurity = 3
        app.Workbooks.Add()
        app.Calculation = -4135
        book = app.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
        sheet = book.Sheets("Results")
        assert "TABLE(" in sheet.Range("C13").Formula
        app.CalculateFull()
        if app.CalculationState != 0:
            raise RuntimeError("Excel did not finish")
        for row in sheet.Range("C13:AC30012").Value2:
            print(json.dumps(row, allow_nan=False))
    finally:
        if book is not None:
            book.Close(False)
        app.Quit()


def run(folder, assets, workbook, modelx_python):
    from standalone import benchmark

    evidence = json.loads((folder / "excel.json").read_bytes())
    assert hashlib.sha256(workbook.read_bytes()).hexdigest() == evidence["batch_sha256"]
    psutil.Process().cpu_affinity([0, 1, 2, 3, 4, 5, 7, 9, 11, 13, 14, 15])
    env = dict(os.environ, OPENBLAS_NUM_THREADS="1", OMP_NUM_THREADS="1", MKL_NUM_THREADS="1",
               NUMEXPR_NUM_THREADS="1")
    with TemporaryDirectory() as work:
        pid_file = Path(work) / "excel.pid"
        for name, cmd in (("lifelib", [modelx_python, __file__, "lifelib", assets]),
                          ("excel", [sys.executable, __file__, "excel", workbook, pid_file])):
            row = benchmark(cmd, env, folder / "expected.npy", name, pid_file if name == "excel" else None)
            (folder / f"{name}-native.json").write_text(json.dumps(row, indent=2) + "\n")


if __name__ == "__main__":
    if sys.argv[1] == "lifelib":
        lifelib(Path(sys.argv[2]))
    elif sys.argv[1] == "excel":
        excel(Path(sys.argv[2]), Path(sys.argv[3]))
    else:
        run(*(Path(p).resolve() for p in sys.argv[1:]))
