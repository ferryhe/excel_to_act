import json
from pathlib import Path
import sys
from types import SimpleNamespace
from zipfile import ZipFile

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
try:
    from tools.research.samples24.benchmark import CACHE, CELL, FORMULA, matches, uncached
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
    for directory in (ROOT, ROOT / "after108"):
        raw = json.loads((directory / "measurements.json").read_bytes())
        assert report(raw["samples"]) == (directory / "report.md").read_text(encoding="utf8")
        assert sum(s["checked"] for s in raw["samples"]) == 16475
