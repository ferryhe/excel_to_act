"""Rehydrate each locally generated model in a fresh process without the Excel input."""
from datetime import date
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import monotonic
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

from .benchmark import evaluate, formualizer_engine, matches, ROOT, SAMPLE4_VBA_MARGIN, setup, THREAD_LIMITS


def export(engine, path, targets, index):
    model = setup(engine)(path)
    if engine == "pycel":
        # Pycel builds its graph lazily. Its JSON reader rejects sample 10's surrogate pairs.
        evaluate(engine, model, path, targets, index)
        model.to_file("graph.yml" if index == 10 else "graph.json")
    elif engine == "formulas":
        import dill
        with open("graph.dill", "wb") as stream:
            dill.dump(model, stream)
    elif engine == "formualizer":
        # Benchmark adapter. OOXML supplies coordinates and the date system.
        # Read expressions and literals from the unevaluated engine.
        from excel_to_act.ingest.data_table import sheet_xml_parts
        cells = []
        outputs = {formualizer_engine.position(a) for a in targets}
        with ZipFile(path) as book:
            main = next(n for n in book.namelist() if n.endswith("/workbook.xml"))
            props = ElementTree.fromstring(book.read(main)).find("{*}workbookPr")
            epoch = "1904" if props is not None and props.get("date1904") in ("true", "1") else "1900"
            parts = sheet_xml_parts(path)
            if not parts and len(model.sheet_names) == 1:
                parts[model.sheet_names[0]] = next(n for n in book.namelist() if n.endswith("sheet1.xml"))
            for sheet, part in parts.items():
                row = 0
                for line in ElementTree.fromstring(book.read(part)).iterfind(".//{*}sheetData/{*}row"):
                    row = int(line.get("r", row + 1))
                    col = 0
                    for cell in line.findall("{*}c"):
                        row, col = coordinate_to_tuple(cell.get("r")) if cell.get("r") else (row, col + 1)
                        addr = (sheet, row, col)
                        formula = model.get_formula(*addr)
                        if not formula and (addr in outputs or cell.find("{*}f") is not None):
                            continue
                        value = None if formula else model.get_value(*addr)
                        if isinstance(value, date):
                            value = to_excel(value, MAC_EPOCH if epoch == "1904" else WINDOWS_EPOCH)
                        if formula or value is not None:
                            cells.append([*addr, formula, value])
        if not any(c[3] for c in cells):
            raise ValueError("No formulas")
        Path("cells.json").write_text(json.dumps([model.sheet_names, cells, model.tables(), epoch], allow_nan=False))
    else:
        raise ValueError(engine)


def restore(engine, snapshot=None):
    if engine == "pycel":
        from pycel import ExcelCompiler
        return ExcelCompiler.from_file("graph.yml" if Path("graph.yml").exists() else "graph.json")
    if engine == "formulas":
        import dill
        with open("graph.dill", "rb") as stream:
            return dill.load(stream)
    from formualizer import EvaluationConfig, WorkbookConfig
    sheets, cells, tables, epoch = snapshot or json.loads(Path("cells.json").read_bytes())
    config = EvaluationConfig()
    config.date_system = epoch
    workbook = formualizer_engine.probe()(config=WorkbookConfig(eval_config=config))
    for sheet in sheets:
        if sheet not in workbook.sheet_names:
            workbook.add_sheet(sheet)
    for table in tables:
        workbook.add_table(table["name"], table["sheet"], tuple(table["range"]), table["headers"],
                           header_row=table["header_row"], totals_row=table["totals_row"])
    for sheet, row, col, formula, value in cells:
        if formula:
            workbook.set_formula(sheet, row, col, "=" + formula.lstrip("="))
        else:
            workbook.set_value(sheet, row, col, value)
    return workbook


def check(engine, work, book, index):
    source = work / "input" / book["name"]
    if hashlib.sha256(source.read_bytes()).hexdigest() != book["input_sha256"]:
        raise ValueError("Unexpected workbook bytes")
    paths = [ROOT.parents[2], ROOT.parents[2] / "src"]
    paths.extend(Path(p).resolve() for p in os.environ.get("PYTHONPATH", "").split(os.pathsep) if p)
    env = {**os.environ, **THREAD_LIMITS, "PYTHONPATH": os.pathsep.join(map(str, paths))}
    with TemporaryDirectory() as temp:
        path = Path(temp) / source.name
        shutil.copyfile(source, path)
        shutil.copyfile(work / "targets.json", path.parent / "targets.json")
        deadline = monotonic() + 180
        for stage in ("export", "run"):
            command = [sys.executable, "-m", __spec__.name, stage, engine, str(index), path.name]
            try:
                subprocess.run(command, cwd=temp, env=env, check=True, timeout=max(0, deadline - monotonic()))
            except (subprocess.CalledProcessError, subprocess.TimeoutExpired) as error:
                return {"stage": stage, "error": type(error).__name__}
            if stage == "export":
                path.unlink()
        values = json.loads((path.parent / "values.json").read_bytes())
    targets = json.loads((work / "targets.json").read_bytes())
    expected = json.loads((work / "base.json").read_bytes())["cells"]
    return {"correct": sum(a in expected and matches(expected[a], values.get(a)) for a in targets)}


if __name__ == "__main__" and sys.argv[1] == "check":
    _, _, engine, root, *indices = sys.argv
    for i, book in enumerate(json.loads((ROOT / "expanded/measurements.json").read_bytes())["samples"], 1):
        if book["checked"] and (not indices or str(i) in indices):
            print(i, check(engine, Path(root) / str(i), book, i), flush=True)
elif __name__ == "__main__":
    action, name, number, filename = sys.argv[1:]
    source = Path(filename)
    addresses = json.loads(Path("targets.json").read_bytes())
    if action == "export":
        export(name, source, addresses, int(number))
    elif action == "run" and not source.exists():
        model = restore(name)
        raw = evaluate(name, model, source, addresses, int(number))
        if name == "formualizer" and number == "4":
            for addr in SAMPLE4_VBA_MARGIN:
                raw.pop(addr, None)
        Path("values.json").write_text(json.dumps(raw, allow_nan=False))
    else:
        raise ValueError("Expected isolated replay")
