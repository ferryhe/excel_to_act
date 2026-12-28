"""Measure fresh workbook loads and all formula reads in an isolated process."""
from datetime import date
import gc
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys
from threading import Event, Thread
from time import perf_counter
from zipfile import ZipFile

from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

from tools.research.issue93.engines import PINS, THREAD_LIMITS, normalize, version_for
from tools.research.issue93.reconcile import kind
from .reference import EDITS, ROOT, original, sources

ENGINES = ("project", *PINS)
REPEATS = 6
CELL = re.compile(rb'<(?:\w+:)?c(?=[\s>])(?:(?!/>)[^>])*>.*?</(?:\w+:)?c>', re.S)
FORMULA = re.compile(rb'<(?:\w+:)?f(?=[\s/>])')
CACHE = re.compile(rb'<(?:\w+:)?v(?:\s[^>]*)?>([^<]*)</(?:\w+:)?v>')


def uncached(row, work):
    """Only repack if a formula has a cached value element."""
    src = original(row)
    path = work / "input" / row["publication"]["title"]
    path.parent.mkdir(exist_ok=True)
    if path.name != "encrypted.xlsx":
        with ZipFile(src) as book:
            replacements = {}
            for part in book.namelist():
                if "/worksheets/" in part.replace("\\", "/") and part.endswith(".xml"):
                    data = book.read(part)
                    stripped = CELL.sub(lambda m: CACHE.sub(b"", m[0]) if FORMULA.search(m[0]) else m[0], data)
                    if stripped != data:
                        replacements[part] = stripped
            if replacements:
                with ZipFile(path, "w") as output:
                    for part in book.infolist():
                        data = replacements.get(part.filename)
                        output.writestr(part, book.read(part) if data is None else data)
                return path
    path.write_bytes(src.read_bytes())
    return path


def matches(a, b):
    category = kind(a)
    if category in ("invalid", "missing") or category != kind(b):
        return False
    if category == "number":
        return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-9)
    return a == b


def position(addr):
    sheet, coord = addr.split("!")
    return sheet, *coordinate_to_tuple(coord)


def key(path, addr):
    sheet, cell = addr.split("!")
    return f"'[{path.name}]{sheet}'!{cell}".upper()


def setup(engine):
    if engine == "project":
        from excel_to_act.steps.step3.calculation import FormulaEvaluator
        return FormulaEvaluator
    if version_for(engine) != PINS[engine]:
        raise ValueError("Wrong reference version")
    if engine == "formualizer":
        import formualizer
        return lambda path: formualizer.Workbook.from_path(str(path), backend="native")
    if engine == "pycel":
        from pycel import ExcelCompiler
        return lambda path: ExcelCompiler(filename=str(path))
    import formulas
    return lambda path: formulas.ExcelModel().loads(str(path)).finish()


def evaluate(engine, model, path, targets, index, edit=None):
    if engine == "project":
        from excel_to_act.steps.step3.calculation import ExcelError

        def read(addr):
            value = model.evaluate_cell(*position(addr))
            return {"excel_error": value.code} if isinstance(value, ExcelError) else value
    elif engine == "pycel":
        if edit:
            model.evaluate(edit[0])
            model.set_value(*edit)
        read = model.evaluate
    elif engine == "formualizer":
        if edit:
            model.set_value(*position(edit[0]), edit[1])
        model.evaluate_all()

        def read(addr):
            return model.get_value(*position(addr))
    else:
        inputs = {}
        if edit:
            nodes = {k.upper(): k for k in model.dsp.data_nodes if isinstance(k, str)}
            inputs[nodes[key(path, edit[0])]] = edit[1]
        result = {k.upper(): v for k, v in model.calculate(inputs=inputs).items() if isinstance(k, str)}

        def read(addr):
            return result[key(path, addr)].value[0, 0]
    values = {}
    for addr in targets:
        try:
            v = read(addr)
            if isinstance(v, date):
                v = to_excel(v, MAC_EPOCH if index == 8 else WINDOWS_EPOCH)
            values[addr] = normalize(v, engine)
        except Exception:
            values[addr] = None
    return values


def replay(path, targets, change):
    """Reuse the repository's Step 4 compiler and generated Python driver."""
    sys.path.insert(0, str(ROOT.parents[2] / "tests"))
    from excel_parity_support import build_plan, read_source, run_generated, source_programs

    _, trace = read_source(path, targets)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan, bindings = build_plan(trace, {f"x{i}": k for i, k in enumerate(raw)},
                               {f"y{i}": k for i, k in enumerate(targets)})
    programs = source_programs(trace)
    for inputs in ({}, change, {}):
        yield run_generated(plan, trace, programs, bindings, {**raw, **inputs})


def worker(engine, path, index):
    work = path.parent.parent
    targets = json.loads((work / "targets.json").read_bytes())
    load = setup(engine)
    rounds = []
    for _ in range(REPEATS):
        gc.collect()
        start = perf_counter()
        try:
            model = load(path)
        except Exception as exc:
            if index != 21:
                raise
            return {"rejection": type(exc).__name__, "end": perf_counter()}
        if not targets:
            return {"rejection": None, "end": perf_counter()}
        try:
            values = evaluate(engine, model, path, targets, index)
        finally:
            if engine == "project":
                model.close()
        end = perf_counter()
        rounds.append((end - start) * 1000)
        if len(rounds) == 1:
            first = values
            stable = set(values)
        else:
            stable = {a for a in stable if values[a] == first[a] and type(values[a]) is type(first[a])}
        del model
    base = json.loads((work / "base.json").read_bytes())
    expected = {a: base["cells"][a] for a in targets if a in base["cells"]}
    correct = [a for a, v in expected.items() if a in stable and matches(v, first[a])]
    record = dict(ms=rounds, end=end, correct=len(correct), returned=sum(
        kind(first[a]) not in ("invalid", "missing") for a in expected), stable=len(stable))
    if index in EDITS:
        addr, new = EDITS[index]
        changed = json.loads((work / "edit.json").read_bytes())["cells"]
        try:
            if engine == "project":
                tests = replay(path, targets, {addr: new})
            else:
                model = load(path)
                tests = (evaluate(engine, model, path, targets, index, change)
                         for change in (None, (addr, new), (addr, base["inputs"][addr])))
            record["edit"] = all(all(matches(ref[a], v[a]) for a in targets)
                                 for ref, v in zip((expected, changed, expected), tests, strict=True))
        except Exception as exc:
            record["edit"] = False
            print("maintenance", type(exc).__name__, str(exc)[:180])
    return record


def measure(engine, interpreter, path, index):
    from tools.research.issue93.benchmark import monitor
    samples, errors, stop = [], [], Event()
    work = path.parent.parent
    result = work / f"{engine}.json"
    with (work / f"{engine}.log").open("w") as log:
        child = subprocess.Popen([interpreter, "-m", "tools.research.samples24.benchmark",
                                  engine, str(path), str(index), str(result)],
                                 env={**os.environ, **THREAD_LIMITS, "PYTHONPATH": str(ROOT.parents[2] / "src")},
                                 stdout=log, stderr=log)
        sampler = Thread(target=monitor, args=(child.pid, stop, samples, errors))
        sampler.start()
        try:
            child.wait(timeout=180)
        except subprocess.TimeoutExpired:
            import psutil
            for proc in psutil.Process(child.pid).children(recursive=True):
                try:
                    proc.kill()
                except psutil.NoSuchProcess:
                    pass
            child.kill()
            child.wait()
            return {"failure": "timeout"}
        finally:
            stop.set()
            sampler.join()
    if errors or not samples:
        raise RuntimeError("No reliable RSS observations")
    data = json.loads(result.read_bytes()) if not child.returncode else {"failure": "process"}
    end = data.pop("end", math.inf)
    data["mib"] = max(s["total_bytes"] for s in samples if s["end"] <= end) / 2**20
    return data


def run(out, other):
    if out.is_relative_to(ROOT.parents[2]):
        raise ValueError("Private records must stay outside the checkout")
    for i, row in enumerate(sources(), 1):
        work = out / str(i)
        path = uncached(row, work)
        for engine in ENGINES:
            dest = work / f"{engine}.stats"
            if dest.exists():
                continue
            data = measure(engine, sys.executable if engine == "project" else other, path, i)
            dest.write_text(json.dumps(data))
            print(i, engine, data.get("correct"), data.get("failure"), data.get("edit"), flush=True)


if __name__ == "__main__":
    if len(sys.argv) == 3:
        run(Path(sys.argv[1]).resolve(), sys.argv[2])
    else:
        name, filename, number, dest = sys.argv[1:]
        try:
            record = worker(name, Path(filename), int(number))
        except Exception as exc:
            import traceback
            traceback.print_exc()
            record = {"failure": type(exc).__name__}
        Path(dest).write_text(json.dumps(record))
