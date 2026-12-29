"""Measure fresh workbook loads and all formula reads in an isolated process."""
import argparse
from datetime import date
import gc
import json
import math
import os
from pathlib import Path
import re
from statistics import median
import subprocess
import sys
from threading import Event, Thread
from time import perf_counter
from zipfile import ZipFile

from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel

from tools.research.issue93 import formualizer_engine
from tools.research.issue93.engines import PINS, THREAD_LIMITS, normalize, version_for
from tools.research.issue93.reconcile import kind
from .reference import EDITS, ROOT, original, sources

ENTRY = perf_counter()
ENGINES = ("project", *PINS)
EXTRA = ("excel_grapher", "modelwright", "xl_translator")
REPEATS = 6
SPARSE_12 = ("Summary!B2", "Timeline!D2", "Rent Roll!AP14", "Cash Flow!B2")
SAMPLE4_VBA_MARGIN = frozenset(f"Data!F{row}" for row in range(2, 10))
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


def key(path, addr):
    sheet, cell = addr.split("!")
    return f"'[{path.name}]{sheet}'!{cell}".upper()


def setup(engine):
    if engine == "project":
        from excel_to_act.steps.step3.calculation import FormulaEvaluator
        return FormulaEvaluator
    if engine == "formualizer":
        workbook_type = formualizer_engine.probe()
        return lambda path: formualizer_engine.load(workbook_type, path)
    if version_for(engine) != PINS[engine]:
        raise ValueError("Wrong reference version")
    if engine == "pycel":
        from pycel import ExcelCompiler
        return lambda path: ExcelCompiler(filename=str(path))
    import formulas
    return lambda path: formulas.ExcelModel().loads(str(path)).finish()


def evaluate(engine, model, path, targets, index, edit=None, *, mode="full", phases=None):
    start = perf_counter()
    read_phase = None
    if engine == "project":
        from excel_to_act.steps.step3.calculation import ExcelError

        def read(addr):
            value = model.evaluate_cell(*formualizer_engine.position(addr))
            return {"excel_error": value.code} if isinstance(value, ExcelError) else value
        calls = {"evaluate_cell_calls": len(targets)}
        read_phase = "evaluation_read_seconds", perf_counter()
    elif engine == "excel_grapher":
        def read(addr):
            return model.evaluate(addr, overrides={edit[0]: edit[1]} if edit else None)
        calls = {"evaluate_calls": len(targets)}
    elif engine in EXTRA:
        raw = model({edit[0]: edit[1]} if edit else {})
        read = raw.__getitem__
        calls = {"calculate_calls": 1}
    elif engine == "pycel":
        registered = start
        if edit:
            model.evaluate(edit[0])
            registered = perf_counter()
            model.set_value(*edit)
        read_phase = "evaluation_read_seconds", perf_counter()
        read = model.evaluate
        calls = {"evaluate_calls": len(targets) + int(bool(edit)), "set_value_calls": int(bool(edit)),
                 "input_registration_calls": int(bool(edit)), "input_registration_seconds": registered - start,
                 "edit_seconds": read_phase[1] - registered if edit else 0.0}
    elif engine == "formualizer":
        positions = {addr: formualizer_engine.position(addr) for addr in targets}
        edits = [(formualizer_engine.position(edit[0]), edit[1])] if edit else ()
        raw, calls = formualizer_engine.evaluate(model, mode, positions, edits)
        read = raw.__getitem__
    else:
        inputs = {}
        if edit:
            nodes = {k.upper(): k for k in model.dsp.data_nodes if isinstance(k, str)}
            inputs[nodes[key(path, edit[0])]] = edit[1]
        prepared = perf_counter()
        calculated = model.calculate(inputs=inputs)
        read_phase = "read_seconds", perf_counter()
        result = {k.upper(): v for k, v in calculated.items() if isinstance(k, str)}

        def read(addr):
            return result[key(path, addr)].value[0, 0]
        calls = {"calculate_calls": 1, "input_prepare_seconds": prepared - start,
                 "compute_api_seconds": read_phase[1] - prepared}
    values, read_failures = {}, []
    for addr in targets:
        try:
            v = read(addr)
            if isinstance(v, date):
                v = to_excel(v, MAC_EPOCH if index == 8 else WINDOWS_EPOCH)
            if engine in EXTRA and type(v).__name__ in ("XlError", "XLError"):
                v = {"excel_error": str(v)}
            values[addr] = normalize(v, engine)
        except Exception:
            values[addr] = None
            read_failures.append(addr)
    if phases is not None:
        finished = perf_counter()
        if read_phase is not None:
            field, began = read_phase
            calls[field] = finished - began
        phases.update(calls, caller_seconds=finished - start)
        if read_failures:
            phases["read_failures"] = read_failures
    return values


def replay(path, targets, change, timings, record):
    """Reuse the repository's Step 4 compiler and generated Python driver."""
    start = perf_counter()
    sys.path.insert(0, str(ROOT.parents[2] / "tests"))
    from excel_parity_support import build_plan, read_source, run_generated, source_programs

    _, trace = read_source(path, targets)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan, bindings = build_plan(trace, {f"x{i}": k for i, k in enumerate(raw)},
                               {f"y{i}": k for i, k in enumerate(targets)})
    programs = source_programs(trace)
    record.update(maintenance_plan_prepare_seconds=perf_counter() - start, maintenance_plan_builds=1)
    for i, (inputs, timing) in enumerate(zip(({}, change, {}), timings, strict=True)):
        start = perf_counter()
        given = raw | inputs
        prepared = perf_counter()
        values = run_generated(plan, trace, programs, bindings, given)
        finished = perf_counter()
        timing.update(input_prepare_seconds=prepared - start, generated_compile_run_read_seconds=finished - prepared,
                      generated_calls=1, plan_reused=bool(i), caller_seconds=finished - start)
        yield values


def outcome(expected, values, stable, read_failures=(), *, unrun_vba=()):
    counts = dict.fromkeys(("correct", "missing", "blank_or_unresolved", "unsupported", "invalid", "mismatch"), 0)
    failed = set(read_failures)
    for addr in expected:
        value = values.get(addr)
        state = kind(value)
        if addr in failed or addr not in values:
            state = "missing"
        elif value is None:
            state = "blank_or_unresolved"
        elif value == {"excel_error": "#N/IMPL!"} or (addr in unrun_vba and value == {"excel_error": "#NAME?"}):
            state = "unsupported"
        elif state not in ("missing", "invalid"):
            state = "correct" if addr in stable and matches(expected[addr], value) else "mismatch"
        counts[state] += 1
    return counts


def worker(engine, path, index, mode="full", scope="all", repeat=REPEATS):
    work = path.parent.parent
    targets = list(SPARSE_12) if scope == "sparse" else json.loads((work / "targets.json").read_bytes())
    if engine in EXTRA:
        from tempfile import TemporaryDirectory
        from .extra_engines import prepare
        # Generated Python is executable. Only process the frozen, cache-cleared fixtures.
        with TemporaryDirectory() as tmp:
            if path.read_bytes() != uncached(sources()[index - 1], Path(tmp)).read_bytes():
                raise ValueError("Unexpected workbook bytes")
        load = prepare(engine, targets, index)
    else:
        load = setup(engine)
    ready = perf_counter()
    rounds, phases = [], []
    for _ in range(repeat):
        gc.collect()
        start = perf_counter()
        try:
            model = load(path)
        except Exception as exc:
            if not isinstance(exc, formualizer_engine.Rejected) and index != 21:
                raise
            return {"rejection": type(exc.__cause__ or exc).__name__, "reason": str(exc),
                    "startup_marker": ENTRY, "end": perf_counter()}
        timing = {"load_seconds": perf_counter() - start}
        if not targets:
            if engine == "project":
                model.close()
            return {"rejection": None, "end": perf_counter()}
        try:
            values = evaluate(engine, model, path, targets, index, mode=mode, phases=timing)
        finally:
            if engine == "project":
                model.close()
        end = perf_counter()
        rounds.append((end - start) * 1000)
        phases.append(timing)
        if len(rounds) == 1:
            first = values
            stable = set(values)
        else:
            stable = {a for a in stable if values[a] == first[a] and type(values[a]) is type(first[a])}
        del model
    base = json.loads((work / "base.json").read_bytes())
    expected = {a: base["cells"][a] for a in targets if a in base["cells"]}
    # The frozen sample's Margin formulas require VBA, which this native wheel cannot run.
    unrun_vba = SAMPLE4_VBA_MARGIN if engine == "formualizer" and index == 4 else ()
    counts = outcome(expected, first, stable, phases[0].get("read_failures", ()), unrun_vba=unrun_vba)
    record = dict(ms=rounds, end=end, correct=counts["correct"], returned=sum(
        kind(first[a]) not in ("invalid", "missing") for a in expected), stable=len(stable),
        outcomes=counts, checked=len(expected), targets=len(targets), phases=phases, workbook_loads=repeat,
        startup_marker=ENTRY, setup_seconds=ready - ENTRY)
    if engine == "formualizer":
        record["formualizer_mode"] = mode
    if unrun_vba:
        record["vba_results"] = {addr: first[addr] for addr in targets if addr in unrun_vba and addr in first}
    if index in EDITS:
        addr, new = EDITS[index]
        edit_reference = json.loads((work / "edit.json").read_bytes())["cells"]
        changed = {addr: edit_reference[addr] for addr in targets}
        try:
            timings = [{"case": case} for case in ("original", "edit", "restore")]
            record["maintenance_phases"] = timings
            if engine == "project":
                tests = replay(path, targets, {addr: new}, timings, record)
            else:
                start = perf_counter()
                model = load(path)
                record["maintenance_load_seconds"] = perf_counter() - start
                record["maintenance_workbook_loads"] = 1
                tests = (evaluate(engine, model, path, targets, index, change, mode=mode, phases=timing)
                         for change, timing in zip((None, (addr, new), (addr, base["inputs"][addr])), timings,
                                                   strict=True))
            record["maintenance_outcomes"] = [outcome(ref, values, values, timing.get("read_failures", ()))
                                              for ref, values, timing in
                                              zip((expected, changed, expected), tests, timings, strict=True)]
            record["edit"] = all(row["correct"] == len(targets) for row in record["maintenance_outcomes"])
        except Exception as exc:
            record["edit"] = False
            print("maintenance", type(exc).__name__, str(exc)[:180])
    return record


def measure(engine, interpreter, path, index, mode="full", scope="all", repeat=REPEATS, destination=None):
    from tools.research.issue93.benchmark import monitor
    samples, errors, stop = [], [], Event()
    work = destination or path.parent.parent
    result = work / f"{engine}.json"
    timed_out = False
    command = [interpreter, "-m", "tools.research.samples24.benchmark", engine, str(path), str(index), str(result),
               mode, scope, str(repeat)]
    with (work / f"{engine}.log").open("w") as log:
        launched = perf_counter()
        child = subprocess.Popen(command,
                                 env={**os.environ, **THREAD_LIMITS, "PYTHONPATH": str(ROOT.parents[2] / "src")},
                                 stdout=log, stderr=log)
        sampler = Thread(target=monitor, args=(child.pid, stop, samples, errors))
        sampler.start()
        try:
            child.wait(timeout=180)
        except subprocess.TimeoutExpired:
            import psutil
            timed_out = True
            for proc in psutil.Process(child.pid).children(recursive=True):
                try:
                    proc.kill()
                except psutil.NoSuchProcess:
                    pass
            child.kill()
            child.wait()
        finally:
            stop.set()
            sampler.join()
    if errors or not samples:
        raise RuntimeError("No reliable RSS observations")
    data = (json.loads(result.read_bytes()) if not child.returncode else
            {"failure": "timeout" if timed_out else "process"})
    if (marker := data.pop("startup_marker", None)) is not None:
        data["startup_seconds"] = marker - launched
    end = data.pop("end", math.inf)
    data["mib"] = max((s["total_bytes"] for s in samples if s["end"] <= end), default=0) / 2**20 or None
    data.update(command=command, exit_code=child.returncode)
    if engine == "formualizer":
        data["formualizer_mode"] = mode
    return data


def run(out, other, mode="full"):
    if out.is_relative_to(ROOT.parents[2]):
        raise ValueError("Private records must stay outside the checkout")
    for i, row in enumerate(sources(), 1):
        work = out / str(i)
        path = uncached(row, work)
        for engine in ENGINES:
            dest = work / f"{engine}.stats"
            if dest.exists():
                if engine == "formualizer" and json.loads(dest.read_bytes()).get("formualizer_mode") != mode:
                    raise ValueError(f"{dest} is from a different or unrecorded mode; use a fresh output directory")
                continue
            data = measure(engine, sys.executable if engine == "project" else other, path, i, mode)
            dest.write_text(json.dumps(data))
            print(i, engine, data.get("correct"), data.get("failure"), data.get("edit"), flush=True)


def paired_sample12(out, interpreter):
    if out.is_relative_to(ROOT.parents[2]):
        raise ValueError("Private records must stay outside the checkout")
    path = uncached(sources()[11], out / "12")
    pair = out / "12" / "paired"
    results = {}
    for scope in ("sparse", "all"):
        runs = {mode: [] for mode in formualizer_engine.MODES}
        for round_no in range(REPEATS):
            modes = formualizer_engine.MODES if round_no % 2 == 0 else formualizer_engine.MODES[::-1]
            for mode in modes:
                dest = pair / scope / str(round_no + 1) / mode
                dest.mkdir(parents=True)
                data = measure("formualizer", interpreter, path, 12, mode, scope, 1, dest)
                (dest / "measurement.json").write_text(json.dumps(data))
                runs[mode].append(data)
        verified = all(run.get("correct") == run.get("targets") == run.get("checked")
                       and run.get("targets") for group in runs.values() for run in group)
        results[scope] = {"verified": verified, "runs": runs}
        if verified:
            results[scope]["median_load_to_result_ms"] = {
                mode: median(run["ms"][0] for run in group) for mode, group in runs.items()}
    (pair / "summary.json").write_text(json.dumps(results, indent=2))
    return all(result["verified"] for result in results.values())


if __name__ == "__main__":
    if len(sys.argv) >= 5 and sys.argv[1] in ENGINES + EXTRA:
        name, filename, number, dest, *options = sys.argv[1:]
        mode, scope, repeat = options or ("full", "all", REPEATS)
        try:
            record = worker(name, Path(filename), int(number), mode, scope, int(repeat))
        except Exception as exc:
            import traceback
            traceback.print_exc()
            cause = ("unsupported" if isinstance(exc, NotImplementedError) else
                     "missing" if isinstance(exc, formualizer_engine.MissingTargets) else type(exc).__name__)
            record = {"failure": cause, "reason": str(exc)}
        Path(dest).write_text(json.dumps(record))
    else:
        parser = argparse.ArgumentParser(description=__doc__)
        parser.add_argument("out", type=Path)
        parser.add_argument("interpreter")
        parser.add_argument("--formualizer-mode", choices=formualizer_engine.MODES, default="full")
        parser.add_argument("--paired-sample12", action="store_true")
        args = parser.parse_args()
        if args.paired_sample12:
            raise SystemExit(not paired_sample12(args.out.resolve(), args.interpreter))
        else:
            run(args.out.resolve(), args.interpreter, args.formualizer_mode)
