"""Paired #121 benchmark. Workbook, expected cells and outputs stay private."""
from collections import Counter
import hashlib
import json
import os
from pathlib import Path
import shutil
from statistics import median
import subprocess
import sys
from tempfile import TemporaryDirectory
from time import perf_counter_ns
from zipfile import ZipFile

from native import timed_rust_source
from tools.research.samples24.benchmark import CACHE, CELL, FORMULA, matches, THREAD_LIMITS

ROOT = Path.cwd()
SOURCE = Path(os.environ["ISSUE121_REPO"])
UNIFORM = SOURCE / "tools/research/samples24/uniform"
PY = sys.executable
ENV = {**os.environ, **THREAD_LIMITS, "PYTHONDONTWRITEBYTECODE": "1"}
BINARY = Path(ENV["CARGO_TARGET_DIR"]) / "release/excel-to-act-model"
BUILD = ["cargo", "build", "--manifest-path", "rust/Cargo.toml", "--quiet",
         "--locked", "--offline", "--release", "-j", "1"]


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2, allow_nan=False) + "\n")


def timed(command, cwd, label):
    started = perf_counter_ns()
    log = cwd / (label + ".log")
    usage = cwd / (label + ".rss")
    with log.open("wb") as stream:
        proc = subprocess.run(["timeout", "--kill-after=2", "180", "/usr/bin/time", "-o", usage,
                               "-f", "%M", *command], cwd=cwd, env=ENV, stdout=stream,
                              stderr=subprocess.STDOUT, check=False)
    elapsed_ms = (perf_counter_ns() - started) / 1e6
    stats = {"ms": elapsed_ms}
    if usage.exists() and (lines := usage.read_text().splitlines()):
        stats["peak_mib"] = int(lines[-1]) / 1024
    if proc.returncode:
        stats["status"] = "timeout" if proc.returncode in (124, 137) else "error"
        stats["diagnostic"] = log.read_text(errors="replace").splitlines()[-1] if log.stat().st_size else ""
    return stats


def source_sizes(crate):
    entries = sorted(path for path in crate.rglob("*") if path.is_file())
    sources = [path for path in entries if path.suffix in (".py", ".rs")]
    static = [path for path in entries if path not in sources and path.name not in ("Cargo.lock", "Cargo.toml")]
    return {"source_bytes": sum(path.stat().st_size for path in sources),
            "source_files": {path.relative_to(crate).as_posix(): path.stat().st_size for path in sources},
            "artifact_sha256": {path.relative_to(crate).as_posix(): hashlib.sha256(path.read_bytes()).hexdigest()
                                for path in entries},
            "static_bytes": sum(path.stat().st_size for path in static),
            "package_bytes": sum(path.stat().st_size for path in entries)}


def rust_rows(log, targets):
    rows = []
    for line in log.read_text().splitlines():
        index, raw = line.split("\t", 1)
        if index == "ns":
            rows.append((int(raw), {}))
        else:
            assert targets[int(index)] not in rows[-1][1]
            rows[-1][1][targets[int(index)]] = json.loads(raw)
    return rows


def prepare(work, index, book):
    private = Path(os.environ["ISSUE121_DATA"]) / "data" / str(index)
    source = work / book["name"]
    shutil.copyfile(private / source.name, source)
    source_sha = hashlib.sha256(source.read_bytes()).hexdigest()
    assert source_sha == book["input_sha256"], (index, "input SHA-256")
    with ZipFile(source) as archive:
        for name in archive.namelist():
            if "/worksheets/" in name and name.endswith(".xml"):
                for cell in CELL.finditer(archive.read(name)):
                    if FORMULA.search(cell[0]) and (value := CACHE.search(cell[0])):
                        assert not value[1], (index, "nonempty formula cache")
    shutil.copyfile(private / "targets.json", work / "targets.json")
    targets = json.loads((work / "targets.json").read_bytes())
    expected = json.loads((private / "base.json").read_bytes())["cells"]
    assert len(targets) == len(set(targets)) == book["targets"]
    assert len(set(expected) & set(targets)) == book["checked"]
    return source, source_sha, targets, expected


def sample(work, engine, index, book):
    source, source_sha, targets, expected = prepare(work, index, book)
    args = [PY, UNIFORM / "worker.py"]
    stats = {"name": book["name"], "input_sha256": source_sha, "checked": book["checked"], "targets": len(targets)}
    stats["convert"] = timed([*args, "convert", engine, str(index), source.name], work, "convert")
    if "status" in stats["convert"]:
        return stats
    if engine == "rust":
        crate = work / "rust"
        stats.update(source_sizes(crate))
        if (crate / "schedule.json").exists():
            stats["generation"] = json.loads((crate / "schedule.json").read_bytes())
        main = crate / "src/main.rs"
        code = main.read_text()
        stats["unrolled_pushes"] = code.count("values.push(")
        main.write_text(timed_rust_source(code))
        stats["compile"] = timed(BUILD, work, "compile")
        if "status" in stats["compile"]:
            return stats
        command = [BINARY]
        stats["executable_bytes"] = command[0].stat().st_size
    else:
        stats.update(source_sizes(work / "package"))
        command = [*args, "run", engine, str(index), source.name]
    source.unlink()
    assert not list(work.glob("*.xls*"))
    stats["run"] = timed(command, work, "run")
    if "status" in stats["run"]:
        return stats
    rows = (rust_rows(work / "run.log", targets) if engine == "rust"
            else [json.loads((work / f"out{n}.json").read_bytes()) for n in range(6)])
    assert len(rows) == 6 and all(elapsed > 0 for elapsed, _ in rows)
    assert all(set(targets) == row.keys() for _, row in rows)
    decisions = [(a, all(a in expected and matches(expected[a], row[a]) for _, row in rows)) for a in targets]
    run_ns = [elapsed for elapsed, _ in rows]
    stats.update(correct=sum(ok for _, ok in decisions), first_difference=next((a for a, ok in decisions if not ok), None),
                 samples_ns=run_ns, first_ns=run_ns[0], warm_ns=median(run_ns[1:]))
    return stats


def samples(out):
    index_filter = set(map(int, sys.argv[3:]))
    engine_filter = os.environ.get("ISSUE121_ENGINE")
    if engine_filter not in (None, "rust", "project"):
        raise SystemExit("ISSUE121_ENGINE must be rust or project")
    books = json.loads((Path(os.environ["ISSUE121_DATA"]) / "original.json").read_bytes())["samples"]
    for index, book in enumerate(books, start=1):
        if not book["checked"] or index_filter and index not in index_filter:
            continue
        for engine in ("rust", "project"):
            if engine_filter and engine != engine_filter:
                continue
            with TemporaryDirectory(dir=out) as path:
                stats = sample(Path(path), engine, index, book)
            write_json(out / f"{index:02d}-{engine}.json", stats)
            print(index, book["name"], engine, stats.get("correct", stats["convert"].get("status")),
                  stats["targets"], round(stats["convert"]["ms"], 2), flush=True)


def shared(out):
    from excel_parity_support import read_source, source_programs, standalone_plan
    from excel_to_act.steps.step4.modular_bundle import _named_bindings, _source_index
    from excel_to_act.steps.step4.modular_compiler import _address_key, compile_mapped_families, render_grouped_driver

    books = json.loads((Path(os.environ["ISSUE121_DATA"]) / "original.json").read_bytes())["samples"]
    index, book = next((i, b) for i, b in enumerate(books, 1) if b["name"] == "shared_formula_loading.xlsx")
    with TemporaryDirectory(dir=out) as work:
        source, digest, targets, _ = prepare(Path(work), index, book)
        _, trace = read_source(source, targets, complete_arrays=True)
    raw = {c["address"]: c["value"] for c in trace["cells"] if c["role"] == "source_value"}
    plan = standalone_plan(trace, raw)
    groups = plan["source_mappings"]
    members = Counter(_address_key(a) for g in groups for a in g["source_members"])
    assert set(map(_address_key, targets)) == members.keys() and set(members.values()) == {1}
    by_address, _ = _source_index(plan)
    names = _named_bindings(plan, by_address, {_address_key(a) for a in raw})
    compilation = compile_mapped_families(
        plan, trace, lambda name, *_: f"runtime.lookup_name(values, {name.casefold()!r})",
        source_programs(trace), named_bindings=names)
    render_grouped_driver(plan, compilation)
    write_json(out / "groups.json", {
        "input_sha256": digest, "mapped_formula_members": len(members), "declared_groups": len(groups),
        "multi_member_groups": sum(g["member_count"] > 1 for g in groups),
        "variant_exceptions": len(compilation["member_function_exceptions"]),
        "body_count_python": len(compilation["functions"]),
        "loops_python": sum(s["loop_axis"] is not None
                            for steps in compilation["emitted_schedule"].values() for s in steps),
    })


def selector(out):
    life = out / "life"
    life.mkdir()
    for name in ("model.xlsx", "excel.json", "expected.npy"):
        shutil.copyfile(Path(os.environ["ISSUE121_DATA"]) / "life" / name, life / name)
    subprocess.run([PY, UNIFORM.parent / "life10k/trial.py", "rust", "project"], cwd=out, env=ENV, check=True)
    for command in (["life/rust/model"], [PY, "-I", "-S", "-B", "life/project/model.py"]):
        for value in (0, 30001, 2.5):
            invalid = subprocess.run(command, input=f"{value}\n", capture_output=True, text=True,
                                     cwd=out, env=ENV, timeout=180, check=False)
            assert invalid.returncode and invalid.stderr and not invalid.stdout


def synthetic(out, rows):
    from openpyxl import Workbook

    folder = out / str(rows)
    folder.mkdir()
    source = folder / "copy.xlsx"
    fixtures = ROOT / "synthetic-fixtures"
    fixtures.mkdir(exist_ok=True)
    fixed = fixtures / f"{rows}.xlsx"
    if not fixed.exists():
        book = Workbook()
        book.active.title = "Main"
        for i in range(1, rows + 1):
            book.active.cell(i, 1, i)
            book.active.cell(i, 2, f"=A{i}+10")
        book.save(fixed)
        book.close()
    shutil.copyfile(fixed, source)
    results = folder / "targets.json"
    targets = [f"Main!B{i}" for i in range(1, rows + 1)]
    write_json(results, targets)
    stats = {"rows": rows, "input_sha256": hashlib.sha256(source.read_bytes()).hexdigest()}
    stats["convert"] = timed([sys.executable, __file__, "generate", source], folder, "convert")
    assert "status" not in stats["convert"], stats
    crate = folder / "rust"
    stats.update(source_sizes(crate))
    code = (crate / "src/main.rs").read_text()
    stats["unrolled_pushes"] = code.count("values.push(")
    body = code.split("fn run_0()", 1)[1].split("const TARGETS")[0]
    stats.update(loops=body.count("for i in "), bodies=body.count("binary("))
    if (crate / "schedule.json").is_file():
        assert stats["loops"] == stats["bodies"] == 1 and "if " not in body and "match " not in body
    stats["compile"] = timed(BUILD, folder, "compile")
    assert "status" not in stats["compile"], stats
    stats["executable_bytes"] = BINARY.stat().st_size
    source.unlink()
    for i in range(6):
        phase = f"run-{i}"
        stats[phase] = timed([BINARY, crate / "requests/0.json"], folder, phase)
        assert "status" not in stats[phase], stats
        payload = json.loads((folder / (phase + ".log")).read_text())
        assert payload["targets"] == {name: index + 10 for index, name in enumerate(targets, 1)}, payload.keys()
    return stats


if __name__ == "__main__":
    action, output = sys.argv[1:3]
    if action == "generate":
        from excel_parity_support import read_source, source_programs
        from tools.research.samples24.project_replay import rust_probe

        targets = json.loads(Path("targets.json").read_bytes())
        _, trace = read_source(Path(output), targets, complete_arrays=True)
        rust_probe(trace, source_programs(trace), targets, Path("rust"))
    elif action in ("synthetic", "samples", "shared", "selector"):
        directory = Path(output).resolve()
        directory.mkdir()
        if action == "synthetic":
            write_json(directory / "summary.json", [synthetic(directory, rows) for rows in (106, 1060)])
        else:
            {"samples": samples, "shared": shared, "selector": selector}[action](directory)
    else:
        raise SystemExit("Expected synthetic, samples, shared or selector and a new output directory")
