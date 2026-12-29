"""Run against private copies of the frozen fixtures under Linux. No model can read the answer file."""
import hashlib
import json
import os
from pathlib import Path
import shutil
import signal
import subprocess
import sys
from tempfile import TemporaryDirectory
from threading import Timer
from time import perf_counter_ns

from tools.research.samples24.benchmark import matches, THREAD_LIMITS

ROOT = Path.cwd()
SCRIPTS = Path(__file__).resolve().parent


def read_books():
    return json.loads(Path("original.json").read_bytes())["samples"]


def launch(command, tmp, log, env, stage):
    peak = tmp / (stage + ".rss")
    start = perf_counter_ns()
    with log.open("wb") as f:
        proc = subprocess.Popen(["/usr/bin/time", "-f", "%M", "-o", peak, *command], cwd=tmp, env=env,
                                stdout=f, stderr=subprocess.STDOUT, start_new_session=True)
        timer = Timer(180, os.killpg, (proc.pid, signal.SIGKILL))
        timer.start()
        proc.wait()
        timer.cancel()
        if proc.returncode == -signal.SIGKILL:
            return {"failure": "timeout"}
    if proc.returncode:
        lines = log.read_text(errors="replace").splitlines()
        print("FAIL", log.name, lines[-1][:120] if lines else proc.returncode, flush=True)
        return {"failure": stage}
    return {"ms": round((perf_counter_ns()-start)/1e6, 4), "mib": int(peak.read_text().strip())/1024}


def trial(engine, i, book, tmp):
    work = ROOT / "data" / str(i)
    source = tmp / book["name"]
    shutil.copyfile(work / source.name, source)
    assert hashlib.sha256(source.read_bytes()).hexdigest() == book["input_sha256"]
    for name in ("targets.json", "bindings.tsv", "io.toml"):
        shutil.copyfile(work / name, tmp / name)
    targets = json.loads((work / "targets.json").read_bytes())
    expected = json.loads((work / "base.json").read_bytes())["cells"]
    assert len(targets) == book["targets"] and len(set(targets) & expected.keys()) == book["checked"]
    if engine == "excel_grapher":
        (tmp / "types.json").write_text(json.dumps(["string" if isinstance(expected.get(a), str) else "float"
                                                   for a in targets]))
    env = {**os.environ, **THREAD_LIMITS}
    if engine in ("modelwright", "xl_translator", "excel_grapher"):
        env["PYTHONPATH"] = f"{ROOT}/eg:{ROOT}/addon:" + env["PYTHONPATH"]
    if engine == "excel2py":
        log = ROOT / "logs" / f"{engine}-{i}-convert.log"
        launch([sys.executable, ROOT / "excel2py/excel2py.py", source.name], tmp, log, env, "convert")
        if "No module named 'win32com'" in log.read_text(errors="replace"):
            return {"failure": "win32com"}
        raise RuntimeError(f"Recheck excel2py support before scoring: {log}")
    if engine in ("rust", "codcel", "afc", "excel_to_code"):
        from native import commands
        build, run = commands(engine, i, source, env)
    else:
        build, run = [[sys.executable, SCRIPTS/"worker.py", action, engine, str(i), source.name]
                      for action in ("convert", "run")]
    result = {}
    for stage, command in (("convert", build), ("run", run)):
        if stage == "run":
            source.unlink()
            assert not list(tmp.glob("*.xls*"))
        stats = launch(command, tmp, ROOT / "logs" / f"{engine}-{i}-{stage}.log", env, stage)
        if stage == "convert" and engine == "excel_to_code" and "failure" not in stats:
            if not (tmp / "ruby/sheet.rb").is_file():
                return {"failure": "no_artifact"}
            shutil.copyfile(tmp / "ruby/sheet.rb", tmp / "sheet.rb")
        if "failure" in stats:
            return {**result, "failure": stage + "_timeout" if stats["failure"] == "timeout" else stage}
        if stage == "convert":
            result.update(convert_ms=stats["ms"], convert_mib=stats["mib"])
        else:
            result["peak_mib"] = stats["mib"]
    if engine in ("rust", "codcel", "afc", "excel_to_code"):
        from native import outputs
        rows = outputs(engine, tmp, targets, i)
    else:
        rows = [json.loads((tmp/f"out{n}.json").read_bytes()) for n in range(6)]
    assert len(rows) == 6 and all(t > 0 for t, _ in rows)
    good = sum(a in expected and all(matches(expected[a], row.get(a)) for _, row in rows) for a in targets)
    return {**result, "correct": good, "run_ns": [t for t, _ in rows]}


if __name__ == "__main__":
    books = read_books()
    verify = sys.argv[1] == "--verify"
    if verify:
        sys.argv.pop(1)
    folder = ROOT / ("verified" if verify else "runs")
    folder.mkdir(exist_ok=True)
    (ROOT / "logs").mkdir(exist_ok=True)
    for engine in sys.argv[1].split(","):
        for index in map(int, sys.argv[2:]) if sys.argv[2:] else range(1, 25):
            book = books[index-1]
            if not book["checked"]:
                continue
            output = folder / f"{engine}-{index}.json"
            if verify:
                first = json.loads((ROOT / "runs" / output.name).read_bytes())
                if "correct" not in first:
                    continue
            if output.exists():
                continue
            with TemporaryDirectory(dir=ROOT) as path:
                result = trial(engine, index, book, Path(path))
            output.write_text(json.dumps(result))
            print(engine, index, result.get("failure", result.get("correct")), result.get("convert_ms"),
                  result.get("peak_mib"), flush=True)
