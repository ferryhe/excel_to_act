"""Run each adapter against the same Excel calculation template without cached answers."""

import hashlib
import json
import os
from pathlib import Path
import shutil
import sys
from zipfile import ZipFile

from tools.research.samples24.benchmark import CELL, CACHE, FORMULA

ROOT = Path.cwd()
TARGETS = ["Results!" + col + "12" for col in [*"CDEFGHIJKLMNOPQRSTUVWXYZ", "AA", "AB", "AC"]]
INDEX = 25
INPUT = "Results!B5"


def stage(home, empty_value=b""):
    source = home / "model.xlsx"
    gate = json.loads((home / "excel.json").read_bytes())
    assert gate["source_sha256"] == hashlib.sha256(source.read_bytes()).hexdigest()
    assert gate["checked"] == 750000 and gate["maximum"] <= 1e-6
    strip_cache(source, "model.xlsx", empty_value)
    Path("bindings.tsv").write_text(INPUT + "\t1\t2\n" + "\n".join("number\t" + t for t in TARGETS))
    Path("targets.json").write_text(json.dumps(TARGETS))
    Path("types.json").write_text(json.dumps(["float"] * len(TARGETS)))
    with Path("io.toml").open("w") as f:
        for i, address in enumerate(TARGETS + [INPUT]):
            kind = "Input" if address == INPUT else "Output"
            label = "amount" if kind == "Input" else f"out{i}"
            f.write(
                f'[[io]]\nkind = "{kind}"\nsheet = "Results"\ncell = "{address.split("!")[1]}"\n'
                f'selected = true\nlabel = "{label}"\nfrom_marker = false\n'
            )
            if kind == "Input":
                f.write('field_option = "Required"\n')
            f.write("\n")


def strip_cache(source, output, empty_value=b""):
    with ZipFile(source) as src, ZipFile(output, "w") as dest:
        for part in src.infolist():
            data = src.read(part)
            if "/worksheets/" in part.filename and part.filename.endswith(".xml"):
                data = CELL.sub(lambda m: CACHE.sub(empty_value, m[0]) if FORMULA.search(m[0]) else m[0], data)
            dest.writestr(part, data)


def build(name):
    sys.setrecursionlimit(20000)
    from worker import convert
    from tools.research.samples24.reference import EDITS

    EDITS[INDEX] = (INPUT, 2)
    convert(name, INDEX, Path("model.xlsx"), TARGETS)


def measure(name):
    if name in ("project", "rust"):
        from standalone import measure as standalone_measure

        return standalone_measure(ROOT / "life", name)
    from native import commands
    from measure import launch

    home = ROOT / "life"
    dest = home / name
    dest.mkdir(exist_ok=True)
    os.chdir(dest)
    stage(home)
    os.chdir(ROOT)
    env = dict(os.environ)
    if name in ("excel_grapher", "modelwright", "xl_translator"):
        env["PYTHONPATH"] = f"{ROOT}/eg:{ROOT}/addon:" + env["PYTHONPATH"]
    if name in ("codcel", "afc", "excel_to_code"):
        cmd, replay = commands(name, INDEX, dest / "model.xlsx", env)
    elif name == "excel2py":
        cmd = [sys.executable, ROOT / "excel2py/excel2py.py", "model.xlsx"]
    else:
        cmd = [sys.executable, __file__, "build", name]
    stats = launch(cmd, dest, dest / "build.log", env, "convert")
    (dest / "stats.json").write_text(json.dumps(stats))
    print(name, stats, flush=True)
    if "failure" not in stats:
        (dest / "model.xlsx").unlink()
        if name in ("codcel", "afc", "excel_to_code"):
            if name == "excel_to_code" and (dest / "ruby/sheet.rb").exists():
                shutil.copyfile(dest / "ruby/sheet.rb", dest / "sheet.rb")
            run = launch(replay, dest, dest / "replay.log", env, "run")
            print(name, run, flush=True)
        else:
            cmd = [sys.executable, home / "batch.py", name]
            run = launch(cmd, dest, dest / "replay.log", env, "run")
        (dest / "run.json").write_text(json.dumps(run))


if __name__ == "__main__":
    if sys.argv[1] == "build":
        build(sys.argv[2])
    else:
        for engine in sys.argv[1:]:
            measure(engine)
