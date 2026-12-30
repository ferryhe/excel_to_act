"""Recompute the public #142 counts and optionally run 24 synthetic selector models."""

import argparse
from collections import Counter, defaultdict
import hashlib
import io
import json
import math
from pathlib import Path
import statistics
import subprocess
import sys
import tempfile

DATA = Path(__file__).resolve().parents[1] / "issue95/approved/cpu-workbooks.json"
EXCEL = {1, 5, 6, 9, 10, *range(13, 20)}
BACKENDS = ("project", "rust", "ruby")


def summarize(rows, key):
    checked = sum(row["checked"] for row in rows)
    correct = sum(row[key]["correct"] for row in rows)
    passed = sum(row[key]["correct"] == row["targets"] for row in rows)
    macro = statistics.mean(row[key]["correct"] / row["checked"] for row in rows)
    failed = [row for row in rows if row[key].get("failure") == "convert"]
    blocked = sum(row["checked"] for row in failed)
    print(f"{key}: books={passed}/{len(rows)}, checked={correct}/{checked} "
          f"({correct / checked:.4%}), mean={macro:.4%}, convert={blocked}, "
          f"executed={correct}/{checked - blocked}, convert IDs={[r['id'] for r in failed]}")


def history():
    data = json.loads(DATA.read_text(encoding="utf-8"))
    rows = data["workbooks"]
    ids = {r["id"] for r in rows}
    if (data["commit"] != "98c81243448e5b611a14ee0627e2ce0b913cdae6"
            or data["method"]["calls"] != 6 or len(rows) != 23 or ids != set(range(1, 25)) - {21}):
        raise ValueError("expected the frozen #142 sample")
    print("replay", data["commit"], "targets", sum(r["targets"] for r in rows))
    for label, skip in (("all", set()), ("drop 11", {11}), ("drop 12", {12}),
                        ("drop 11 and 12", {11, 12}), ("full references", {2, 3}),
                        ("Excel", ids - EXCEL), ("other references", EXCEL)):
        print(label)
        kept = [r for r in rows if r["id"] not in skip]
        for key in BACKENDS:
            summarize(kept, key)
    print("paired count differences", {
        r["id"]: r["project"]["correct"] - r["rust"]["correct"] for r in rows
        if r["project"]["correct"] != r["rust"]["correct"]
    })
    for label, group in (
        ("known variants", lambda r: 13 if 13 <= r["id"] <= 18 else r["id"]),
        ("same target file", lambda r: r["target_file_sha256"]),
    ):
        clusters = defaultdict(list)
        for r in rows:
            clusters[group(r)].append(r)
        print(label, [[r["id"] for r in g] for g in clusters.values() if len(g) > 1])
        for key in BACKENDS:
            rates = [statistics.mean(r[key]["correct"] == r["targets"] for r in g)
                     for g in clusters.values()]
            print(key, f"all pass={rates.count(1)}/{len(rates)}, mean={statistics.mean(rates):.4%}")


def families(blob, target_hash):
    from openpyxl import load_workbook
    from openpyxl.formula.translate import Translator

    book = load_workbook(io.BytesIO(blob), keep_links=False)
    coords, groups, calls = [], set(), defaultdict(set)
    counts = Counter()
    for sheet in book:
        for cell in sheet._cells.values():
            if cell.data_type != "f":
                continue
            coords.append(f"{sheet.title}!{cell.coordinate}")
            text = getattr(cell.value, "text", cell.value)
            expr = Translator(text, origin=cell.coordinate)
            signature = (sheet.title, type(cell.value).__name__, expr.translate_formula("JZZ100000"))
            groups.add(signature)
            names = {t.value[:-1].upper() for t in expr.get_tokens()
                     if t.type == "FUNC" and t.subtype == "OPEN"}
            for name in names:
                calls[name].add(signature)
                counts[name] += 1
    book.close()
    digest = hashlib.sha256(json.dumps(coords).encode()).hexdigest()
    if digest != target_hash:
        raise ValueError("formula coordinates differ from #142")
    print(len(coords), len(groups), digest)
    for name in sorted(calls):
        print(name, counts[name], len(calls[name]))


def inventory():
    root = DATA.parents[2] / "samples24"
    registry = json.loads((root / "catalog-export.json").read_bytes())["sources"]
    rows = {r["id"]: r for r in json.loads(DATA.read_bytes())["workbooks"]}
    for index in (10, 11, 12):
        meta = registry[index - 1]
        name = meta["publication"]["title"]
        print(index, name)
        blob = (root / "fixtures/formualizer" / (name + ".fixture")).read_bytes()
        if ("aggregates" not in meta["permissions"] or
                "workbook:" + hashlib.sha256(blob).hexdigest() != meta["sample_id"]):
            raise ValueError("fixture identity or permissions changed")
        families(blob, rows[index]["target_file_sha256"])


# Hand-derived expected outputs for n = 1, 2, 3. Never passed to the generator.
CASES = {
    "A": [
        ("100/(1+0.25)^A1", (80, 64, 51.2)),
        ("MIN(MAX(A1*50,75),125)", (75, 100, 125)),
        ("MOD(A1-4,2)", (1, 0, 1)),
        ("ROUND(-A1/8,2)", (-0.13, -0.25, -0.38)),
    ],
    "B": [
        ("-A1^2", (1, 4, 9)),
        ("(A1^2)^3", (1, 64, 729)),
        ("A1^(2^3)", (1, 256, 6561)),
        ("A1^2^3", (1, 64, 729)),
    ],
    "C": [
        ("IF(A1=1,7,12/(A1-1))", (7, 12, 6)),
        ("12/(A1-1)", ({"excel_error": "#DIV/0!"}, 12, 6)),
        ("IF(A1<=3,A1,ABS(A1))", (1, 2, 3)),
        ("IFERROR(12/(A1-1),7)", (7, 12, 6)),
    ],
    "D": [
        ("INDEX(D1:D3,A1)", (100, 120, 80)),
        ("INDEX(D1:E3,A1,2)", (1, 0.5, 0.25)),
        ("INDEX(D1:D2,A1)", (100, 120, {"excel_error": "#REF!"})),
        ("OFFSET(D1,A1-1,0)", (100, 120, 80)),
    ],
    "E": [
        ("A1*SUM(D1:D3)", (300, 600, 900)),
        ("A1*SUMPRODUCT(D1:D3,E1:E3)", (180, 360, 540)),
        ("A1*SUMPRODUCT(D1:D3,E1:E3,F1:F3)", (300, 600, 900)),
        ("A1*SUMPRODUCT(D1:D3,E1:E2)", ({"excel_error": "#VALUE!"},) * 3),
    ],
    "F": [
        ("A1>1", (False, True, True)),
        ('A1&"年"', ("1年", "2年", "3年")),
        ("ROUND(-A1/8,H1)", (-0.13, -0.25, -0.38)),
        ("A1*SUM(D1,D2,D3)", (300, 600, 900)),
    ],
}


def run_case(command, expected):
    # Isolate each input so that a failing CLI request cannot hide later observations.
    results, states = [], []
    for n, ref in enumerate(expected, 1):
        proc = subprocess.run(command, input=f"{n}\n", capture_output=True, text=True, timeout=10)
        if proc.returncode:
            results.append(proc.stderr.strip().splitlines()[-1] if proc.stderr else proc.returncode)
            states.append("exit")
            continue
        value, = json.loads(proc.stdout)
        results.append(value)
        if type(ref) in (int, float):
            match = (type(value) in (int, float) and math.isfinite(value) and
                     math.isclose(value, ref, abs_tol=1e-9, rel_tol=1e-9))
        else:
            match = type(ref) is type(value) and value == ref
        states.append("match" if match else "mismatch")
    print("  ", Path(command[-1]).name, results, states)
    return states


def challenge(rust):
    from openpyxl import Workbook
    from excel_to_act.steps.step4.selector_model import _bind, write_selector_model

    totals = Counter()
    for family, cases in CASES.items():
        counts = Counter()
        for i, (formula, expected) in enumerate(cases, 1):
            print(f"{family}{i}", "=" + formula, "expected", expected)
            with tempfile.TemporaryDirectory() as folder:
                source = Path(folder) / "case.xlsx"
                book = Workbook()
                sheet = book.active
                sheet.title = "M"
                sheet["A1"], sheet["B1"], sheet["H1"] = 1, "=" + formula, 2
                for j, row in enumerate([(100, 1, 1), (120, 0.5, 2), (80, 0.25, 4)], 1):
                    for col, value in zip("DEF", row, strict=True):
                        sheet[f"{col}{j}"] = value
                book.save(source)
                book.close()
                args = ("M!A1", ["M!B1"], 1, 3)
                try:
                    _bind(source, *args)
                except ValueError as exc:
                    print("   bind rejection", exc)
                    counts["rejected"] += 1
                    continue
                py, rs = source.with_suffix(".py"), source.with_suffix(".rs")
                for path in (py, rs):
                    write_selector_model(source, path, *args)
                source.unlink()
                counts["generated pairs"] += 1
                if family == "B":
                    for path in (py, rs):
                        print(next(s.strip() for s in path.read_text().splitlines() if "v[0] =" in s))
                states = run_case([sys.executable, "-I", "-S", str(py)], expected)
                counts.update("py " + s for s in states)
                if all(s == "match" for s in states):
                    counts["py all pass"] += 1
                if rust:
                    exe = rs.with_suffix(".exe")
                    subprocess.run(["rustc", "--edition=2021", "-O", str(rs), "-o", str(exe)],
                                   check=True, timeout=60)
                    counts.update("rs " + s for s in run_case([str(exe)], expected))
        print(family, dict(counts))
        totals.update(counts)
    print("total", dict(totals))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--families", action="store_true", help="count formula copies in 10-12")
    parser.add_argument("--probe", action="store_true", help="generate both and run Python")
    parser.add_argument("--rust", action="store_true", help="also compile and run Rust")
    options = parser.parse_args()
    history()
    if options.families:
        inventory()
    if options.probe or options.rust:
        challenge(options.rust)
