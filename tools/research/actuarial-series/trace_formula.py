"""Paper 4. Generate a two-month selector. Run Python only, including a writeback fixture."""

import argparse
import json
import math
from pathlib import Path
import runpy
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory

from openpyxl import Workbook

from excel_to_act.steps.step4.selector_hybrid import write_selector_hybrid
from excel_to_act.steps.step4.selector_model import _bind, write_selector_model

CELLS = "A1 B1 C1 D1 E1 A2 B2 C2 D2 A3 B3 C3 D3".split()
ARGS = ("M!A1", ["M!" + cell for cell in CELLS], 1, 3)
INPUTS = [(100, .2, .25, 1.125), (0, 0, 0, -1.125), (80, 1, 1, 0)]
# Hand-calculated rows, independent of the generated formulas. Signed zeros compare equal.
REF = {
    1: [1, 100, .2, .25, 1.13, 20, 20, 60, .2, 12, 12, 36, 67.8],
    2: [2, 0, 0, 0, -1.13, 0, 0, 0, 0, 0, 0, 0, 0],
    3: [3, 80, 1, 1, 0, 80, 0, 0, 1, 0, 0, 0, 0],
}


def workbook(path, *, round_last=False):
    book = Workbook()
    sheet = book.active
    sheet.title = "M"
    sheet["A1"] = 1
    for row, values in enumerate(INPUTS, 1):
        for col, value in enumerate(values, 10):
            sheet.cell(row, col, value)
    for dst, src in zip("BCD", "JKL", strict=True):
        sheet[dst + "1"] = f"=INDEX({src}1:{src}3,A1)"
    sheet["E1"] = "=ROUND(INDEX(M1:M3,A1),2)"
    for row, opening in enumerate(("B1", "C2"), 2):
        sheet[f"A{row}"] = f"={opening}*C1"
        sheet[f"B{row}"] = f"=({opening}-A{row})*D1"
        sheet[f"C{row}"] = f"=({opening}-A{row})*(1-D1)"
    sheet["D2"] = "=IF(B1=0,0,A2/B1)"
    sheet["D3"] = "=ROUND(C2*E1,2)" if round_last else "=C2*E1"
    book.save(path)
    book.close()


def expect(actual, expected):
    if actual != expected:
        raise AssertionError((actual, expected))


def read_plan(folder):
    plan = json.loads((folder / "plan.json").read_bytes())
    keys = ["cpu_steps", "device_steps", "device_targets", "inputs", "cached", "templates"]
    print(folder.name, {k: plan[k] for k in keys})
    return plan


def generate(root):
    source = root / "life.xlsx"
    workbook(source)
    _, steps, _ = _bind(source, *ARGS)
    print("C2", steps[6])
    for name in ("life.py", "life.rs"):
        write_selector_model(source, root / name, *ARGS)
    write_selector_hybrid(source, root / "hybrid", *ARGS)
    plan = read_plan(root / "hybrid")
    expect(plan["device_targets"], list(range(5, 13)))
    expect((plan["cpu_steps"], plan["device_steps"], plan["templates"]), (4, 8, 4))
    constants = json.loads((root / "hybrid/constants.json").read_bytes())
    expect(constants[9:15], [6, 2, 0, 4, 1., 2])
    expect("v[6] = ((v[0] - v[4]) * (1.0 - v[2]));" in (root / "life.rs").read_text(), True)
    expect("out[2] = v[6];" in (root / "hybrid/kernel.cu").read_text(), True)

    for name, rounded in (("amount", False), ("rounded", True)):
        path = root / (name + ".xlsx")
        workbook(path, round_last=rounded)
        write_selector_hybrid(path, root / name, "M!A1", ["M!D3"], 1, 3)
        plan = read_plan(root / name)
        expect((plan["cpu_steps"], plan["device_steps"]), (7, 0) if rounded else (4, 3))

    # A separate negative control. No unparenthesized power in the two-month workbook.
    book = Workbook()
    book.active.title = "M"
    book.active["A1"] = 2
    book.active["B1"] = "=A1^2^3"
    book.save(root / "power.xlsx")
    book.close()
    write_selector_hybrid(root / "power.xlsx", root / "power", "M!A1", ["M!B1"], 1, 3)
    body = (root / "power/kernel.cu").read_text()
    print("Power control", (root / "power/constants.json").read_text())
    print(next(line.strip() for line in body.splitlines() if "case 0:" in line))


class WritebackFixture:
    """Supply predetermined host buffers. No CUDA calls, timings or execution receipts."""

    def __init__(self, fault):
        self.blocks = []
        self.fault = fault

    def execute(self, group, packed, stats):
        size = group["id"]
        count = group["lanes"]
        self.blocks.append((size, count))
        data = packed[group["cached"]:]
        expect((len(data), data[0], group["members"]), (1 + size * 5, count, size * 9))
        expect(list(data[1 + count * 5:]), [0.] * ((size - count) * 5))
        result = [math.nan] * (size * 9)  # The host must ignore the padded lanes.
        for i in range(count):
            row = list(data[1 + i * 5:1 + (i + 1) * 5])
            ref = REF[row[0]]
            expect(row, ref[:5])
            result[9 * i:9 * i + 9] = [*ref[5:], 0.]
        stats["synchronized_round_trips"] += 1  # Test the host's counter check only.
        if self.fault == "swap":
            expect(count, 3)
            # Swap two complete simulated returns, including their zero status flags.
            result[:9], result[9:18] = result[9:18], result[:9]
        if count == 1:
            if self.fault == "short":
                result.pop()
            elif self.fault == "bad":
                result[8] = 1.
            elif self.fault == "nan":
                result[2] = math.nan
            elif self.fault == "silent":
                result[2] += 1.
        return result

    def close(self):
        pass


def check_swapped_rows(selector_model):
    """The host builds the IDs before writeback. Check the returned values by position."""
    ids = [1, 2, 3]
    expected = [REF[n] for n in ids]
    for fault in (None, "swap"):
        with selector_model() as runner:
            fixture = runner.device = WritebackFixture(fault)
            runner.stats = dict(pack_ns=0, writeback_ns=0, synchronized_round_trips=0,
                                reserved_peak_bytes=0)
            rows = runner._execute(ids, runner.plan["device_targets"])
            expect(fixture.blocks, [(4, 3)])
        expect([row[:5] for row in rows], [row[:5] for row in expected])
        differences = [(i, j) for i, (row, ref) in enumerate(zip(rows, expected, strict=True))
                       for j, (x, y) in enumerate(zip(row, ref, strict=True)) if x != y]
        expect(differences, [(i, j) for i in (0, 1) for j in range(5, 13)] if fault else [])
        closing = [row[CELLS.index("C2")] for row in rows]
        expect(closing, [0, 60, 0] if fault else [60, 0, 0])
        print("fixture only", fault or "control", "IDs", [row[0] for row in rows],
              "C2", closing, "mismatches", len(differences))


def check_python(root):
    def run(program):
        output = subprocess.check_output(
            [sys.executable, "-I", "-S", program], input="1\n2\n3\n", text=True
        )
        return [json.loads(line) for line in output.splitlines()]

    values = run(root / "life.py")
    print(*values, sep="\n")
    expect(values, list(REF.values()))
    for case in ("amount", "rounded"):
        amounts = run(root / case / "model.py")
        expect(amounts, [[ref[-1]] for ref in REF.values()])
        print(case, amounts)
    folder = root / "hybrid"
    if any(name in sys.modules for name in ("model", "device")):
        raise RuntimeError("Run this trace in a clean Python process.")
    sys.path.insert(0, str(folder))
    try:
        selector_model = runpy.run_path(str(folder / "batch.py"))["SelectorModel"]
    finally:
        sys.path.pop(0)
        for name in ("model", "device"):
            sys.modules.pop(name, None)
    ids = [2, 3, 1] * 43
    expected = [REF[n] for n in ids]
    with selector_model() as runner:
        expect(runner.run(ids), expected)
        expect(runner.stats["reason"], "small_batch")
        print("auto", runner.stats["device"], runner.stats["reason"])
    errors = {"short": "incomplete CUDA execution", "bad": "CUDA selector calculation failed",
              "nan": "non-finite output"}
    for fault in (None, *errors, "silent"):
        with selector_model() as runner:
            fixture = runner.device = WritebackFixture(fault)
            runner.stats = dict(pack_ns=0, writeback_ns=0, synchronized_round_trips=0,
                                reserved_peak_bytes=0)
            try:
                rows = runner._execute(ids, runner.plan["device_targets"])
            except (ValueError, RuntimeError) as error:
                expect(str(error), errors.get(fault))
                print("fixture only", fault, str(error))
            else:
                expect(fault in errors, False)
                differences = [(i, j) for i, (row, ref) in enumerate(zip(rows, expected, strict=True))
                               for j, (x, y) in enumerate(zip(row, ref, strict=True)) if x != y]
                expect(differences, [(128, 7)] if fault else [])
                print("fixture only", fault, "mismatches (zero-based)", differences)
            expect(fixture.blocks, [(128, 128), (128, 1)])
    check_swapped_rows(selector_model)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", type=Path, help="keep generated examples in a new directory")
    args = parser.parse_args()
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        generate(root)
        check_python(root)
        if args.out:
            shutil.copytree(root, args.out, ignore=shutil.ignore_patterns("__pycache__"))
    print("No desktop Excel, Rust compilation or CUDA execution.")


if __name__ == "__main__":
    main()
