"""Compare two large synthetic models with desktop Excel outside the frozen leaderboard."""

from contextlib import closing
import json
from pathlib import Path
import sys

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps.step5.scenario_excel import capture_scenarios

from .benchmark import ROOT, evaluate, matches, setup, sources, uncached
from .quality import standalone
from .reference import prepare


EDITS = {11: {"Rent Roll!E2": 1290, "Rent Roll!B2": "Office", "Returns!C2": -1080},
         12: {"Inputs!B4": 3}}


def replay(index, directory):
    row = sources()[index - 1]
    _, targets, ranges = prepare(index, row, directory)
    source = uncached(row, directory)
    # Excel rejects the original containers. Expand shared masters before resaving
    # to preserve out-of-order followers and reused shared indices.
    native = directory / "native.xlsx"
    edited = directory / "edited.xlsx"
    with closing(load_formula_workbook(source)) as book:
        book.save(native)
        original = {}
        for address, value in EDITS[index].items():
            sheet, coordinate = address.rsplit("!", 1)
            cell = book[sheet][coordinate]
            original[address] = cell.value
            cell.value = value
        book.save(edited)
    scenarios = [dict(case_id=name, inputs=inputs, rates={}, targets={})
                 for name, inputs in (("original", original), ("edit", EDITS[index]), ("restore", original))]
    capture_scenarios(native, scenarios, ranges, output=directory)
    baseline = json.loads((directory / "original.json").read_bytes())["cells"]
    for scenario in scenarios:
        name = scenario["case_id"]
        expected = json.loads((directory / f"{name}.json").read_bytes())["cells"]
        changed = sum(not matches(baseline[a], expected[a]) for a in targets)
        if bool(changed) != (name == "edit"):
            raise ValueError(f"{index} {name}: ineffective edit or incomplete restore")
        path = edited if name == "edit" else source
        with closing(setup("project")(path)) as model:
            actual = evaluate("project", model, path, targets, index)
        wrong = [a for a in targets if not matches(expected[a], actual[a])]
        if wrong:
            raise ValueError(f"{index} {name}: {len(wrong)} mismatches, first {wrong[:5]}")
        if not standalone(path, targets, expected):
            raise ValueError(f"{index} {name}: standalone package differs from Excel")
        print(index, name, len(targets), "matched in both paths,", changed, "changed", flush=True)


if __name__ == "__main__":
    out = Path(sys.argv[1]).resolve()
    if out.is_relative_to(ROOT.parents[2]) or out.exists():
        raise ValueError("Use a new directory outside the checkout")
    sys.path.insert(0, str(ROOT.parents[2] / "tests"))
    for index in EDITS:
        replay(index, out / str(index))
