"""Matched saved/same/switch/change/restore reads for Issue #102's independent models."""

import argparse
from contextlib import closing
from hashlib import sha256
import json
from pathlib import Path
from time import perf_counter

from openpyxl import Workbook
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator, _json_value


def save(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, default=str, indent=2) + "\n", encoding="utf-8")


def position(address):
    sheet, cell = address.rsplit("!", 1)
    row, column = coordinate_to_tuple(cell)
    return {"sheet": sheet, "row": row, "column": column}


def workbook(path, layout):
    book = Workbook()
    if layout == "issue":
        main = book.active
        main.title = "Main"
        selector = "Main!A1"
        values = {"A1": 1, "B1": 10, "C1": 20, "A3": 1, "B3": 70, "A4": 2, "B4": 90,
                  "D1": "=IF(A1=1,B1,C1)", "E1": "=VLOOKUP(A1,A3:B4,2,FALSE)",
                  "F1": "=IF(A1=1,B1,1/0)"}
        for cell, value in values.items():
            main[cell] = value
        targets = {"condition": "Main!D1", "lookup": "Main!E1", "error_branch": "Main!F1"}
        probe_cells = ["Main!A1", "Main!B1", "Main!C1", "Main!A3:B4", "Main!D1:F1"]
    else:
        input_sheet = book.active
        input_sheet.title = "Input Deck"
        rates = book.create_sheet("Rate Shelf")
        out = book.create_sheet("Settlement")
        selector = "Input Deck!G9"
        input_sheet["G9"] = 1
        rates["D7"], rates["E7"], rates["D8"], rates["E8"] = 2, 82, 1, 37
        rates["H11"], rates["H12"] = 4, 9
        rates["K17"], rates["K18"] = 11, 29
        book.defined_names.add(DefinedName("SettlementMode", attr_text="'Input Deck'!$G$9"))
        out["C8"] = "='Rate Shelf'!K17*2"
        out["C10"] = "='Rate Shelf'!K18+3"
        out["K12"] = "=IF(SettlementMode=1,C8,C10)"
        out["K13"] = "=IF(SettlementMode=2,1/0,C8)"
        out["K14"] = "=VLOOKUP(SettlementMode,'Rate Shelf'!D7:E8,2,FALSE)"
        out["K15"] = "=SUM(OFFSET('Rate Shelf'!H11,SettlementMode-1,0,1,1))"
        out["M21"] = ArrayFormula(ref="M21:N21", text="=TRANSPOSE('Rate Shelf'!H11:H12)")
        out["Q9"] = "=IF(FALSE,Q9+1,K12)"
        out["Q10"] = "=Q10+1"
        targets = {"condition": "Settlement!K12", "lookup": "Settlement!K14",
                   "error_branch": "Settlement!K13", "dynamic": "Settlement!K15",
                   "array_anchor": "Settlement!M21", "array_follower": "Settlement!N21",
                   "inactive_cycle": "Settlement!Q9", "active_cycle": "Settlement!Q10"}
        probe_cells = ["Input Deck!G9", "Rate Shelf!D7:E8", "Rate Shelf!H11:H12",
                       "Rate Shelf!K17:K18", "Settlement!C8", "Settlement!C10",
                       "Settlement!K12:K15", "Settlement!M21:N21", "Settlement!Q9:Q10"]
    book.save(path)
    target_rows = []
    for name, address in targets.items():
        sheet, cell = address.rsplit("!", 1)
        formula = book[sheet][cell].value
        target_rows.append({"id": name, "address": address, **position(address),
                            "formula": formula.text if isinstance(formula, ArrayFormula) else formula})
    scenario_values = (("saved", 1), ("unchanged", 1), ("switch", 2), ("restore", 1))
    scenarios = [{"id": name, "edits": [] if name in {"saved", "unchanged"}
                  else [{**position(selector), "value": value}]}
                 for name, value in scenario_values]
    spec = {"workbook_sha256": sha256(path.read_bytes()).hexdigest(), "scenarios": scenarios,
            "targets": target_rows, "external_overrides": []}
    return spec, selector, dict(scenario_values), probe_cells


def project(path, spec):
    edits = {}
    results = []
    for scenario in spec["scenarios"]:
        start = perf_counter()
        for edit in scenario["edits"]:
            edits[edit["sheet"], edit["row"], edit["column"]] = edit["value"]
        with closing(FormulaEvaluator(path, track_branch_sites=True)) as evaluator:
            for (sheet, row, column), value in edits.items():
                evaluator.workbook[sheet].cell(row, column).value = value
            ordered = {}
            cold_target_seconds = {}
            for target in spec["targets"]:
                sheet, row, col = (target[key] for key in ("sheet", "row", "column"))
                t = perf_counter()
                try:
                    ordered[target["id"]] = _json_value(
                        evaluator.evaluate_cell(sheet, row, col, dependency=False))
                except CalculationBlocked as exc:
                    ordered[target["id"]] = {"blocked": str(exc)}
                cold_target_seconds[target["id"]] = perf_counter() - t
            end = perf_counter()
            cache_before = len(evaluator.cache)
            warm_start = perf_counter()
            for target in spec["targets"]:
                value = ordered[target["id"]]
                if isinstance(value, dict) and "blocked" in value:
                    continue
                sheet, row, col = (target[key] for key in ("sheet", "row", "column"))
                assert _json_value(evaluator.evaluate_cell(sheet, row, col, dependency=False)) == ordered[target["id"]]
            warm = perf_counter() - warm_start
            assert len(evaluator.cache) == cache_before
            results.append({"scenario": scenario["id"], "values": ordered,
                            "complete_call_seconds": end - start, "same_evaluator_cached_seconds": warm,
                            "cold_target_seconds": cold_target_seconds, "cache_entries": cache_before,
                            "cells": evaluator.cells, "edges": list(evaluator.edges.values()),
                            "branches": evaluator.branches, "lookups": evaluator.lookups,
                            "names": list(evaluator.names.values()), "dynamic_ranges": evaluator.dynamic_ranges})
    return results


def wheel(path, spec, trace):
    from formualizer import Workbook as NativeWorkbook
    from tools.research.issue93.engines import normalize
    start = perf_counter()
    runtime = NativeWorkbook.from_path(str(path), backend="native")
    load_seconds = perf_counter() - start
    rows = []
    for scenario in spec["scenarios"]:
        start = perf_counter()
        for edit in scenario["edits"]:
            runtime.set_values(edit["sheet"], edit["row"], edit["column"], [[edit["value"]]])
        values = runtime.evaluate_cells([(row["sheet"], row["row"], row["column"]) for row in spec["targets"]])
        end = perf_counter()
        row = {"scenario": scenario["id"], "values": {target["id"]: normalize(value, "formualizer") for target, value in
                                                      zip(spec["targets"], values, strict=True)},
               "complete_call_seconds": end - start}
        if trace:
            for target in spec["targets"]:
                address = target["address"]
                row.setdefault("static", {})[address] = runtime.trace([address]).to_dict()
                row.setdefault("truncated", {})[address] = runtime.trace([address], max_nodes=1, max_links=1).to_dict()
        rows.append(row)
    return {"load_seconds": load_seconds, "scenarios": rows}


def main():
    cli = argparse.ArgumentParser()
    cli.add_argument("directory", type=Path)
    cli.add_argument("operation", choices=("prepare", "native", "python", "wheel", "static", "combined"))
    cli.add_argument("layout", choices=("issue", "restructured", "issue93"))
    args = cli.parse_args()
    folder = args.directory / args.layout
    path = folder / "input.xlsx"
    if args.operation in {"prepare", "native"}:
        folder.mkdir(exist_ok=True, parents=True)
        if args.operation == "native" and path.exists():
            spec = json.loads((folder / "spec.json").read_text(encoding="utf-8"))
            captures = json.loads((folder / "capture.json").read_text(encoding="utf-8"))
            assert sha256(path.read_bytes()).hexdigest() == spec["workbook_sha256"]
        else:
            spec, selector, values, cells = workbook(path, args.layout)
            save(folder / "spec.json", spec)
            captures = {"cases": [{"case_id": name, "inputs": {selector: value}, "rates": {},
                                   "targets": {item["id"]: item["address"] for item in spec["targets"]
                                               if item["id"] != "active_cycle"}}
                                  for name, value in values.items()], "cells": cells}
            save(folder / "capture.json", captures)
        if args.operation == "native":
            from excel_to_act.steps.step5.scenario_excel import capture_scenarios
            capture_scenarios(path, captures["cases"], captures["cells"], output=folder / "native")
        return
    spec = json.loads((folder / "spec.json").read_text(encoding="utf-8"))
    assert sha256(path.read_bytes()).hexdigest() == spec["workbook_sha256"]
    if args.operation == "combined":
        baseline = project(path, spec)
        result = wheel(path, spec, False)
        for lhs, rhs in zip(baseline, result["scenarios"], strict=True):
            assert lhs["scenario"] == rhs["scenario"]
            rhs["complete_call_seconds"] += lhs["complete_call_seconds"]
    else:
        result = project(path, spec) if args.operation == "python" else wheel(path, spec, args.operation == "static")
    print(json.dumps(result, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
