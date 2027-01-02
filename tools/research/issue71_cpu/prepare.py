"""Build an isolated derivative of the reviewed synthetic workbook and capture native Excel."""

import argparse
from contextlib import closing
from datetime import datetime, timezone
import hashlib
import json
import os
from pathlib import Path
import sys
import time

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from excel_to_act import __version__
from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.calculation_plan import _optimization
from excel_to_act.steps.step3.calculation import FormulaEvaluator
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files
from excel_to_act.steps.step5.scenario_excel import capture_scenarios

from design import (
    AXES, BRANCH_SITE, FIRST_ROW, LAST_ROW, OUTPUT, PERIODS, PRESET_REQUESTS, PROJECTION, RAW, TARGETS,
    VECTORS, VERSION, canonical, digest, matrix, native_request, projection_formulas,
)


HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
FIXTURE = ROOT / "tests/fixtures/excel_parity/term_life.xlsx"


def create_workbook(destination):
    with closing(load_workbook(FIXTURE)) as book:
        mortality = [tuple(book["Rates"][f"{col}{row}"].value for col in "BC")
                     for row in range(2, 7)]
        small, large = (matrix(sample, mortality) for sample in ("small", "large"))
        main = book["Main"]
        main["A3"] = main["B3"] = main["A4"] = main["B4"] = None
        book.create_sheet("Scenario").append(["Mortality", "Lapse", "Discount"])
        request = native_request(small[0])
        for address, value in (request["inputs"] | request["rates"]).items():
            sheet, coordinate = address.split("!")
            book[sheet][coordinate] = value
        main["B9"] = "=B6*B8"
        for name, col in PROJECTION.items():
            main[f"{col}11"] = name
        for row in range(FIRST_ROW, LAST_ROW + 1):
            main[f"A{row}"] = row - FIRST_ROW + 1
            for name, formula in projection_formulas(row).items():
                main[f"{PROJECTION[name]}{row}"] = formula
        for name, formula in zip(list(TARGETS)[1:], (
            f"=SUM(H{FIRST_ROW}:H{LAST_ROW})", f"=SUM(I{FIRST_ROW}:I{LAST_ROW})",
            f"=SUM(J{FIRST_ROW}:J{LAST_ROW})", f"=F{LAST_ROW}", f"=SUM(L{FIRST_ROW}:L{LAST_ROW})",
        ), strict=True):
            main[TARGETS[name].split("!")[1]] = formula
        book.save(destination)
    return small, large


def source_trace(workbook):
    with closing(FormulaEvaluator(workbook)) as evaluator:
        evaluator.evaluate_cell("Main", 9, 2)
        for row in range(FIRST_ROW, LAST_ROW + 1):
            for col in PROJECTION.values():
                evaluator.evaluate_cell("Main", *coordinate_to_tuple(f"{col}{row}"))
        for address in list(TARGETS.values())[1:]:
            evaluator.evaluate_cell("Main", *coordinate_to_tuple(address.split("!")[1]))
        return {"source_sha256": digest(workbook), "cells": list(evaluator.cells.values()),
                "edges": list(evaluator.edges.values()), "lookups": evaluator.lookups,
                "branches": evaluator.branches, "dynamic_ranges": evaluator.dynamic_ranges}


def build_bundle(out, workbook, *, research_variant=None):
    # Use the same experimental design adapter used by native term-life parity tests.
    sys.path.insert(0, str(ROOT / "tests"))
    try:
        from excel_parity_support import build_plan, cell
    finally:
        sys.path.pop(0)

    trace = source_trace(workbook)
    planned_projection = {f"Main!{PROJECTION[name]}{row}": formula
                          for row in range(FIRST_ROW, LAST_ROW + 1)
                          for name, formula in projection_formulas(row).items()}
    traced_formulas = {member["address"]: member["formula"] for member in trace["cells"]
                       if member["role"] == "calculated_formula"}
    expected_projection = {address: traced_formulas.get(address) for address in planned_projection}
    branch_addresses = {branch["formula_cell"] for branch in trace["branches"]}
    expected_branches = {f"Main!N{row}" for row in range(FIRST_ROW, LAST_ROW + 1)}
    if (planned_projection != expected_projection or trace["lookups"] or trace["dynamic_ranges"]
            or branch_addresses != expected_branches
            or traced_formulas.keys() != planned_projection.keys() | TARGETS.values()):
        raise ValueError("Source trace differs from the finite, case-local projection and summary")
    plan, bindings = build_plan(trace, RAW, OUTPUT)
    plan["reference_resolution"] = {"named_references": [
        {"name": name, "kind": "variable_coordinate", "variable_id": name, "indices": []}
        for name in TARGETS
    ]}
    for variable in plan["variables"]:
        if variable["variable_id"] == "closing":
            variable["equation_segments"][0].update(execution="ascending_recurrence",
                recurrence_group="in_force", snapshot_before_update=True)
    profile = {"source_sha256": trace["source_sha256"], "families": [
        {"family_id": item["source_family_id"], "member_count": item["member_count"],
         "source_members": item["source_members"]} for item in plan["source_mappings"]
    ]}
    paths = {}
    for name, payload in (("design", plan), ("profile", profile), ("trace", trace)):
        paths[name] = out / f"{name}.json"
        paths[name].write_bytes(canonical(payload))
    raw = {}
    with closing(load_workbook(workbook)) as book:
        for name in RAW:
            raw.update({address: cell(book, address).value for address in bindings[name]})
    objects = []
    for name in RAW:
        vector = name in VECTORS or name == "period"
        objects.append({"variable_id": name, "logical_name": name,
                        "mutability": "immutable" if name == "period" else "mutable",
                        "shape": [PERIODS] if vector else [], "axes": AXES if vector else [],
                        "value_type": "integer" if name in {"age", "term", "period"} else "number",
                        "required": True, "default_policy": {"status": "none"},
                        "allowed_range": {"status": "declared", "minimum": 1, "maximum": PERIODS}
                                         if name == "term" else {"status": "unbounded"}})
    trace_sha = digest(paths["trace"])
    design_sha = digest(paths["design"])
    source_sha = trace["source_sha256"]
    interface = {
        "schema_version": "step3.tool_interface.v1", "contract_readiness": {"status": "defined"},
        "bindings": {"source": {"workbook_sha256": source_sha}, "design": {"sha256": design_sha},
                     "input_boundary": {"kind": "synthetic_research", "version": VERSION}},
        "support_domain": {"status": "fixed_trace", "active_trace_sha256": trace_sha,
                           "external_policy": {}, "research_version": VERSION},
        "objects": objects, "outputs": {"properties": {}},
        "source_provenance": {"inputs": {name: {"role": "source_raw"} for name in RAW}},
    }
    (out / "research-interface.json").write_bytes(canonical(interface))
    programs = {}
    for member in trace["cells"]:
        if member["role"] != "calculated_formula":
            continue
        address, formula = member["address"], member["formula"]
        _, coordinate = address.split("!")
        row, _ = coordinate_to_tuple(coordinate)
        parsed = Formula(family_id="research", origin=address, fill=address, expression=formula,
                         program=formula_program(formula, address, projection=False)).program
        programs[f"main!{coordinate}"] = lower_program(parsed, row, iter([BRANCH_SITE]))
    classification = {
        name: {"axes": axes, "reuse_candidate": axes in {"P", "T"}, "uses_lookup": False}
        for name, axes in {
            "premium_per_policy": "P", "age_attained": "PT", "mortality": "PST", "opening": "PST",
            "deaths": "PST", "lapses": "PST", "maturities": "PST", "closing": "PST",
            "premiums": "PST", "claims": "PST", "net_cashflow": "PST", "present_value": "PST",
            "phase": "PT", "opening_arm": "T", "total_premiums": "PS", "total_claims": "PS",
            "total_net_cashflow": "PS", "final_in_force": "PS", "total_pv": "PS",
        }.items()
    }
    (out / "experiment-axes.json").write_bytes(canonical(classification))
    return build_modular_bundle_files(
        semantic_plan=plan,
        source_profile=profile,
        trace=trace,
        raw_source_values=raw,
        source_path=workbook,
        semantic_plan_path=paths["design"],
        source_profile_path=paths["profile"],
        semantic_map_path=paths["design"],
        revision_dir=out / "generated",
        target_names=list(TARGETS),
        path_coverage={},
        source_sha256=source_sha,
        design_sha256=design_sha,
        semantic_plan_sha256=design_sha,
        source_profile_sha256=digest(paths["profile"]),
        trace_sha256=trace_sha,
        trace_path=paths["trace"],
        trace_source="synthetic research trace",
        scenario_ids=[],
        variable_interface=interface,
        programs=programs,
        branch_catalog={"sites": {BRANCH_SITE: {"origin": "Main!N12", "arms": ["true", "false"]}}},
        calculation_plan={"optimization": _optimization(classification)},
        research_variant=research_variant,
    )


def capture(out, workbook, small):
    if sys.platform != "win32" or os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") != "1":
        raise RuntimeError("Native capture requires Windows Excel and EXCEL_TO_ACT_TEST_NATIVE=1")
    provenance = {"source_sha256": digest(workbook), "parent_fixture_sha256": digest(FIXTURE),
                  "engine": "Microsoft Excel", "calculation": "CalculateFullRebuild",
                  "open_update_links": 0, "project_version": __version__, "capture_sha256": digest(Path(__file__)),
                  "capture_helper_sha256": digest(ROOT / "src/excel_to_act/steps/step5/scenario_excel.py")}
    native_formulas = {}

    def inspect_open_copy(excel, book):
        provenance.update(copy_sha256=digest(Path(book.FullName)), excel_version=str(excel.Version),
                          excel_build=str(excel.Build), opened_read_only=book.ReadOnly,
                          ask_to_update_links=excel.AskToUpdateLinks)
        if (provenance["copy_sha256"] != provenance["source_sha256"] or not book.ReadOnly
                or excel.AskToUpdateLinks):
            raise RuntimeError("Excel did not confirm the identical read-only, link-disabled source")
        sheet = book.Worksheets.Item("Main")
        for extent in OUTPUT.values():
            coordinates = extent.split("!")[1]
            cells = sheet.Range(coordinates)
            if cells.HasFormula is not True:
                raise ValueError(f"Native formula coverage differs at {extent}")
            if ":" in coordinates:
                col = coordinates.split(str(FIRST_ROW), 1)[0]
                native_formulas.update({f"Main!{col}{row}": values[0]
                                        for row, values in enumerate(cells.Formula, FIRST_ROW)})
            else:
                native_formulas[extent] = cells.Formula

    start = time.perf_counter()
    capture_scenarios(workbook, [native_request(row) for row in small], list(OUTPUT.values()),
                      output=out / "native", after_capture=inspect_open_copy)
    provenance["capture_seconds"] = time.perf_counter() - start
    provenance["captured_utc"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
    trace = json.loads((out / "trace.json").read_bytes())
    formulas = {cell["address"]: cell["formula"] for cell in trace["cells"]
                if cell["role"] == "calculated_formula"}
    if formulas != native_formulas or digest(workbook) != provenance["source_sha256"]:
        raise ValueError("Native Excel formulas or source hash differ from the generated model trace")
    (out / "native/formulas.json").write_bytes(canonical(native_formulas))
    (out / "native/provenance.json").write_bytes(canonical(provenance))


def prepare(out, with_excel, *, research_variant=None):
    out.mkdir()
    workbook = out / "term-life-issue71.xlsx"
    small, large = create_workbook(workbook)
    for name, rows in (("small", small), ("large", large)):
        data = canonical({"version": VERSION, "requests": rows})
        if hashlib.sha256(data).hexdigest() != PRESET_REQUESTS[name]:
            raise ValueError(f"Generated {name} requests differ from the preset research inputs")
        (out / f"{name}.json").write_bytes(data)
    built = build_bundle(out, workbook, research_variant=research_variant)
    if with_excel:
        capture(out, workbook, small)
    return built


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out", type=Path, help="a fresh evidence directory with an existing parent")
    parser.add_argument("--excel", action="store_true")
    parser.add_argument(
        "--research-numpy", action="store_const", const="numpy", dest="research_variant"
    )
    args = parser.parse_args()
    print(prepare(args.out.resolve(), args.excel, research_variant=args.research_variant)["bundle"])
