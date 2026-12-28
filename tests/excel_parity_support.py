"""Test-only adapters for normal Step 3 and Step 4 replay entry points."""

from contextlib import closing
import json
from pathlib import Path
import shutil
import subprocess
import sys

from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries

from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files
from excel_to_act.steps.step4.modular_compiler import compile_mapped_families, render_grouped_driver


def cell(book, address):
    sheet, coordinate = address.split("!")
    return book[sheet][coordinate]


def read_source(path, formula_addresses):
    with closing(FormulaEvaluator(path)) as evaluator:
        results = {}
        for address in formula_addresses:
            sheet, coordinate = address.split("!")
            results[address] = evaluator.evaluate_cell(sheet, *coordinate_to_tuple(coordinate))
        trace = {"source_sha256": hash_file(path), "cells": list(evaluator.cells.values()),
                 "edges": list(evaluator.edges.values()), "lookups": evaluator.lookups,
                 "dynamic_ranges": evaluator.dynamic_ranges}
    return results, trace


def build_plan(trace, raw_extents, output_extents):
    variables = []
    families = []
    mappings = []
    bindings = {}
    for role, extents in (("raw", raw_extents), ("derived", output_extents)):
        for name, extent in extents.items():
            sheet, coordinates = extent.split("!")
            left, top, right, bottom = range_boundaries(coordinates)
            members = [f"{sheet}!{get_column_letter(col)}{row}"
                       for row in range(top, bottom + 1) for col in range(left, right + 1)]
            shape = []
            axes = []
            for axis, start, stop in (("row", top, bottom), ("column", left, right)):
                if start != stop:
                    axes.append({"axis": axis, "dimension": len(shape), "source_coordinate": axis,
                                 "origin": start, "index_origin": 0})
                    shape.append(stop - start + 1)
            coordinate_mapping = {"kind": "row_ordinal" if axes else "scalar", "axes": axes}
            variable = {"variable_id": name, "role": role, "shape": shape, "dependencies": [],
                        "axes": [{"name": axis["axis"]} for axis in axes], "source_extents": [{
                            "ref": extent, "role": "raw_input" if role == "raw" else "formula_output",
                            "coordinate_mapping": coordinate_mapping,
                        }]}
            variables.append(variable)
            bindings[name] = members
            if role == "derived":
                families.append({"family_id": name, "function_name": f"calculate_{name}"})
                mappings.append({"source_family_id": name, "equation_family_id": name,
                                 "variable_id": name, "source_members": members,
                                 "member_count": len(members), "index_mapping": {"axes": axes}})
                variable["equation_segments"] = [{
                    "segment_id": name, "source_family_ids": [name], "equation_family_ids": [name],
                    "execution": "vectorized" if axes else "scalar", "index_axis": "row" if axes else None,
                    "index_start": 0, "index_stop_exclusive": len(members),
                }]
    formula_count = sum(item["member_count"] for item in mappings)
    coverage = {"ordinary_formula_members_mapped": formula_count, "active_formula_members_mapped": formula_count,
                "array_formula_followers_mapped": 0, "array_instance_count": 0,
                "source_family_count": len(mappings), "semantic_family_count": len(families)}
    plan = {"source": {"source_sha256": trace["source_sha256"]}, "variables": variables, "coverage": coverage,
            "equation_families": families, "source_mappings": mappings, "array_mappings": [],
            "execution_plan": {"passes": [{"pass_id": "projection", "order": 0,
                                          "source_family_ids": list(output_extents)}]}}
    return plan, bindings


def source_programs(trace):
    programs = {}
    for member in trace["cells"]:
        if member["role"] == "calculated_formula":
            address, formula = member["address"], member["formula"]
            operator = Formula(family_id="parity", origin=address, fill=address, expression=formula,
                               program=formula_program(formula, address, projection=False,
                                                       table_columns=member.get("table_columns"))).program
            sheet, coordinate = address.split("!")
            row, _ = coordinate_to_tuple(coordinate)
            programs[f"{sheet.casefold()}!{coordinate}"] = lower_program(operator, row)
    return programs


def run_generated(plan, trace, programs, bindings, raw):
    def no_names(name, _sheet, _owner):
        raise CalculationBlocked(f"Unexpected defined name in parity fixture: {name}")

    compiled = compile_mapped_families(plan, trace, no_names, programs)
    namespace = {"runtime": runtime}
    functions = {}
    for name, source in compiled["functions"].items():
        exec(compile(source, "formula_families.py", "exec"), namespace)
        functions[name] = namespace[name]
    driver = render_grouped_driver(plan, compiled)
    exec(compile(driver, "pricing.py", "exec"), namespace)

    values = {"__worksheet_bindings__": compiled["worksheet_bindings"]}
    for variable in plan["variables"]:
        name, shape = variable["variable_id"], variable["shape"]
        members = bindings[name]
        cells = [raw.get(address, runtime.MissingSourceValue(address)) for address in members]
        if len(shape) == 2:
            width = shape[1]
            values[name] = [cells[start:start + width] for start in range(0, len(cells), width)]
        else:
            values[name] = cells if shape else cells[0]

    generated = namespace["run_pricing"](values, functions)
    outputs = {}
    for variable in plan["variables"]:
        if variable["role"] == "derived":
            name = variable["variable_id"]
            results = generated[name] if variable["shape"] else [generated[name]]
            outputs.update(zip(bindings[name], results, strict=True))
    return outputs


def run_standalone(path, plan, trace, programs, raw, targets, case, directory):
    digest = trace["source_sha256"]
    profile = {"source_sha256": digest, "families": [
        {"family_id": item["source_family_id"], "member_count": item["member_count"],
         "source_members": item["source_members"]} for item in plan["source_mappings"]
    ]}
    inputs = {}
    for label, payload in (("plan", plan), ("profile", profile), ("trace", trace)):
        evidence_path = directory / f"{label}.json"
        evidence_path.write_text(json.dumps(payload), encoding="utf-8")
        inputs[label] = evidence_path
    built = build_modular_bundle_files(
        semantic_plan=plan, source_profile=profile, trace=trace, raw_source_values=raw,
        source_path=path, semantic_plan_path=inputs["plan"], source_profile_path=inputs["profile"],
        semantic_map_path=inputs["plan"], revision_dir=directory / "generated", target_names=list(targets),
        path_coverage={}, source_sha256=digest, design_sha256=hash_file(inputs["plan"]),
        semantic_plan_sha256=hash_file(inputs["plan"]), source_profile_sha256=hash_file(inputs["profile"]),
        trace_sha256=hash_file(inputs["trace"]), trace_path=inputs["trace"], trace_source="test parity",
        scenario_ids=[case], programs=programs,
    )
    path.unlink()
    isolated = shutil.copytree(Path(built["bundle"]), directory / "isolated")
    assert {item.name for item in isolated.iterdir()} == set(built["bundle_hashes"])
    assert not list(isolated.rglob("*.xlsx"))
    runner = ("import runpy,sys; sys.path.insert(0,'.'); "
              "sys.argv=['model.py','--out','model_result.json']; runpy.run_path('model.py',run_name='__main__')")
    completed = subprocess.run([sys.executable, "-I", "-S", "-c", runner], cwd=isolated,
                               capture_output=True, text=True, timeout=30, check=False)
    assert completed.returncode == 0, f"{case} standalone: {completed.stdout}\n{completed.stderr}"
    return json.loads((isolated / "model_result.json").read_bytes())
