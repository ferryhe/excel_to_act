"""Test-only adapters for normal Step 3 and Step 4 replay entry points."""

from collections import defaultdict
from contextlib import closing
import json
from pathlib import Path
import shutil
import subprocess
import sys

from openpyxl.formula.translate import TranslatorError
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries

from excel_to_act.references import A1Translator, static_range
from excel_to_act.schemas.step3_ontology import Formula
from excel_to_act.steps.conversion_workflow import hash_file
from excel_to_act.steps.step3.calculation import CalculationBlocked, FormulaEvaluator
from excel_to_act.steps.step3.operators import formula_program, lower_program
from excel_to_act.steps.step4 import modular_runtime as runtime
from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files
from excel_to_act.steps.step4.modular_compiler import BoundPrograms, build_source_cell_index, compile_mapped_families, render_grouped_driver


def cell(book, address):
    sheet, coordinate = address.split("!")
    return book[sheet][coordinate]


def read_source(path, formula_addresses, *, complete_arrays=False):
    with closing(FormulaEvaluator(path)) as evaluator:
        results = {}
        for address in formula_addresses:
            sheet, coordinate = address.rsplit("!", 1)
            results[address] = evaluator.evaluate_cell(sheet, *coordinate_to_tuple(coordinate))
        arrays = {}
        if complete_arrays:
            for (sheet, row, col), descriptor in evaluator.array_cells.items():
                _, anchor_row, anchor_col = descriptor["anchor"]
                if (row, col) == (anchor_row, anchor_col):
                    continue
                sheet = evaluator.sheet_names[sheet]
                anchor = f"{sheet}!{get_column_letter(anchor_col)}{anchor_row}"
                if anchor not in evaluator.cells:
                    continue
                array = arrays.setdefault(anchor, {"ref": descriptor["ref"], "formula": descriptor["text"], "followers": []})
                evaluator.evaluate_cell(sheet, row, col)
                array["followers"].append(f"{sheet}!{get_column_letter(col)}{row}")
        trace = {"source_sha256": hash_file(path), "cells": list(evaluator.cells.values()),
                 "edges": list(evaluator.edges.values()), "lookups": evaluator.lookups,
                 "dynamic_ranges": evaluator.dynamic_ranges}
        if complete_arrays:
            trace.update(arrays=arrays, names=list(evaluator.names.values()), branches=evaluator.branches,
                         criteria_epoch=evaluator.workbook.epoch.isoformat(),
                         text_compatibility_version=evaluator.workbook.text_compatibility_version)
    return results, trace


def build_plan(trace, raw_extents, output_extents):
    variables = []
    families = []
    mappings = []
    array_mappings = []
    array_followers = 0
    arrays = trace.get("arrays", {})
    bindings = {}
    for role, extents in (("raw", raw_extents), ("derived", output_extents)):
        for name, extent in extents.items():
            sheet, coordinates = extent.rsplit("!", 1)
            array = arrays.get(extent) if role == "derived" else None
            source_extent = f"{sheet}!{array['ref']}" if array else extent
            coordinates = array["ref"] if array else coordinates
            left, top, right, bottom = range_boundaries(coordinates)
            members = [f"{sheet}!{get_column_letter(col)}{row}"
                       for row in range(top, bottom + 1) for col in range(left, right + 1)]
            shape = []
            axes = []
            for axis, start, stop in (("row", top, bottom), ("column", left, right)):
                if array or start != stop:
                    axes.append({"axis": axis, "dimension": len(shape), "source_coordinate": axis,
                                 "origin": start, "index_origin": 0})
                    shape.append(stop - start + 1)
            coordinate_mapping = {"kind": "row_ordinal" if axes else "scalar", "axes": axes}
            variable = {"variable_id": name, "role": role, "shape": shape, "dependencies": [],
                        "axes": [{"name": axis["axis"]} for axis in axes], "source_extents": [{
                            "ref": source_extent, "role": "raw_input" if role == "raw" else "formula_output",
                            "coordinate_mapping": coordinate_mapping,
                        }]}
            variables.append(variable)
            bindings[name] = members
            if role == "derived":
                if array:
                    followers = array["followers"]
                    array_mappings.append({"array_family_id": f"{name}_array", "instances": [{
                        "anchor": extent, "anchor_source_family_id": name, "array_ref": array["ref"],
                        "variable_id": name, "source_formula": array["formula"], "source_members": followers,
                        "member_count": len(followers), "shape": shape,
                    }]})
                    array_followers += len(followers)
                    members, axes = [extent], []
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
    coverage = {"ordinary_formula_members_mapped": formula_count,
                "active_formula_members_mapped": formula_count + array_followers,
                "array_formula_followers_mapped": array_followers, "array_instance_count": len(array_mappings),
                "source_family_count": len(mappings), "semantic_family_count": len(families)}
    plan = {"source": {"source_sha256": trace["source_sha256"]}, "variables": variables, "coverage": coverage,
            "equation_families": families, "source_mappings": mappings, "array_mappings": array_mappings,
            "execution_plan": {"passes": [{"pass_id": "projection", "order": 0,
                                          "source_family_ids": list(output_extents)}]}}
    return plan, bindings


def standalone_plan(trace, raw):
    """Map the active trace into copy-down families, array instances and defined names."""
    columns = defaultdict(list)
    arrays = trace["arrays"]
    for cell in trace["cells"]:
        address = cell["address"]
        if cell["role"] == "calculated_formula" and address not in arrays:
            sheet, coordinate = address.rsplit("!", 1)
            row, col = coordinate_to_tuple(coordinate)
            columns[sheet, get_column_letter(col)].append((row, cell["formula"]))
    outputs = list(arrays)
    for (sheet, col), rows in sorted(columns.items()):
        first = last = 0
        previous = ""
        for row, formula in sorted(rows):
            copy_down = False
            if first and row == last + 1:
                try:
                    copy_down = A1Translator(previous, origin=f"{col}{last}").translate_formula(f"{col}{row}") == formula
                except TranslatorError:
                    pass
            if not copy_down:
                if first:
                    end = f":{col}{last}" if first != last else ""
                    outputs.append(f"{sheet}!{col}{first}{end}")
                first = row
            last, previous = row, formula
        end = f":{col}{last}" if first != last else ""
        outputs.append(f"{sheet}!{col}{first}{end}")
    plan, _ = build_plan(trace, {f"x{i}": k for i, k in enumerate(raw)},
                         {f"y{i}": extent for i, extent in enumerate(outputs)})
    if trace["names"]:
        index = build_source_cell_index(plan)
        names = []
        for item in trace["names"]:
            area = static_range(item["destination"], "") if item["destination"] else None
            if area is None:
                continue
            declaration = {"name": item["name"], "scope": item["scope"], "source_ref": area.address, "kind": "range"}
            cells = index.get((area.sheet.casefold(), area.min_row, area.min_col), ())
            if area.single and len(cells) == 1:
                cell = cells[0]
                kind = "variable_coordinate" if cell.indices else "scalar"
                declaration.update(kind=kind, variable_id=cell.variable_id, indices=list(cell.indices))
            names.append(declaration)
        plan["reference_resolution"] = {"named_references": names}
    return plan


def source_programs(trace):
    programs = BoundPrograms()
    for member in trace["cells"]:
        if member["role"] == "calculated_formula":
            address, formula = member["address"], member["formula"]
            operator = Formula(family_id="parity", origin=address, fill=address, expression=formula,
                               program=formula_program(formula, address, projection=False,
                                                       table_columns=member.get("table_columns"))).program
            sheet, coordinate = address.split("!")
            row, _ = coordinate_to_tuple(coordinate)
            key = f"{sheet.casefold()}!{coordinate}"
            programs[key] = lower_program(operator, row, keep_anchors=True)
            programs.origins[key] = (address, member.get("shared_formula_origin"))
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


def generate_standalone(path, plan, trace, programs, raw, targets, case, directory, *, hybrid=False):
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
    return build_modular_bundle_files(
        semantic_plan=plan, source_profile=profile, trace=trace, raw_source_values=raw,
        source_path=path, semantic_plan_path=inputs["plan"], source_profile_path=inputs["profile"],
        semantic_map_path=inputs["plan"], revision_dir=directory / "generated", target_names=list(targets),
        path_coverage={}, source_sha256=digest, design_sha256=hash_file(inputs["plan"]),
        semantic_plan_sha256=hash_file(inputs["plan"]), source_profile_sha256=hash_file(inputs["profile"]),
        trace_sha256=hash_file(inputs["trace"]), trace_path=inputs["trace"], trace_source="test parity",
        scenario_ids=[case], programs=programs, hybrid=hybrid,
    )


def run_standalone(path, plan, trace, programs, raw, targets, case, directory):
    built = generate_standalone(path, plan, trace, programs, raw, targets, case, directory)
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
