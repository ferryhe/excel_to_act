"""Freeze verified source bindings and operator programs for workbook-free compilation."""

import json
from functools import partial
from pathlib import Path

from openpyxl.utils import get_column_letter

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.references import CellRange, populated_columns, sparse_operands, static_range, workbook_table_column, workbook_tables
from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps.conversion_workflow import hash_file, read_json
from excel_to_act.steps.step3.calculation import _parse_reference
from excel_to_act.steps.step3.input_boundary import _expand_reference
from excel_to_act.steps.step3.ontology import _templates
from excel_to_act.steps.step3.operators import branch_catalog, formula_program
from excel_to_act.steps.step4 import modular_bundle as bundle
from excel_to_act.steps.step4.generalize import prepare_model


def _destination(book, name):
    if name not in book.defined_names:
        raise ValueError(f"Unknown workbook name: {name}")
    (sheet, ref), = book.defined_names[name].destinations
    return f"{sheet}!{ref.replace('$', '')}"


def _extend(book, spec, definition, plan, layout, raw):
    """Read only explicit scalar names, literal ranges and ordinary formula columns."""
    if set(spec) - {"fields", "ranges", "tables", "dependencies", "branch_exclusions", "exception_tests"}:
        raise ValueError("Unknown portable extension setting")
    names = layout["named_bindings"]
    contract = layout["variable_contract"]
    if spec.get("fields"):
        contract["legacy_fields"] = sorted(contract["mutable"])

    def add(key, ref, role):
        area = _parse_reference(ref, "")
        if not area or not area.sheet or area.sheet not in book:
            raise ValueError(f"Invalid extension range: {ref}")
        axes, shape = [], []
        for axis, start, end in (("row", area.min_row, area.max_row), ("column", area.min_col, area.max_col)):
            if start != end:
                axes.append(dict(axis=(key if role == "raw" else "source") + "_" + axis,
                                 dimension=len(shape), origin=start,
                                 source_coordinate=axis, index_origin=0))
                shape.append(end-start+1)
        coord = dict(axes=axes, kind="ordinal" if axes else "scalar")
        extent = dict(ref=ref, role="formula_output" if role == "derived" else "raw_input",
                      coordinate_mapping=coord)
        if key in plan["variables"]:
            raise ValueError(f"Duplicate portable object: {key}")
        plan["variables"][key] = dict(role=role, source_extents=[extent], shape=shape,
                                      axes=[{"name": x["axis"]} for x in axes])
        return dict(name=key, kind="table" if axes else "scalar", shape=shape, sources=[ref],
                    axes=plan["variables"][key]["axes"], unit=None, value_type=None)

    def literal(address):
        sheet, local = address.rsplit("!", 1)
        cell = book[sheet][local]
        if cell.data_type in ("f", "e"):
            raise ValueError(f"Expected a source literal at {address}")
        raw[bundle._address_key(address)] = bundle._raw_literal(cell.value, cell.data_type, book.epoch)

    def declare(key, value):
        definition["inputs"][key] = dict(module="source", boundary_id=key, binding="fixed_source",
            value=value, required=False, allow_blank=False, default_policy={"status": "saved"},
            allowed_range={"status": "unbounded"}, external_policy=None, variation_axes={"combined": "fixed"})

    for name, rule in spec.get("fields", {}).items():
        ref = _destination(book, name)
        if not _parse_reference(ref, "").single or name in contract["mutable"]:
            raise ValueError(f"Expected a new scalar request: {name}")
        literal(ref)
        key = "param_" + name
        if key not in definition["inputs"]:
            declare(key, add(key, ref, "raw"))
        obj = definition["inputs"][key]
        if obj["binding"] != "fixed_source" or obj["value"]["sources"] != [ref]:
            raise ValueError(f"Conflicting name or source: {name}")
        limits = rule["range"]
        obj.update(binding="request", required=True, allowed_range=limits, module="contract_parameters",
                   variation_axes={"combined": "P"})
        obj["value"].update(name=name, value_type=rule["type"])
        names[name.casefold()] = dict(kind="variable", variable_id=key)
        contract["mutable"][name] = dict(variable_id=key, value_type=rule["type"], shape=[], axes=[],
            required=True, allow_blank=False, default_policy=obj["default_policy"], allowed_range=limits,
            bindings=[dict(address=bundle._address_key(ref), indices=[], variable_id=key)])

    table_column = partial(workbook_table_column, tables=workbook_tables(book))
    sparse_columns = {}
    for key, item in spec.get("ranges", {}).items():
        ref = item["ref"]
        members = _expand_reference(ref)
        if not members:
            raise ValueError(f"Invalid portable extent: {ref}")
        if item["role"] == "literal":
            for address in members:
                literal(address)
            declare(key, add(key, ref, "raw"))
            continue
        if item["role"] != "formula" or _parse_reference(ref, "").min_col != _parse_reference(ref, "").max_col:
            raise ValueError(f"Expected a vertical formula range: {ref}")
        output = add(key, ref, "derived")
        if "name" in item:
            if _destination(book, item["name"]) != ref:
                raise ValueError(f"Formula name differs from {ref}")
            names[item["name"].casefold()] = dict(kind="variable", variable_id=key)
        formulas = {}
        for address in members:
            sheet, local = address.rsplit("!", 1)
            cell = book[sheet][local]
            if cell.data_type != "f" or not isinstance(cell.value, str):
                raise ValueError(f"Missing formula at {address}")
            formulas[address.casefold()] = cell.value
        family = "extension_" + key
        mapping = dict(variable_id=key, source_family_id=family, equation_family_id=family, source_members=members)
        plan["source_mappings"].append(mapping)
        plan["equation_families"][family] = {"function_name": "compute_" + key}
        rules = _templates(mapping, formulas)
        for rule in rules:
            rule["program"] = formula_program(rule["expression"], rule["origin"], projection=False,
                                              resolve_table=table_column)
            for operand in sparse_operands(rule["expression"]):
                area = static_range(operand, ref.rsplit("!", 1)[0]) or table_column(operand)
                if isinstance(area, CellRange):
                    sparse_columns.setdefault(area.sheet.casefold(), set()).update(range(area.min_col, area.max_col + 1))
        definition["calculations"][key] = dict(module=item["module"], coverage=None, inputs=[],
            business_formula=None, formulas=rules, output=output, time_origin=None, index_axis=None,
            initial_condition=None, error_policy="Preserve source errors.",
            execution="table_map" if output["shape"] else "scalar", variation_axes={"combined": "P"}, review=[])

    if sparse_columns:
        bindings = layout.setdefault("worksheet_bindings", {})
        sheets = {sheet.title.casefold(): sheet for sheet in book.worksheets}
        for sheet, selected in sparse_columns.items():
            if sheet not in sheets:
                continue
            binding = bindings.setdefault(sheet, {})
            columns = binding.setdefault("criteria_columns", {})
            selected.update(int(column) for column in columns)
            occupied = populated_columns(sheets[sheet])
            columns.update({str(col): sorted(occupied.get(col, ())) for col in selected})
            binding["criteria_complete"] = True

    for key, deps in spec.get("dependencies", {}).items():
        args = definition["calculations"][key]["inputs"]
        args.extend(dict(ref=dep, offsets=[]) for dep in deps if dep not in {a["ref"] for a in args})
    index, variables = bundle._source_index(plan)
    layout["raw_bindings"] = bundle._raw_bindings(plan, index, variables)
    for name, columns in spec.get("tables", {}).items():
        ref = _parse_reference(_destination(book, name), "")
        width = ref.max_col - ref.min_col + 1
        height = ref.max_row - ref.min_row + 1
        table = names.setdefault(name.casefold(), dict(kind="table", row_count=height, column_count=width, columns={}))
        if table["row_count"] != height or table["column_count"] != width:
            raise ValueError(f"Table size changed: {name}")
        for col in columns:
            if type(col) is not int or not 1 <= col <= width:
                raise ValueError(f"Invalid lookup column for {name}")
            items = []
            for row in range(ref.min_row, ref.max_row+1):
                addr = f"{ref.sheet}!{get_column_letter(ref.min_col + col - 1)}{row}"
                if (ref.sheet.casefold(), row, ref.min_col + col - 1) not in index:
                    literal(addr)
                items.append(bundle._coordinate_item(index, set(raw), addr))
            table["columns"][str(col)] = items


def export_portable(workflow: Path, domain: Path, ontology: Path, out: Path, extension: Path | None = None):
    source, plan, _, definition, _, layout, raw, assets, metadata = prepare_model(workflow, domain, out, ontology)
    spec = read_json(extension) if extension else {}
    if spec:
        book = load_formula_workbook(source, date_serials=True)
        try:
            _extend(book, spec, definition, plan, layout, raw)
        finally:
            book.close()
    if hash_file(source) != definition["source_sha256"]:
        raise ValueError("Workbook changed during portable export")
    references = plan.get("reference_resolution")
    plan = {k: plan[k] for k in ("variables", "equation_families", "source_mappings", "array_mappings",
                                 "adapter_metadata_cells")}
    if references:
        plan["reference_resolution"] = references
    plan["source"] = {"source_sha256": definition["source_sha256"]}
    plan["variables"] = {k: {f: v[f] for f in ("role", "shape", "axes", "source_extents", "initial_condition")
                              if f in v} for k, v in plan["variables"].items()}
    plan["equation_families"] = {k: {"function_name": v["function_name"]}
                                 for k, v in plan["equation_families"].items()}
    plan["source_mappings"] = [{k: m[k] for k in ("variable_id", "equation_family_id",
                                "source_family_id", "source_members")} for m in plan["source_mappings"]]
    base_sha = definition["semantic_plan_sha256"]
    definition.update(scope="exploratory", semantic_plan_sha256=bundle._canonical_hash(plan))
    model = ModelOntology.model_validate(definition)
    exclusions = spec.get("branch_exclusions", layout["branch_catalog"]["exclusions"])
    tests = spec.get("exception_tests", layout["branch_catalog"].get("exception_tests"))
    layout["branch_catalog"] = branch_catalog(model, exclusions, tests)
    layout.pop("variable_shapes", None)
    data = dict(schema_version="step3.portable.v1", ontology=definition, plan=plan, layout=layout,
                raw=raw, assets=assets, base_plan_sha256=base_sha, stage4_sha256=metadata["stage4_sha256"])
    data["content_sha256"] = bundle._canonical_hash(data)
    out.parent.mkdir(parents=True, exist_ok=True)
    encoded = json.dumps(data, ensure_ascii=False, allow_nan=False, separators=(",", ":"))
    with out.open("x", encoding="utf8") as f:
        f.write(encoded)
    return dict(status="pass", path=str(out), inputs=len(model.inputs), calculations=len(model.calculations),
                sites=len(layout["branch_catalog"]["sites"]), content_sha256=data["content_sha256"])
