"""Compile the mapped formula union for exploration outside the accepted case list."""

from __future__ import annotations

import json
import math
import subprocess
import sys
import tempfile
from pathlib import Path

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps.conversion_workflow import hash_file, read_json
from excel_to_act.steps.step3.calculation import CalculationBlocked, _parse_reference
from excel_to_act.steps.step3.input_boundary import _address_key, confirmed_boundary_reference
from excel_to_act.steps.step3.offset_candidates import (
    check_saved_selector_values, check_selector_contract, check_selector_evidence, check_selector_values,
)
from excel_to_act.steps.step3.operators import branch_catalog
from excel_to_act.steps.step4 import modular_bundle as bundle
from excel_to_act.steps.step4.modular_runtime import excel_serial
from excel_to_act.steps.step4.execution_plan import execution_plan, optimize_families
from excel_to_act.steps.step4.modular_compiler import bind_ontology, compile_mapped_families
from excel_to_act.steps.step5.workflow import _stage4


def _checked(ref):
    path = Path(ref["path"])
    if hash_file(path) != ref["sha256"]:
        raise ValueError(f"Changed source evidence: {path}")
    return read_json(path)


def _validate_domain(domain, specs, source_sha):
    if not isinstance(domain, dict) or not isinstance(domain.get("fields", {}), dict):
        raise ValueError("Expected a domain object with input rules")
    for key in ("lookup_literals", "less_or_equal", "sum_limits"):
        if not isinstance(domain.get(key, []), list):
            raise ValueError(f"Expected a list for {key}")
    if domain.get("source_sha256") != source_sha:
        raise ValueError("Domain and model have different source workbooks")
    if set(domain) - {"source_sha256", "fields", "lookup_literals", "less_or_equal", "sum_limits"}:
        raise ValueError("Unknown domain setting")
    numeric = {k for k, s in specs.items() if s["value_type"] in ("integer", "number")}
    for key, rule in domain.get("fields", {}).items():
        if key not in numeric or not isinstance(rule, dict) or not rule:
            raise ValueError(f"Expected numeric input rule for {key}")
        if "values" in rule:
            if set(rule) != {"values"} or not isinstance(rule["values"], list) or not rule["values"]:
                raise ValueError(f"Invalid choices for {key}")
            bounds = rule["values"]
        else:
            if set(rule) - {"minimum", "maximum", "exclusive_minimum"}:
                raise ValueError(f"Invalid limits for {key}")
            bounds = rule.values()
        if any(type(x) not in (int, float) or not math.isfinite(x) for x in bounds):
            raise ValueError(f"Invalid numeric bound for {key}")
        specs[key]["allowed_range"] = {"status": "enum" if "values" in rule else "declared", **rule}
    for pair in domain.get("less_or_equal", []):
        if not isinstance(pair, list) or len(pair) != 2 or not set(pair) <= numeric:
            raise ValueError("Invalid comparison fields")
    for limit in domain.get("sum_limits", []):
        if (set(limit) != {"fields", "maximum"} or not isinstance(limit["fields"], list)
                or not limit["fields"] or not set(limit["fields"]) <= numeric
                or type(limit["maximum"]) not in (float, int) or not math.isfinite(limit["maximum"])):
            raise ValueError("Invalid sum limit")


def _extra_literals(source, ranges, names):
    """Only allow explicitly selected, previously unbound static table slots."""
    missing = {item["missing_address"] for table in names.values() if table["kind"] == "table"
               for column in table["columns"].values() for item in column if "missing_address" in item}
    result = {}
    if not ranges:
        return result
    if any(not isinstance(extent, str) or "!" not in extent for extent in ranges):
        raise ValueError("Each additional lookup extent needs its sheet")
    last_row = max((ref.max_row for extent in ranges
                    if (ref := _parse_reference(extent, "Main")) is not None), default=0)
    book = load_formula_workbook(source, read_only=True, row_limit=last_row, date_serials=True)
    try:
        for extent in ranges:
            for ref in bundle._addresses(extent):
                address = bundle._address_key(ref)
                sheet, local = ref.rsplit("!", 1)
                cell = book[sheet][local]
                value = excel_serial(cell.value, book.epoch) if cell.data_type == "d" else cell.value
                if (address not in missing or address in result or cell.data_type not in {"n", "d"}
                        or type(value) not in (int, float) or not math.isfinite(value)):
                    raise ValueError(f"Expected an unmapped numeric table literal at {address}")
                result[address] = value
    finally:
        book.close()
    return result


def _prepare(plan, layout, source_values, source, domain, selector_domains):
    contract = layout["variable_contract"]
    cases = contract["support_domain"]["cases"]
    if (not cases or contract["support_domain"]["status"] != "exact_cases"
            or contract.get("external_source_mode") != "rate_file" or plan["array_mappings"]
            or layout["metadata_seed_bindings"] or contract.get("private_fixed_literals")
            or any(s["shape"] or not s["required"] or len(s["bindings"]) != 1
                   for s in contract["mutable"].values())
            or any(len(s["shape"]) != 1 for s in contract["external_specs"].values())):
        raise ValueError("Requires scalar requests, direct vectors and ordinary mapped formulas")
    _validate_domain(domain, contract["mutable"], layout["source_sha256"])
    if selector_domains:
        declarations = {}
        for spec in contract["mutable"].values():
            address = _address_key(spec["bindings"][0]["address"])
            bound = selector_domains.get(address)
            same_id = any(item["variable_id"] == spec["variable_id"] for item in selector_domains.values())
            if (same_id or bound is not None) and (bound is None or bound["variable_id"] != spec["variable_id"]):
                raise ValueError("Exploratory input differs from the reviewed OFFSET selector source binding")
            declarations[spec["variable_id"]] = {**spec, "mutability": "mutable"}
        check_selector_contract(selector_domains, declarations)
        check_selector_values(selector_domains, source_values.items(), "Exploratory source seed")
    plan["adapter_metadata_cells"] = [
        {"group_id": group, "address": address, "indices": [i], "axes": [None]}
        for group, meta in layout["adapter_metadata_groups"].items()
        for i, address in enumerate(meta["addresses"])]
    index, variables = bundle._source_index(plan)
    if bundle._raw_bindings(plan, index, variables) != layout["raw_bindings"]:
        raise ValueError("Static input bindings differ from the source bundle")
    for binding in layout["external_bindings"]:
        name = binding["variable_id"]
        if variables[name]["shape"] != binding["shape"]:
            raise ValueError(f"Vector shape changed for {name}")
        for address, indices in zip(binding["addresses"], binding["indices"], strict=True):
            expected = {"variable_id": name, "indices": indices}
            if bundle._coordinate_item(index, set(), address, name) != expected:
                raise ValueError(f"Vector mapping changed at {address}")
    references = {}
    for case in cases:
        case_plan = _checked(case["plan"])
        for ref in case_plan["reference_resolution"]["named_references"]:
            if references.setdefault(ref["name"].casefold(), ref) != ref:
                raise ValueError(f"Conflicting name across plans: {ref['name']}")
    plan["reference_resolution"] = {"named_references": list(references.values())}
    approved_names = {key: value for key, value in layout.get("named_bindings", {}).items()
                      if value.get("criteria_verified")}
    approved_blanks = {cell["missing_address"] for item in approved_names.values()
                       for cells in (*item.get("columns", {}).values(), item.get("items", ()))
                       for cell in cells if cell.get("criteria_blank")}
    names = bundle._named_bindings(plan, index, set(source_values), criteria_names=approved_names,
                                   criteria_blanks=approved_blanks)
    extra = _extra_literals(source, domain.get("lookup_literals", []), names)
    source_values.update(extra)
    layout["named_bindings"] = bundle._named_bindings(plan, index, set(source_values), criteria_names=approved_names,
                                                      criteria_blanks=approved_blanks)
    layout["variable_contract"] = {k: contract[k] for k in ("mutable", "external_specs")}
    layout["domain"] = domain
    layout["external_policy"] = contract["support_domain"]["external_policy"]
    for key in ("formula_cells", "implementation_plan"):
        layout.pop(key, None)
    return len(extra)


def _compile(plan, trace, layout, programs):
    index, variables = bundle._source_index(plan)
    names = layout["named_bindings"]

    def resolve(name, sheet, owner):
        if name.casefold() not in names:
            raise CalculationBlocked(f"Unmapped name at {owner}: {name}")
        return f"runtime.lookup_name(values, {name.casefold()!r})"

    presence = {sheet: binding["criteria_columns"]
                for sheet, binding in layout.get("worksheet_bindings", {}).items() if binding.get("criteria_complete")}
    compiled = compile_mapped_families(plan, trace, resolve, programs, criteria_presence=presence, named_bindings=names)
    if compiled["worksheet_bindings"]:
        layout["worksheet_bindings"] = compiled["worksheet_bindings"]
    else:
        layout.pop("worksheet_bindings", None)
    cells = {item["address"]: item for item in bundle._formula_cell_bindings(plan, trace, index)}
    exceptions = {(x["source_family_id"], bundle._address_key(x["address"])): x
                  for x in compiled["member_function_exceptions"]}
    calls = []
    for mapping in plan["source_mappings"]:
        family = mapping["source_family_id"]
        for addr in mapping["source_members"]:
            key = bundle._address_key(addr)
            cell = cells.pop(key)
            exception = exceptions.get((family, key), {})
            calls.append([key, cell["variable_id"], cell["indices"],
                          exception.get("function_name", compiled["source_family_to_function"][family]),
                          exception.get("binding_variables", compiled["source_family_bindings"][family])])
    slots = {(v, tuple(i)) for _, v, i, _, _ in calls}
    if cells or len(slots) != len(calls) or any((v, ()) not in slots for v in layout["target_bindings"].values()):
        raise ValueError("Formula binding or scalar target is missing or ambiguous")
    layout["variable_shapes"] = {k: v["shape"] for k, v in variables.items()}
    layout["calls"] = calls
    if programs is not None:
        order, conflicts = execution_plan(programs, calls, names, layout["target_bindings"])
        layout["required_order"] = order
        layout["branch_catalog"]["guard_conflicts"] = conflicts
    deferred = {
        "names": sorted({item["name"] for item in compiled["deferred_unsupported_names"]}),
        "references": sorted({item["reference"] for item in compiled["deferred_unsupported_references"]}),
    }
    return compiled["functions"], deferred


def prepare_model(workflow: Path, domain_path: Path, out: Path, ontology: Path | None):
    root, out = workflow.resolve(), out.resolve()
    if out.is_relative_to(root) or out.exists():
        raise ValueError("Choose a new directory outside the workflow")
    ledger, revision, report, base = _stage4(root)
    source = Path(ledger["source"]["workbook_path"])
    source_sha = ledger["source"]["workbook_sha256"]
    layout = read_json(base / "input_layout.json")
    binding = revision["input_stages"]["3"]
    design_path = layout["variable_contract"]["design"]["artifact"]["json"]
    design = _checked({"path": root / design_path, "sha256": binding["json_sha256"]})
    plan = _checked(design["analysis"]["artifacts"]["semantic_plan"])
    trace = _checked(plan["evidence"]["source_candidate_trace"])
    if (any(value != source_sha for value in (layout["source_sha256"], trace["source_sha256"],
                                              plan["source"]["source_sha256"], hash_file(source)))
            or trace["formula_cache_used"] or plan["status"] != "pass"):
        raise ValueError("Source or static plan is stale")
    if "criteria_epoch" not in layout:
        book = load_formula_workbook(source, read_only=True)
        try:
            layout["criteria_epoch"] = book.epoch.isoformat()
        finally:
            book.close()
    source_values = read_json(base / "source_values.json")
    domain = read_json(domain_path)
    selector_domains = {}
    if "offset_selector_domains" in trace or "offset_candidates" in trace:
        reference, boundary_path, _ = confirmed_boundary_reference(root, ledger)
        selector_domains = check_selector_evidence(trace, reference, read_json(boundary_path))
    definition = read_json(ontology) if ontology else design.get("ontology")
    if definition is not None and not isinstance(definition, dict):
        raise ValueError("Expected a Step 3 report or definition")
    design_input = definition if ontology else design
    policy = (design_input or {}).get("design", {}).get("object_model", {})
    if ontology and isinstance(definition, dict) and "ontology" in definition:
        definition = definition["ontology"]
    programs = None
    provenance = {}
    if ontology or (definition is not None and definition.get("schema_version") != "step3.ontology.v1"):
        model = ModelOntology.model_validate(definition)
        layout["branch_catalog"] = branch_catalog(model, policy.get("branch_exclusions"), policy.get("exception_tests"))
        programs = bind_ontology(model, plan, design["analysis"]["artifacts"]["semantic_plan"]["sha256"])
        contract = layout["variable_contract"]
        mutable = {spec["variable_id"] for spec in contract["mutable"].values()}
        requests = [case["public_request"]["sha256"] for case in contract["support_domain"]["cases"]]
        if (model.scope != "exact_cases"
                or {key for key, arg in model.inputs.items() if arg.binding == "request"} != mutable
                or {key for key, arg in model.inputs.items() if arg.binding == "direct_external"}
                != contract["external_specs"].keys()
                or {k: v.refs for k, v in model.outputs.items()} != {k: [v] for k, v in layout["target_bindings"].items()}
                or [model.request_hashes[key] for key in model.case_ids] != requests):
            raise ValueError("Ontology input, output or request bindings differ from the source bundle")
        provenance = {"formula_language": model.formula_language,
                      "ontology_sha256": bundle._canonical_hash(definition),
                      "calculation_count": len(model.calculations)}
    extra = _prepare(plan, layout, source_values, source, domain, selector_domains)
    check_saved_selector_values(selector_domains, source, source_sha)
    if hash_file(source) != source_sha:
        raise ValueError("Workbook changed during compilation")
    metadata = {"scope": "exploratory", "source_sha256": source_sha,
                "stage4_sha256": revision["artifact"]["json_sha256"],
                "domain_sha256": bundle._canonical_hash(domain),
                "added_lookup_literals": extra, **provenance}
    assets = {name: read_json(base / name) for name in ("adapter_metadata.json", "external_values.json")
              if name in report["bundle"]["files"]}
    return source, plan, trace, definition, programs, layout, source_values, assets, metadata


def build_parametric_model(workflow: Path, domain_path: Path, out: Path,
                           ontology: Path | None = None) -> dict:
    source, plan, trace, _, programs, layout, raw, assets, metadata = prepare_model(
        workflow, domain_path, out, ontology)
    functions, deferred = _compile(plan, trace, layout, programs)
    if hash_file(source) != metadata["source_sha256"]:
        raise ValueError("Workbook changed during compilation")
    return write_model(out.resolve(), functions, deferred, layout, raw, assets, metadata)


def compile_portable(ontology: Path, out: Path) -> dict:
    """Compile only the self-contained Step 3 document and the installed emitter."""
    data = read_json(ontology)
    if not isinstance(data, dict):
        raise ValueError("Expected a portable definition")
    digest = data.pop("content_sha256", None)
    if data.get("schema_version") != "step3.portable.v1" or bundle._canonical_hash(data) != digest:
        raise ValueError("Invalid portable definition or content digest")
    model = ModelOntology.model_validate(data["ontology"])
    plan, layout = data["plan"], data["layout"]
    programs = bind_ontology(model, plan, bundle._canonical_hash(plan))
    index, variables = bundle._source_index(plan)
    if (layout["source_sha256"] != model.source_sha256
            or layout["raw_bindings"] != bundle._raw_bindings(plan, index, variables)
            or any(x["address"] not in data["raw"] for x in layout["raw_bindings"])
            or {k: x.refs for k, x in model.outputs.items()} != {k: [v] for k, v in layout["target_bindings"].items()}
            or branch_catalog(model, layout["branch_catalog"]["exclusions"],
                              layout["branch_catalog"].get("exception_tests")) != layout["branch_catalog"]):
        raise ValueError("Inconsistent portable model bindings")
    functions, deferred = _compile(plan, None, layout, programs)
    metadata = dict(scope="exploratory", source_sha256=model.source_sha256, portable_sha256=digest,
                    formula_language=model.formula_language, calculation_count=len(model.calculations),
                    ontology_sha256=bundle._canonical_hash(data["ontology"]))
    return write_model(out.resolve(), functions, deferred, layout, data["raw"], data["assets"], metadata)


def write_model(out, functions, deferred, layout, source_values, assets, metadata):
    if out.exists():
        raise ValueError("Choose a new output directory")
    if "required_order" in layout:
        statistics = optimize_families(functions, layout, assets.get("adapter_metadata.json", {}))
        metadata["execution_plan"] = dict(required_slots=len(layout["required_order"]), **statistics)
    metadata.update(formula_count=len(layout["calls"]), function_count=len(functions),
                    deferred_bindings=deferred)
    out.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out.parent) as tmp:
        model = Path(tmp) / "model"
        model.mkdir()

        def write(name, text):
            (model / name).write_text(text, encoding="utf-8", newline="\n")

        def dump(name, data):
            write(name, json.dumps(data, ensure_ascii=False, allow_nan=False, separators=(",", ":")))

        dump("input_layout.json", layout)
        dump("source_values.json", source_values)
        for filename in ("adapter_metadata.json", "external_values.json"):
            if filename in assets:
                dump(filename, assets[filename])
        write("modular_runtime.py", Path(__file__).with_name("modular_runtime.py").read_text(encoding="utf-8"))
        write("input_adapter.py", bundle._adapter_source() + "\nimport math\n" + bundle._value_checks_source())
        write("formula_families.py", "import modular_runtime as runtime\n\n" + "\n".join(functions.values()))
        metadata["files"] = {p.name: hash_file(p) for p in sorted(model.iterdir())}
        dump("manifest.json", metadata)
        template = Path(__file__).with_name("parametric_model.py.tmpl").read_text(encoding="utf-8")
        program = template.replace("__MANIFEST_HASH__", hash_file(model / "manifest.json"))
        write("model.py", program)
        smoke = subprocess.run([sys.executable, "-B", "-E", "-s", "-S", "model.py"],
                               cwd=model, capture_output=True, text=True)
        if smoke.returncode:
            raise ValueError(f"Default calculation failed: {smoke.stderr.strip()}")
        model.rename(out)
    return {"status": "pass", "path": str(out), **metadata}
