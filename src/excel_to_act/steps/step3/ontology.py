"""Bind the business view, source formulas and interface as one Step 3 definition."""

from collections import defaultdict

from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import TranslatorError
from openpyxl.utils.cell import coordinate_from_string

from excel_to_act.references import A1Translator
from excel_to_act.schemas.step3_ontology import ModelOntology
from excel_to_act.steps.step3.calculation import CalculationBlocked, OPERATOR_SEMANTICS_VERSION
from excel_to_act.steps.step3.operators import formula_program


def _templates(mapping, formulas, shared_origins=None):
    """Only compress a vertical run if A1 translation reproduces each source formula."""
    def location(address):
        sheet, local = address.rsplit("!", 1)
        column, row = coordinate_from_string(local)
        return sheet, column, row

    runs = []
    previous = None
    translator = None
    for address in sorted(mapping["source_members"], key=location):
        sheet, column, row = location(address)
        local = address.rsplit("!", 1)[1]
        expression = formulas.get(address.casefold())
        if not expression:
            raise ValueError(f"missing source formula for {address}")
        shared_origin = (shared_origins or {}).get(address.casefold())
        if (translator and previous == (sheet, column, row - 1)
                and runs[-1].get("shared_origin") == shared_origin):
            try:
                if translator.translate_formula(local) == expression:
                    runs[-1]["fill"] = runs[-1]["origin"] + ":" + local
                    previous = (sheet, column, row)
                    continue
            except (TranslatorError, ValueError, IndexError):
                pass
        runs.append(dict(family_id=mapping["equation_family_id"], origin=address,
                         fill=address, expression=expression, shared_origin=shared_origin))
        previous = (sheet, column, row)
        try:
            translator = A1Translator(expression, origin=local)
        except (TokenizerError, ValueError, IndexError):
            translator = None
    return runs


def build_ontology(plan, trace, report):
    analysis = report["object_analysis"]
    design = report["design"]
    interface = design.get("tool_interface") or {}
    declarations = {item["variable_id"]: item for item in interface.get("objects", [])}
    domain = interface.get("support_domain", {})
    labels = design.get("object_model", {}).get("objects", {})
    formulas = {cell["address"].casefold(): cell.get("formula") for cell in trace["cells"]}
    table_columns = {cell["address"].casefold(): cell["table_columns"]
                     for cell in trace["cells"] if cell.get("table_columns")}
    shared_origins = {cell["address"].casefold(): cell["shared_formula_origin"]
                      for cell in trace["cells"] if "shared_formula_origin" in cell}
    grouped = defaultdict(list)
    for mapping in plan["source_mappings"]:
        grouped[mapping["variable_id"]].extend(_templates(mapping, formulas, shared_origins))

    inputs, calculations, outputs = {}, {}, {}
    review = []
    for key, obj in analysis["objects"].items():
        var = plan["variables"][key]
        binding_id = var.get("boundary_variable_id", key)
        raw = obj["source_role"] != "derived"
        declaration = declarations.get(binding_id, {}) if raw else {}
        label = labels.get(key, {})
        value = dict(name=label.get("label", obj["name"]), kind=obj["kind"], shape=obj["shape"],
                     axes=declaration.get("axes", obj["axes"]), sources=obj["sources"],
                     unit=obj["unit"] or declaration.get("units"), value_type=declaration.get("value_type"))
        if raw:
            if obj["source_role"] == "external":
                mode = "direct_external"
            elif declaration:
                mode = "request" if declaration["mutability"] == "mutable" else "fixed_source"
            else:
                mode = "unclassified"
            if not declaration:
                review.append(f"Missing input declaration for {key}")
            inputs[key] = dict(module=obj["module"], binding=mode, boundary_id=binding_id, value=value,
                               required=declaration.get("required"), allow_blank=declaration.get("allow_blank"),
                               allowed_range=declaration.get("allowed_range"),
                               default_policy=declaration.get("default_policy"),
                               external_policy=domain.get("external_policy", {}).get(binding_id),
                               variation_axes=obj["variation_axes"])
        else:
            issues = list(obj["issues"])
            if not grouped[key]:
                issues.append("No ordinary formula template. Review array or unsupported mapping.")
            for template in grouped[key]:
                try:
                    template["program"] = formula_program(
                        template["expression"], template["origin"], projection=obj["time_origin"] is not None,
                        table_columns=table_columns.get(template["origin"].casefold()))
                except CalculationBlocked as exc:
                    issues.append(f"{template['origin']} — {exc}")
                    template["program"] = dict(op="unsupported", value=str(exc))
            calculations[key] = dict(
                module=obj["module"], coverage=obj["coverage"],
                inputs=[dict(ref=dep["id"], offsets=dep["offsets"]) for dep in obj["dependencies"]],
                business_formula=label.get("business_formula"), formulas=grouped[key], output=value,
                time_origin=obj["time_origin"], index_axis=obj["index_axis"],
                initial_condition=obj["initial_condition"], error_policy=obj["error_policy"],
                execution=obj["execution"], variation_axes=obj["variation_axes"], review=issues)

    for item in design["targets"]:
        name = item["target_id"]
        refs = [k for k, obj in analysis["objects"].items() if name in obj["targets"]]
        if not refs:
            review.append(f"Unmapped output {name}")
        if len(refs) == 1 and refs[0] in calculations and item.get("shape") == []:
            out = calculations[refs[0]]["output"]
            if not out["shape"]:
                out["value_type"] = item.get("value_type")
                out["unit"] = out["unit"] or item.get("units")
        outputs[name] = dict(refs=refs, selector=item["selector"], result_order=item["result_order"],
                             shape=item["shape"], axes=item.get("axes", []),
                             start_cells=item.get("start_cells", []), unit=item.get("units"),
                             value_type=item.get("value_type"))

    cases = [row["case_id"] for row in report.get("case_semantics", [])]
    requests = {key: case["public_request"]["sha256"]
                for key, case in zip(cases, domain.get("cases", []), strict=True)}
    return ModelOntology.model_validate(dict(
        schema_version="step3.ontology.v2", source_sha256=plan["source"]["source_sha256"],
        operator_semantics_version=OPERATOR_SEMANTICS_VERSION,
        semantic_plan_sha256=report["analysis"]["artifacts"]["semantic_plan"]["sha256"],
        formula_language="act.operators.v1", scope=domain.get("status", plan["selection_basis"]),
        dependency_basis=analysis["basis"], case_ids=cases, request_hashes=requests,
        inputs=inputs, calculations=calculations, outputs=outputs, review=review,
    )).model_dump(mode="json")


def ontology_markdown(ontology):
    lines = ["", "## Model ontology", "",
             "The JSON ontology binds the input contract, calculation arguments, Excel formula templates "
             "and public outputs. Step 4 classifies calculations and identifies optimization opportunities. "
             "Step 5 compiles the operator trees. Business notes and Excel expressions "
             "are retained for review.",
             "", f"Inputs {len(ontology['inputs'])} · Calculations {len(ontology['calculations'])} · "
             f"Outputs {len(ontology['outputs'])}", ""]
    for key, item in sorted(ontology["outputs"].items(), key=lambda pair: pair[1]["result_order"]):
        lines.append(f"- **{key}** ← {', '.join(item['refs']) or 'unmapped'} "
                     f"({', '.join(item['start_cells'])})")
    lines.extend(f"- Review — {note}" for note in ontology["review"])
    lines.extend(["", "| Calculation | Inputs | Root operator | Formula at origin | Applies to |",
                  "| --- | --- | --- | --- | --- |"])
    for key, item in ontology["calculations"].items():
        args = ", ".join(a["ref"] for a in item["inputs"])
        for template in item["formulas"]:
            expr = template["expression"].replace("|", r"\|").replace("\n", " ")
            lines.append(f"| {key} | {args} | {template['program']['op']} | `{expr}` | {template['fill']} |")
        lines.extend(f"| {key} | Review | | {note} | |" for note in item["review"])
    return lines
