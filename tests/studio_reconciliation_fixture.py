"""Isolated evidence with the same bindings as Studio's formal validation reports."""

from textwrap import indent

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.step4.modular_bundle import _canonical_hash, _write_programs
from excel_to_act.steps.step4.modular_compiler import _render_logical_groups


def put(path, payload):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(workflow.json_bytes(payload))
    return {"path": str(path), "sha256": workflow.hash_file(path)}


def approve(root, stage):
    for reviewer in ("agent", "human"):
        workflow.record_decision(root, stage, reviewer, "approve", "Isolated reconciliation fixture")


def create_fixture(project, *, formal=True, share_programs=False, with_ontology=False):
    project.mkdir(parents=True)
    book = Workbook()
    sheet = book.active
    sheet.title = "Model"
    sheet.append([10, 3, 7, "=A1+B1", "=A1+C1"])
    sheet["D2"] = "=A1+B1+1"
    book.defined_names.add(DefinedName("CurrentCharge", attr_text="'Model'!$D$2"))
    book.defined_names.add(DefinedName("Benefit", attr_text="'Model'!$E$1"))
    source = project / "model.xlsx"
    book.save(source)
    book.close()
    source_sha = workflow.hash_file(source)
    root, manifest = workflow.create_workflow(project / "workflow", {
        "workbook_path": str(source), "step1_source_copy_path": str(source), "workbook_sha256": source_sha,
    })
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)

    def stage(number, title, payload, *, markdown=None, **kwargs):
        rev = workflow.append_stage_artifact(root, number, f"{title}.json", payload, markdown or title, **kwargs)
        if number < 5:
            approve(root, number)
        return rev

    stage(1, "extraction", {})
    stage(2, "index", {})
    specs = [{"target_id": "charge", "selector": "CurrentCharge", "label": "Current charge", "shape": [],
              "start_cells": ["Model!D2"]},
             {"target_id": "benefit", "selector": "Benefit", "label": "Benefit", "shape": [],
              "start_cells": ["Model!E1"]}]
    variables = [{"variable_id": name, "consumer_targets": consumers}
                 for name, consumers in (("shared", ["charge", "benefit"]), ("charge_input", ["charge", "benefit"]),
                                         ("benefit_input", ["benefit"]))]
    design_data = {"design": {"targets": specs, "variables": variables}}
    if with_ontology:
        semantic = "3" * 64
        inputs = {name: {"module": "charge", "boundary_id": name, "binding": "request", "required": True,
                         "allow_blank": False, "default_policy": None, "allowed_range": None, "external_policy": None,
                         "variation_axes": {}, "value": {"name": name, "kind": "scalar", "shape": [], "axes": [],
                                                         "unit": None, "sources": [address], "value_type": None}}
                  for name, address in (("shared", "Model!A1"), ("charge_input", "Model!B1"))}
        design_data.update(schema_version="step3.analysis_design.v1", source=manifest["source"], binding_sha256="4"*64,
                           analysis={"artifacts": {"semantic_plan": {"sha256": semantic}}},
                           ontology={"schema_version": "step3.ontology.v2", "source_sha256": source_sha,
                                     "semantic_plan_sha256": semantic, "formula_language": "act.operators.v1",
                                     "scope": "synthetic", "request_hashes": {}, "dependency_basis": "static",
                                     "case_ids": [], "inputs": inputs, "calculations": {}, "review": [],
                                     "outputs": {
                                         "charge": {"refs": list(inputs), "selector": "CurrentCharge", "result_order": 0,
                                                    "shape": [], "axes": [], "value_type": None, "unit": None,
                                                    "start_cells": ["Model!D2"]},
                                         "benefit": {"refs": ["shared"], "selector": "Benefit", "result_order": 1,
                                                     "shape": [], "axes": [], "value_type": None, "unit": None,
                                                     "start_cells": ["Model!E1"]}}})
    markdown = "\n".join(f"Recorded design fact {index}" for index in range(90)) if with_ontology else None
    design = stage(3, "design", design_data, markdown=markdown)
    design_sha = design["artifact"]["json_sha256"]
    bundle = root / "stage4" / "bundle"
    targets = ["CurrentCharge", "Benefit"]
    formula_cells = [{"address": f"Model!{address}", "variable_id": variable, "indices": indices}
                     for address, variable, indices in (("D1", "charges", [0]), ("D2", "charges", [1]),
                                                          ("E1", "benefit", []))]
    raw_bindings = [{"address": f"Model!{address}", "variable_id": variable, "indices": []}
                    for address, variable in (("A1", "shared"), ("B1", "charge_input"), ("C1", "benefit_input"))]
    case_refs, variants, models = [], [], {}
    tolerances = {"absolute": 1e-9, "relative": 1e-8}
    files, programs = {}, []
    for index, case_id in enumerate(("saved", "increased", "combined"), start=1):
        case = root / "source-cases" / case_id
        refs = {"public_request": put(case / "input_request.json", {"case": case_id})}
        for name in ("raw_request", "producer", "profile"):
            refs[name] = put(case / f"{name}.json", {"case_id": case_id})
        refs["plan"] = put(case / "plan.json", {"case_identity": {"case_id": case_id}, "variables": {
            "charges": {"axes": [{"name": "Period", "keys": ["2026-Q3", "2026-Q4"]}]} if index < 3 else {},
        }})
        amount = 10 + index
        cells = [{"address": item["address"], "role": "source_value", "value": value}
                 for item, value in zip(raw_bindings, (amount, 3, 7), strict=True)]
        cells += [{"address": f"Model!{address}", "role": "calculated_formula", "formula": formula}
                  for address, formula in (("D1", "=A1+B1"), ("D2", "=A1+B1+1"), ("E1", "=A1+C1"))]
        edges = [{"consumer": f"Model!{consumer}", "prerequisite": f"Model!{input_address}",
                  "relationship": "cell_reference"}
                 for consumer, input_address in (("D1", "A1"), ("D1", "B1"), ("D2", "A1"), ("D2", "B1"),
                                                 ("E1", "A1"), ("E1", "C1"))]
        variant = {"variant_id": f"v{index:04d}", "input_sha256": workflow.hash_bytes(case_id.encode()),
                   "dependency_sha256": workflow.hash_bytes(b"dependencies"),
                   "raw_input_sha256": workflow.hash_bytes(str(amount).encode()),
                   "producer_sha256": refs["producer"]["sha256"], "driver_sha256": workflow.hash_bytes(b"driver")}
        refs["trace"] = put(case / "trace.json", {
            "case_id": case_id, "source_sha256": source_sha, "cells": cells, "edges": edges,
            "request_sha256": refs["raw_request"]["sha256"], "producer_sha256": variant["producer_sha256"],
            "input_sha256": variant["raw_input_sha256"],
        })
        variant["trace_sha256"] = refs["trace"]["sha256"]
        metadata = {"formula_cells": formula_cells, "source_sha256": source_sha,
                    "trace_sha256": variant["trace_sha256"], "driver_sha256": variant["driver_sha256"],
                    "named_bindings": {"currentcharge": {"variable_id": "charges", "indices": [1]},
                                       "benefit": {"variable_id": "benefit", "indices": []}}}
        variant["variant_metadata_sha256"] = _canonical_hash(metadata)
        name = f"variant_{variant['variant_id']}.json"
        files[name] = put(bundle / name, metadata)["sha256"]
        function = "charge_shared" if share_programs else f"charge_{variant['variant_id']}"
        group = ("projection", "vectorized", "period", 0, 0, 2, "", False, "charges", function, (), ())
        loop = "\n".join(_render_logical_groups({group: [{"index": 0}, {"index": 1}]}))
        driver = "def run_pricing(values, family_functions):\n" + indent(loop, "    ")
        programs.append(("_" + variant["variant_id"], {function: f"def {function}(values, refs, index):\n    return 1"}, driver))
        variants.append(variant)
        case_refs.append(refs)
        models[case_id] = {"CurrentCharge": amount + 4, "Benefit": amount + 7}

    _write_programs(bundle, programs, {"share_identical_modules": True, "compact_formula_families": True})
    files.update({path.name: workflow.hash_file(path) for path in bundle.glob("*.py")})
    contract = {"design": design, "verified_cases": variants, "support_domain": {
        "status": "exact_cases", "cases": case_refs, "tolerances": tolerances,
    }}
    family = {"mapping_id": "charge_formula", "variable_id": "charges", "source_members": ["Model!D2"]}
    layout = {"source_sha256": source_sha, "target_bindings": {"CurrentCharge": "charges", "Benefit": "benefit"},
              "target_indices": {"CurrentCharge": [1]}, "variable_shapes": {"charges": [2], "benefit": []},
              "raw_bindings": raw_bindings, "variable_contract": contract, "branch_catalog": {}}
    for name, payload in {
        "input_layout.json": layout,
        "source_values.json": {"model!A1": 10, "model!B1": 3, "model!C1": 7},
        "adapter_metadata.json": {"groups": {"period": {"values": ["2026-Q3", "2026-Q4"]}}},
        "external_values.json": {"values": [12, 15]},
        "private_fixed_literals.json": {"records": [{"address": "Model!B1", "value": 3}]},
        "source_map.json": {"formula_cells": formula_cells, "source_mappings": [family]},
        "family_manifest.json": {"source_family_to_function": {"charge_formula": "charge_fn"}, "families": [family]},
    }.items():
        files[name] = put(bundle / name, payload)["sha256"]
    model = put(bundle / "model_manifest.json", {"schema_version": "step4.modular_model.v1",
                                                "source_sha256": source_sha, "files": files})
    files["model_manifest.json"] = model["sha256"]
    stage4 = stage(4, "generation", {"schema_version": "step4.generation_report.v1", "target_names": targets,
                                      "source_sha256": source_sha,
                                      "verified_request_variant_count": len(variants) if formal else 0,
                                      "bundle": {"path": str(bundle), "manifest_path": model["path"], "files": files}},
                   input_stages={3: design_sha},
                   input_files={"source_workbook": source})
    generation_sha = stage4["artifact"]["json_sha256"]
    shared = {"schema_version": "step5.validation_report.v1", "source_sha256": source_sha,
              "stage4_artifact_sha256": generation_sha, "stage4_bundle_manifest_sha256": model["sha256"],
              "stage3_design_sha256": design_sha, "status": "ready_for_review", "tolerances": tolerances,
              "mismatch_count": 0, "first_divergence": None}
    cases, receipts = [], {}
    inputs = {"bundle_manifest": bundle / "model_manifest.json", "source_workbook": source}
    for (case_id, values), refs, variant in zip(models.items(), case_refs, variants, strict=True):
        standalone = root / "stage5" / "execution" / case_id
        result = put(standalone / "model_result.json", {"targets": values, "target_axes": {"CurrentCharge": []}})
        validation = put(standalone / "validation.json", {"result_path": result["path"], "result_sha256": result["sha256"],
                         "stage4_artifact_sha256": generation_sha, "source_sha256": source_sha,
                         "input_sha256": variant["input_sha256"], "dependency_sha256": variant["dependency_sha256"],
                         "request_sha256": refs["public_request"]["sha256"], "bundle_files": files})
        validation["result_sha256"] = result["sha256"]
        oracle = put(standalone / "oracle.json", {"named_targets": {key: {"value": val} for key, val in values.items()},
                     "stage4_artifact_sha256": generation_sha, "source_sha256": source_sha,
                     "input_sha256": variant["input_sha256"], "validation_sha256": validation["sha256"]})
        receipt = {**shared, "execution_mode": "variable_input", "input_sha256": variant["input_sha256"],
                   "dependency_sha256": variant["dependency_sha256"], "standalone_validation": validation,
                   "oracle": oracle, "target_results": {k: {"excel": v, "model": v, "matched": True}
                                                         for k, v in values.items()},
                   "exact_case": {"case_id": case_id, "references": refs, "variant": variant}}
        receipts[case_id] = receipt
        ref = put(root / "stage5" / "cases" / case_id / "case_report.json", receipt)
        cases.append({"case_id": case_id, "report": ref, "input_sha256": variant["input_sha256"],
                      "trace_sha256": refs["trace"]["sha256"], "request_sha256": refs["public_request"]["sha256"],
                      "validation": {k: validation[k] for k in ("path", "sha256")}, "native_oracle": oracle,
                      "model_result": result})
        for label, item in {"report": ref, **refs, "validation": validation,
                            "native_oracle": oracle, "model_result": result}.items():
            inputs[f"{case_id}:{label}"] = item["path"]
    if formal:
        report = {**shared, "execution_mode": "exact_cases", "cases": cases, "case_count": len(cases),
                  "variation_coverage": {"status": "pass", "case_count": len(cases)}}
    else:
        report = {**receipts["saved"], "execution_mode": "saved_scenario", "acceptance_scope": "baseline_only"}
        del report["exact_case"]
    revision = stage(5, "validation_report", report, input_files={name: root / path for name, path in inputs.items()},
                     input_stages={4: generation_sha})
    return root, revision, cases, receipts
