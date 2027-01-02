"""Regenerate a temporary bundle with at most one typed expression substituted."""

from copy import deepcopy
from pathlib import Path
import subprocess
import sys

from excel_to_act.references import traced_table_column
from excel_to_act.steps import calculation_plan, conversion_workflow as workflow
from excel_to_act.steps.step3.calculation import _Parser, _parse_reference
from excel_to_act.steps.step4.generator import _bundle_files
from excel_to_act.steps.step4.modular_bundle import build_modular_bundle_files
from excel_to_act.steps.step4.modular_compiler import build_source_cell_index
from excel_to_act.steps.step5 import workflow as step5


def _source_trees(trace):
    result = {}
    for record in trace["cells"]:
        if record["role"] == "calculated_formula":
            key = step5._address_key(record["address"])
            sheet = record["address"].rsplit("!", 1)[0]
            tables = record.get("table_columns", {})
            result[key] = _Parser(
                record["formula"],
                sheet,
                keep_anchors=True,
                resolve_table=lambda token: traced_table_column(tables, token, sheet),
            ).parse()
    return result


def replace_program(semantic_plan, trace, programs, address, choose):
    key = step5._address_key(address)
    matches = [
        item
        for item in semantic_plan["source_mappings"]
        if any(step5._address_key(item_address) == key for item_address in item["source_members"])
    ]
    members = [item for item in trace["cells"] if step5._address_key(item["address"]) == key]
    if len(matches) != 1 or len(members) != 1:
        raise ValueError("candidate has no unique generation mapping")
    mapping, member = matches[0], members[0]
    ref = _parse_reference(address, "")
    index = build_source_cell_index(semantic_plan)
    owner = index.get((ref.sheet.casefold(), ref.min_row, ref.min_col), ())
    if (
        len(mapping["source_members"]) != 1
        or len(owner) != 1
        or owner[0].indices
        or owner[0].variable_id != mapping["variable_id"]
        or sum(
            item["variable_id"] == mapping["variable_id"]
            or item["equation_family_id"] == mapping["equation_family_id"]
            for item in semantic_plan["source_mappings"]
        )
        != 1
        or member["role"] != "calculated_formula"
        or member.get("array_ref")
        or member.get("single_cell_array")
        or member.get("shared_formula_origin")
    ):
        raise ValueError("candidate must map to an unshared scalar formula family")
    result = deepcopy(programs) if programs is not None else _source_trees(trace)
    if key not in result:
        raise ValueError("candidate program is missing from the current generator")
    result[key] = choose(result[key])
    return result


def regenerate(root, trace_path, destination, address, choose):
    manifest, revision = workflow.require_stage_approved(root, 3)
    artifact = revision["artifact"]
    stage3 = workflow.read_json(root / artifact["json"])
    stage3["_artifact_sha256"] = artifact["json_sha256"]
    if (
        manifest.get("tool_interfaces")
        or stage3["design"].get("tool_interface")
        or workflow.workflow_origin(manifest) == "attached"
    ):
        raise ValueError("research regeneration supports only native saved-scenario bundles")
    plan, pointer = calculation_plan.for_generation(root, manifest, revision, stage3)
    destination.mkdir()

    def build(**inputs):
        if inputs["external_capture"] or inputs["hybrid"] or inputs["variable_interface"]:
            raise ValueError("research regeneration needs a standalone saved scenario")
        if choose is not None:
            inputs["programs"] = replace_program(
                inputs["semantic_plan"], inputs["trace"], inputs["programs"], address, choose
            )
        return build_modular_bundle_files(**inputs)

    return _bundle_files(
        stage3, trace_path, destination, root, plan=plan, pointer=pointer, bundle_builder=build
    )


# The generated runner starts without the checkout, source workbook or user site on its path.
_MODEL_RUNNER = (
    "import runpy,sys; sys.path.insert(0,'.'); "
    "sys.argv=['model.py','--out','model_result.json','--execution-paths','execution_paths.json']; "
    "runpy.run_path('model.py',run_name='__main__')"
)


def run_bundle(built, directory, timeout, env):
    bundle = Path(built["bundle"])
    directory.mkdir()
    step5._copy_bundle_files(bundle, built["bundle_hashes"], directory)
    completed = subprocess.run(
        [sys.executable, "-I", "-B", "-S", "-c", _MODEL_RUNNER],
        cwd=directory,
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        timeout=timeout,
        check=False,
    )
    if completed.returncode != 0:
        raise RuntimeError("isolated model execution failed")
    result = workflow.read_json(directory / "model_result.json")
    result["execution_paths"] = workflow.read_json(directory / "execution_paths.json")
    if (
        result.get("status") != "pass"
        or result["source_sha256"] != built["manifest"]["source_sha256"]
    ):
        raise ValueError("isolated trial result does not bind its source")
    return result
