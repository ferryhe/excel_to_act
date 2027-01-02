"""Run the standalone generated model and reconcile it with a fresh Excel oracle."""

from __future__ import annotations

import ast
from collections import Counter, defaultdict
from collections.abc import Callable
from functools import lru_cache
from graphlib import CycleError, TopologicalSorter
import hashlib
import json
import math
from pathlib import Path, PurePosixPath
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.conversion_workflow import (
    append_stage_artifact,
    design_question_lines,
    display_report_value,
    hash_file,
    load_workflow,
    read_json,
    require_stage_approved,
)
from excel_to_act.steps.step3.calculation import (
    CellRange,
    _formula_signature,
    _parse_reference,
    _verify_oracle_rate_readback,
    capture_excel_oracle,
)
from excel_to_act.steps.step3.exact_cases import verify_case_semantic_pair
from excel_to_act.steps.step4.external_inputs import validate_same_request_external_data
from excel_to_act.steps.step4.modular_bundle import _canonical_hash
from excel_to_act.steps.step5.variations import variation_coverage
from excel_to_act.steps.step5.branches import BranchCoverageGaps, verify_branch_acceptance
from excel_to_act.steps.native_policy import has_native_macro_policy


_LEGACY_GP_PRIMARY = {"C3", "C4", "C6", "C7", "C8", "J48", "O26"}
_STDLIB = {
    "__future__",
    "argparse",
    "collections",
    "contextvars",
    "copy",
    "dataclasses",
    "datetime",
    "decimal",
    "functools",
    "hashlib",
    "itertools",
    "json",
    "math",
    "operator",
    "pathlib",
    "re",
    "statistics",
    "sys",
    "typing",
    "unicodedata",
}
_VARIANT_IMPORTS = {
    ast.dump(ast.parse(f'importlib.import_module(f"{prefix}_{{variant_id}}")', mode="eval").body)
    for prefix in ("formula_families", "pricing")
}
_PythonChecks = set[tuple[str, Path, bytes, bool, frozenset[str], frozenset[str], frozenset[str]]]


def _inside(path: Path, parent: Path) -> bool:
    try:
        path.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def _reserve_evidence_dir(parent: Path, prefix: str) -> Path:
    parent.mkdir(parents=True, exist_ok=True)
    attempt = 1
    while True:
        path = parent / f"{prefix}{attempt:04d}"
        try:
            path.mkdir()
            return path
        except FileExistsError:
            attempt += 1


def _bundle_file_paths(bundle: Path, expected_files: Any) -> list[tuple[str, Path]]:
    if not isinstance(expected_files, dict) or not expected_files:
        raise ValueError("generated bundle must declare its complete file/hash ledger")
    result: list[tuple[str, Path]] = []
    for name, expected_hash in sorted(expected_files.items()):
        if not isinstance(name, str) or not name or not isinstance(expected_hash, str):
            raise ValueError("generated bundle file ledger entries must map relative paths to SHA-256 strings")
        relative = PurePosixPath(name.replace("\\", "/"))
        if relative.is_absolute() or any(part in {"", ".", ".."} for part in relative.parts):
            raise ValueError(f"generated bundle file path is not a safe relative path: {name}")
        path = (bundle / Path(*relative.parts)).resolve()
        if not _inside(path, bundle) or not path.is_file() or hash_file(path) != expected_hash:
            raise ValueError(f"generated bundle file changed or is missing: {name}")
        result.append((name, path))
    return result


def _copy_bundle_files(bundle: Path, expected_files: Any, destination: Path) -> list[str]:
    copied: list[str] = []
    for name, source_path in _bundle_file_paths(bundle, expected_files):
        target_path = destination / Path(*PurePosixPath(name.replace("\\", "/")).parts)
        target_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source_path, target_path)
        copied.append(name)
    return copied


def _stage4(root: Path) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any], Path]:
    workflow, revision = require_stage_approved(root, 4)
    revision_root = root / revision["artifact"]["json"]
    report = read_json(revision_root)
    if not isinstance(report, dict) or report.get("schema_version") != "step4.generation_report.v1":
        raise ValueError("current Step 4 artifact is not a generation report")
    bundle = Path(report["bundle"]["path"]).resolve()
    if not bundle.is_dir() or not _inside(bundle, root / "stage4"):
        raise ValueError("generated bundle is missing or outside this workflow's Stage 4 folder")
    manifest_path = bundle / "model_manifest.json"
    manifest = read_json(manifest_path)
    if manifest.get("schema_version") not in {"step4.generated_model.v1", "step4.modular_model.v1"}:
        raise ValueError("generated bundle manifest is missing or unsupported")
    report_files = report["bundle"].get("files", {})
    _bundle_file_paths(bundle, report_files)
    manifest_files = manifest.get("files", {})
    if not isinstance(manifest_files, dict):
        raise ValueError("generated model manifest must declare the bundle file/hash ledger")
    for name, expected in manifest_files.items():
        if report_files.get(name) != expected:
            raise ValueError(f"generation report and model manifest disagree on bundle file: {name}")
    if manifest.get("source_sha256") != workflow["source"].get("workbook_sha256"):
        raise ValueError("generated bundle source identity differs from this workflow")
    constraints = report.get("execution_constraints")
    if (constraints != manifest.get("execution_constraints")
            or constraints is not None and (
                not isinstance(constraints, dict) or constraints.get("file") != "execution_constraints.json"
                or constraints.get("sha256") != manifest_files.get("execution_constraints.json"))):
        raise ValueError("generation report and model manifest disagree on execution constraints")
    if "hybrid" in report or "hybrid" in manifest:
        inputs = revision["input_files"]
        binding = {"source_sha256": workflow["source"]["workbook_sha256"],
                   "design_sha256": revision["input_stages"]["3"]["json_sha256"],
                   "semantic_plan_sha256": inputs["semantic_plan"]["sha256"],
                   "trace_sha256": inputs["active_trace"]["sha256"],
                   "calculation_plan_sha256": inputs["calculation_plan_json"]["sha256"]}
        if (manifest["schema_version"] != "step4.modular_model.v1"
                or not {"hybrid.py", "hybrid_plan.json"} <= manifest_files.keys()
                or report_files.keys() != manifest_files.keys() | {"model_manifest.json"}
                or report["calculation_plan"] != workflow.get("calculation_plan")
                or report["calculation_plan"]["artifact"]["json_sha256"] != binding["calculation_plan_sha256"]
                or report.get("hybrid") != binding or manifest.get("hybrid") != binding
                or read_json(bundle / "hybrid_plan.json").get("binding") != binding):
            raise ValueError("hybrid package differs from the approved generation or calculation plan")
    return workflow, revision, report, bundle


def _bound_stage3_design(root: Path, workflow: dict[str, Any], stage4_revision: dict[str, Any]) -> dict[str, Any]:
    """Read only the Step 3 design pair explicitly bound by the approved Stage 4 revision."""
    binding = stage4_revision.get("input_stages", {}).get("3")
    if not isinstance(binding, dict):
        return {}
    revisions = workflow.get("stages", {}).get("3", {}).get("revisions", [])
    revision = next((item for item in revisions if item.get("revision") == binding.get("revision")), None)
    if revision is None:
        return {}
    artifact = revision.get("artifact", {})
    if any(artifact.get(key) != binding.get(key) for key in ("json_sha256", "md_sha256")):
        raise ValueError("Stage 4 target-shape binding does not match its Stage 3 artifact pair")
    json_path, md_path = root / artifact.get("json", ""), root / artifact.get("md", "")
    if (not json_path.is_file() or not md_path.is_file()
            or hash_file(json_path) != binding.get("json_sha256")
            or hash_file(md_path) != binding.get("md_sha256")):
        raise ValueError("bound Stage 3 design artifact pair changed")
    payload = read_json(json_path)
    design = payload.get("design") if isinstance(payload, dict) else None
    return design if isinstance(design, dict) else {}


def _target_shapes(design: dict[str, Any]) -> dict[str, list[int]]:
    targets = design.get("targets")
    if not isinstance(targets, list):
        return {}
    return {item["selector"]: item["shape"] for item in targets
            if isinstance(item, dict) and isinstance(item.get("selector"), str)
            and isinstance(item.get("shape"), list)}


def _bound_rate_overrides(bundle: Path, manifest: dict[str, Any],
                          request_values: dict | None = None) -> list[dict[str, Any]]:
    layout = read_json(bundle / "input_layout.json")
    if (layout.get("external_capture", {}).get("source_mode") != "rate_file"
            or (layout.get("variable_contract") is None) != (request_values is None)):
        raise ValueError("direct rate inputs require a rate file and the matching request mode")
    payload = read_json(bundle / "external_values.json")
    values = payload["values"]
    if (payload.get("schema_version") != "step4.external_values.v1"
            or payload.get("source_sha256") != manifest.get("source_sha256")
            or not isinstance(values, dict)
            or _canonical_hash(values) != payload.get("values_sha256")
            or payload["values_sha256"] != manifest.get("external_values_sha256")):
        raise ValueError("direct rate values differ from the approved bundle")
    if request_values is not None:
        if not isinstance(request_values, dict) or request_values.keys() != values.keys():
            raise ValueError("direct rate vectors differ from the approved request boundary")
        values = request_values
    cuts = {_address_key(item["address"]): item for item in payload["formula_cut_members"]}
    result = []
    seen = set()
    for boundary in payload["boundaries"]:
        variable = boundary["boundary_variable_id"]
        reference = _parse_reference(boundary["source_range"], "")
        vector = values[variable]
        if (reference is None or not reference.sheet or reference.min_col != reference.max_col
                or not isinstance(vector, list) or len(vector) != reference.max_row - reference.min_row + 1
                or boundary["shape"] != [len(vector)]):
            raise ValueError(f"invalid direct rate extent or vector length: {variable}")
        for row, value in enumerate(vector, reference.min_row):
            address = f"{reference.sheet}!{get_column_letter(reference.min_col)}{row}"
            key = _address_key(address)
            cut = cuts.get(key)
            if (key in seen or cut is None or cut.get("boundary_variable_id") != variable
                    or type(value) not in {int, float} or not math.isfinite(value)):
                raise ValueError(f"invalid direct rate coordinate: {address}")
            result.append({"address": address, "source_formula": cut["formula"], "value": value})
            seen.add(key)
    if (not result or len(result) != manifest.get("external_input_count")
            or len(result) != len(payload["formula_cut_members"])
            or seen != {_address_key(address) for address in manifest["external_input_addresses"]}):
        raise ValueError("direct rate coordinates do not match the approved bundle")
    return result


def _check_direct_rates(bundle: Path, manifest: dict, oracle: dict,
                        model_result: dict, variable_mode: bool) -> dict | None:
    if manifest.get("external_source_mode") == "rate_file":
        values = model_result.get("external_inputs") if variable_mode else None
        _verify_oracle_rate_readback(oracle, _bound_rate_overrides(bundle, manifest, values))
        return {_address_key(address): record for address, record in oracle["rate_readback"].items()}
    if oracle.get("rate_overrides") or oracle.get("rate_readback"):
        raise ValueError("oracle substituted rates for a bundle without approved rate inputs")
    return None


def capture_oracle(workflow_dir: Path, targets: list[str] | None = None,
                   ranges: list[str] | None = None,
                   validation_path: Path | None = None) -> dict[str, Any]:
    """Capture new native Excel evidence without advancing the Stage 5 checkpoint."""
    try:
        root, workflow = load_workflow(workflow_dir)
        conversion._require_upstream_writable(workflow)
        workflow, stage4_revision, report, bundle = _stage4(root)
        overrides = None
        input_sha256 = None
        if validation_path is not None:
            validation_path = validation_path.resolve()
            if not _inside(validation_path, root / "stage5"):
                raise ValueError("variable validation must be inside this workflow's Stage 5 directory")
            validation = read_json(validation_path)
            if (validation.get("status") != "pass" or validation.get("execution_mode") != "variable_input"
                    or validation.get("stage4_artifact_sha256") != stage4_revision["artifact"]["json_sha256"]):
                raise ValueError("variable validation is stale or is not an input-taking execution")
            result_path = Path(validation["result_path"]).resolve()
            if (not _inside(result_path, root / "stage5") or hash_file(result_path) != validation.get("result_sha256")):
                raise ValueError("variable validation result is missing or changed")
            model_result = read_json(result_path)
            input_sha256 = model_result.get("input_sha256")
            raw = model_result.get("raw_inputs")
            contract = read_json(bundle / "input_layout.json").get("variable_contract")
            expected = {binding["address"] for spec in contract["mutable"].values()
                        for binding in spec["bindings"]} if isinstance(contract, dict) else set()
            if (not isinstance(input_sha256, str) or len(input_sha256) != 64
                    or not isinstance(raw, dict) or set(raw) != expected or not expected
                    or validation.get("input_sha256") != input_sha256):
                raise ValueError("variable validation input digest or raw source mapping is incomplete")
            request_path = validation_path.parent / "input_request.json"
            if not request_path.is_file() or hash_file(request_path) != validation.get("request_sha256"):
                raise ValueError("same-request external data is missing or changed")
            request = read_json(request_path)
            external_values = validate_same_request_external_data(request.get("external_data"),
                                                                   contract, input_sha256)
            if external_values != model_result.get("external_inputs"):
                raise ValueError("same-request external data differs from standalone execution")
            overrides = [{"address": address, "value": value} for address, value in sorted(raw.items())]
        source = Path(workflow["source"]["workbook_path"]).resolve()
        requested_targets = list(dict.fromkeys(targets if targets is not None else report.get("target_names", [])))
        manifest_path = bundle / "model_manifest.json"
        manifest = read_json(manifest_path) if manifest_path.is_file() else None
        if ranges is not None:
            planned_ranges = ranges
        elif validation_path is not None and contract.get("support_domain", {}).get("status") == "exact_cases":
            if manifest is None:
                raise ValueError("exact-case oracle requires the generated model manifest")
            _case_id, _case_refs, _variant, case_trace = _current_exact_case(
                contract, validation, workflow["source"]["workbook_sha256"])
            planned_ranges = _case_formula_ranges(case_trace)
            planned_ranges.extend(manifest.get("external_input_ranges", []))
            age_axis = manifest.get("external_age_axis")
            if isinstance(age_axis, dict) and isinstance(age_axis.get("source_range"), str):
                planned_ranges.append(age_axis["source_range"])
        else:
            planned_ranges = (report.get("oracle_ranges") or report.get("comparison_ranges")
                              or (["Premium!B9:CD115"] if "GP" in requested_targets else []))
        unique_ranges = {}
        for requested in planned_ranges:
            reference = _parse_reference(requested, "")
            key = reference.address.casefold() if reference is not None and reference.sheet else requested
            unique_ranges.setdefault(key, requested)
        requested_ranges = list(unique_ranges.values())
        if not requested_targets and not requested_ranges:
            raise ValueError("request a target name or a finite range")
        output_dir = _reserve_evidence_dir(root / "stage5", "oracle-attempt-")
        design = _bound_stage3_design(root, workflow, stage4_revision)
        declared_shapes = _target_shapes(design)
        oracle_options = ({"input_overrides": overrides, "input_sha256": input_sha256,
                           "scenario_id": input_sha256} if overrides is not None else {})
        if manifest is not None:
            if overrides is None:
                primary = _saved_primary_inputs(bundle, manifest, report)
                if primary is not None:
                    oracle_options["primary_input_addresses"] = sorted(primary)
            if manifest.get("external_source_mode") == "rate_file":
                oracle_options["rate_overrides"] = _bound_rate_overrides(
                    bundle, manifest, external_values if overrides is not None else None)
        result = capture_excel_oracle(
            source, output_dir, targets=requested_targets, ranges=requested_ranges,
            target_shapes={name: declared_shapes[name] for name in requested_targets if name in declared_shapes},
            **oracle_options,
        )
        if result.get("status") != "pass":
            return {**result, "tool": "step5.oracle", "status": "blocked"}
        oracle_path = output_dir / "excel_oracle.json"
        oracle = read_json(oracle_path)
        oracle["tool"] = "step5.oracle"
        oracle["stage4_artifact_sha256"] = stage4_revision["artifact"]["json_sha256"]
        oracle["scenario_ids"] = report.get("scenario_ids", [])
        if validation_path is not None:
            oracle["validation_sha256"] = hash_file(validation_path)
        oracle_path.write_text(json.dumps(oracle, indent=2, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")
        result["tool"] = "step5.oracle"
        result["artifact_sha256"] = hash_file(oracle_path)
        result["artifact"] = str(oracle_path)
        result["markdown"] = str(output_dir / "excel_oracle.md")
        result["stage_advanced"] = False
        return result
    except Exception as exc:
        return {"schema_version": "gp.excel_oracle.v1", "tool": "step5.oracle", "status": "blocked",
                "reason": str(exc), "stage_advanced": False}


def _verify_python(bundle: Path, manifest: dict[str, Any],
                   python_checks: _PythonChecks | None = None, *, hybrid: bool = False) -> list[str]:
    failures: list[str] = []
    try:
        files = _bundle_file_paths(bundle, manifest.get("files"))
    except (OSError, ValueError) as exc:
        return [str(exc)]
    python_files = [(name, path) for name, path in files if path.suffix == ".py"]
    if not any(name == "model.py" for name, _path in python_files):
        failures.append("generated bundle is missing model.py")
    local_modules = frozenset(PurePosixPath(name.replace("\\", "/")).stem for name, _path in python_files)
    modular_bundle = (manifest.get("execution_kind") == "modular"
                      or manifest.get("schema_version") == "step4.modular_model.v1")
    stdlib = frozenset(_STDLIB)
    variant_imports = frozenset(_VARIANT_IMPORTS)
    for name, path in python_files:
        source_bytes = path.read_bytes()
        allowed = stdlib
        if hybrid and modular_bundle and manifest.get("hybrid") and name == "hybrid.py":
            from excel_to_act.steps.step4 import hybrid_runtime
            if source_bytes != Path(hybrid_runtime.__file__).read_bytes():
                failures.append("hybrid.py differs from the trusted runtime in this installation")
                continue
            allowed = allowed | {"array", "ctypes", "time", "cuda"}
        if python_checks is not None:
            source_hash = hashlib.sha256(source_bytes).digest()
            if source_hash.hex() != manifest["files"][name]:
                failures.append(f"generated bundle file changed or is missing: {name}")
                continue
            check = (name, path, source_hash, modular_bundle,
                     local_modules, allowed, variant_imports)
            if check in python_checks:
                continue
        source = source_bytes.decode("utf-8")
        failure_count = len(failures)
        try:
            compile(source, name, "exec")
            tree = ast.parse(source, filename=name)
        except (SyntaxError, UnicodeError) as exc:
            failures.append(f"{name} does not compile: {exc}")
            continue
        variant_loader = modular_bundle and name == "model.py" and "importlib" not in local_modules
        if modular_bundle and name == "model.py":
            allowed = allowed | {"concurrent", "multiprocessing", "os"}
        if modular_bundle and name == "modular_runtime.py":
            allowed = allowed | {"ast", "bisect"}
        nodes = list(ast.walk(tree))
        variant_loaders = {node.func.value for node in nodes
                           if variant_loader and isinstance(node, ast.Call)
                           and isinstance(node.func, ast.Attribute) and ast.dump(node) in variant_imports}
        for node in nodes:
            if isinstance(node, ast.Import):
                for alias in node.names:
                    root_name = alias.name.split(".", 1)[0]
                    if root_name == "importlib":
                        if not (variant_loader and alias.name == "importlib" and alias.asname is None):
                            failures.append(f"{name} imports unsupported module {alias.name}")
                    elif root_name not in allowed and root_name not in local_modules:
                        failures.append(f"{name} imports unsupported module {root_name}")
            elif isinstance(node, ast.ImportFrom) and node.module:
                root_name = node.module.split(".", 1)[0]
                if (node.level or root_name == "importlib"
                        or (root_name not in allowed and root_name not in local_modules)):
                    failures.append(f"{name} imports unsupported module {root_name}")
            elif (isinstance(node, ast.Name) and node.id in {"importlib", "__import__"}
                  and node not in variant_loaders):
                failures.append(f"{name} uses an unsupported dynamic import at line {node.lineno}")
        if python_checks is not None and len(failures) == failure_count:
            python_checks.add(check)
    for name, _path in files:
        if Path(name).suffix.casefold() in {".xls", ".xlsx", ".xlsm"}:
            failures.append(f"source workbook must not be included in the generated bundle: {name}")
    python_names = {name for name, _path in python_files}
    runtime_name = "modular_runtime.py" if modular_bundle else "runtime.py"
    if runtime_name not in python_names:
        failures.append(f"generated bundle is missing {runtime_name}")
    raw_values = read_json(bundle / "source_values.json")
    if not isinstance(raw_values, dict):
        failures.append("source_values.json is not an object")
        return failures
    raw_addresses = set(manifest.get("raw_input_addresses", []))
    formula_addresses = set(manifest.get("formula_addresses", []))
    if set(raw_values) != raw_addresses:
        failures.append("source_values.json keys do not match the generated manifest raw-input ledger")
    if raw_addresses & formula_addresses:
        failures.append("a formula address is also listed as a raw input")
    if modular_bundle:
        layout_path = bundle / "input_layout.json"
        layout = read_json(layout_path) if layout_path.is_file() else {}
        contract = layout.get("variable_contract") if isinstance(layout, dict) else None
        cases = contract.get("verified_cases") if isinstance(contract, dict) else None
        if cases is not None:
            if not isinstance(cases, list) or "input_layout.json" not in manifest["files"]:
                failures.append("verified formula variants must be declared in the hashed input layout")
            else:
                for case in cases:
                    if not isinstance(case, dict) or "variant_id" not in case:
                        continue
                    variant_id = case["variant_id"]
                    if (not isinstance(variant_id, str) or re.fullmatch(r"v[0-9]{4,}", variant_id) is None
                            or not {f"formula_families_{variant_id}.py", f"pricing_{variant_id}.py",
                                    f"variant_{variant_id}.json"} <= manifest["files"].keys()):
                        failures.append(f"generated bundle has an invalid or incomplete formula variant: {variant_id!r}")
        bindings = layout.get("external_bindings", []) if isinstance(layout, dict) else None
        if not isinstance(bindings, list):
            failures.append("modular input_layout.json has no external-binding list")
            bindings = []
        external_ids: list[str] = []
        bound_external_addresses: list[str] = []
        for binding in bindings:
            if not isinstance(binding, dict) or not isinstance(binding.get("variable_id"), str):
                failures.append("modular external binding is malformed")
                continue
            variable_id = binding["variable_id"]
            external_ids.append(variable_id)
            shape = binding.get("shape")
            addresses = binding.get("addresses")
            indices = binding.get("indices")
            if (not isinstance(shape, list) or len(shape) != 1 or not isinstance(shape[0], int)
                    or isinstance(shape[0], bool) or shape[0] < 1
                    or not isinstance(addresses, list) or len(addresses) != shape[0]
                    or not isinstance(indices, list) or len(indices) != shape[0]):
                failures.append(f"modular external binding has an invalid shape or coordinate ledger: {variable_id}")
                continue
            try:
                normalized = [_address_key(address) for address in addresses]
            except (TypeError, ValueError) as exc:
                failures.append(f"modular external binding has an invalid source address: {variable_id}: {exc}")
                continue
            if len(set(normalized)) != len(normalized):
                failures.append(f"modular external binding repeats a source coordinate: {variable_id}")
            bound_external_addresses.extend(normalized)
            if indices != [[index] for index in range(shape[0])]:
                failures.append(f"modular external binding indices are not a complete vector: {variable_id}")
        if len(set(external_ids)) != len(external_ids):
            failures.append("modular external bindings repeat a variable ID")
        try:
            declared_external_addresses = [_address_key(address)
                                           for address in manifest.get("external_input_addresses", [])]
        except (TypeError, ValueError) as exc:
            failures.append(f"generated manifest has an invalid external input address: {exc}")
            declared_external_addresses = []
        if (len(set(declared_external_addresses)) != len(declared_external_addresses)
                or set(declared_external_addresses) != set(bound_external_addresses)
                or len(declared_external_addresses) != manifest.get("external_input_count", 0)):
            failures.append("generated external address ledger differs from its logical bindings")
        try:
            normalized_raw_addresses = {_address_key(address) for address in raw_addresses}
            normalized_formula_addresses = {_address_key(address) for address in formula_addresses}
        except (TypeError, ValueError) as exc:
            failures.append(f"generated source/formula address ledger is invalid: {exc}")
            normalized_raw_addresses, normalized_formula_addresses = set(), set()
        if set(bound_external_addresses) & (normalized_raw_addresses | normalized_formula_addresses):
            failures.append("an external boundary coordinate overlaps a raw or calculated formula address")

        if external_ids:
            external_name = "external_values.json"
            if external_name not in manifest.get("files", {}) or not (bundle / external_name).is_file():
                failures.append("generated bundle is missing its declared external_values.json ledger")
            else:
                try:
                    external = read_json(bundle / external_name)
                    values = external.get("values") if isinstance(external, dict) else None
                    capture_binding = layout.get("external_capture", {})
                    values_sha = hashlib.sha256(
                        (json.dumps(values, sort_keys=True, ensure_ascii=False, separators=(",", ":")) + "\n")
                        .encode("utf-8")).hexdigest()
                    if (not isinstance(external, dict)
                            or external.get("schema_version") != "step4.external_values.v1"
                            or external.get("source_sha256") != manifest.get("source_sha256")
                            or external.get("capture_artifact_sha256") != capture_binding.get("artifact_sha256")
                            or external.get("capture_artifact_sha256") != manifest.get("external_capture_artifact_sha256")
                            or external.get("capture_sha256") != manifest.get("external_capture_sha256")
                            or external.get("values_sha256") != manifest.get("external_values_sha256")
                            or external.get("values_sha256") != values_sha
                            or not isinstance(values, dict) or set(values) != set(external_ids)):
                        failures.append("external_values.json is stale or differs from the generated external bindings")
                    else:
                        for binding in bindings:
                            vector = values.get(binding["variable_id"])
                            if not isinstance(vector, list) or len(vector) != binding["shape"][0]:
                                failures.append("external_values.json has an invalid vector shape: "
                                                + binding["variable_id"])
                except (OSError, ValueError, TypeError) as exc:
                    failures.append(f"external_values.json cannot be validated: {exc}")
        elif declared_external_addresses or manifest.get("external_input_count", 0):
            failures.append("generated manifest declares external coordinates without logical bindings")
    if manifest.get("formula_cache_inputs") is not False:
        failures.append("generated manifest permits formula-cache inputs")
    return failures


def _hybrid_summary(stats):
    return (f"Hybrid mode `{stats['mode']}` ran {stats['kernel_count']} CUDA kernels. "
            f"GPU results contributed to {stats['direct_targets']} direct and "
            f"{stats['downstream_targets']} downstream targets.")


def validate_generated(workflow_dir: Path, request_path: Path | None = None, *,
                       python_checks: _PythonChecks | None = None,
                       hybrid_mode: str | None = None) -> dict[str, Any]:
    """Compile and run the generated bundle in an isolated directory with no workbook."""
    try:
        root, workflow = load_workflow(workflow_dir)
        conversion._require_upstream_writable(workflow)
        _workflow, stage4_revision, report, bundle = _stage4(root)
        manifest = read_json(bundle / "model_manifest.json")
        hybrid = "hybrid" in report
        observe_paths = not hybrid and manifest.get("execution_path_evidence") == 1
        if hybrid:
            if request_path is not None:
                raise ValueError("hybrid generation supports only the saved scenario")
            if hybrid_mode is None:
                hybrid_mode = "auto"
            if hybrid_mode not in ("cpu", "auto", "require-device"):
                raise ValueError("expected hybrid mode cpu, auto or require-device")
        elif hybrid_mode is not None:
            raise ValueError("--hybrid-mode requires a bundle generated with --hybrid")
        failures = _verify_python(bundle, manifest, python_checks, hybrid=hybrid)
        if failures:
            raise ValueError("generated-code checks failed: " + "; ".join(failures[:12]))
        attempt_dir = _reserve_evidence_dir(root / "stage5" / "execution", "attempt-")
        request_bytes = request_path.read_bytes() if request_path is not None else None
        if request_bytes is not None:
            (attempt_dir / "input_request.json").write_bytes(request_bytes)
        with tempfile.TemporaryDirectory(prefix="step5-standalone-") as temp_name:
            isolated = Path(temp_name)
            copied_files = _copy_bundle_files(bundle, report["bundle"].get("files", {}), isolated)
            if set(copied_files) != set(report["bundle"].get("files", {})):
                raise ValueError("isolated validation did not receive every declared bundle file")
            if (isolated / Path(workflow["source"]["workbook_path"]).name).exists():
                raise ValueError("source workbook was copied into the standalone validation directory")
            result_path = isolated / "model_result.json"
            if request_bytes is not None:
                (isolated / "input_request.json").write_bytes(request_bytes)
            if hybrid:
                runner = ("import json,sys\nfrom pathlib import Path\nsys.path.insert(0,sys.argv[1])\n"
                          "from hybrid import HybridModel\nwith HybridModel() as model:\n"
                          "    result = model.run_model(sys.argv[3])\n"
                          "Path(sys.argv[2]).write_text(json.dumps(result, sort_keys=True), encoding='utf-8')")
                option = hybrid_mode
            else:
                runner = (
                    "import runpy,sys; model_dir=sys.argv[1]; output=sys.argv[2]; "
                    "sys.path.insert(0,model_dir); sys.argv=[model_dir+'/model.py','--out',output]"
                    "+(['--inputs',model_dir+'/input_request.json'] if sys.argv[3]=='1' else [])"
                    + (
                        "+['--execution-paths',model_dir+'/execution_paths.json']"
                        if observe_paths
                        else ""
                    )
                    + "; "
                    + "runpy.run_path(sys.argv[0],run_name='__main__')"
                )
                option = "1" if request_bytes is not None else "0"
            completed = subprocess.run([sys.executable, "-I", "-c", runner, str(isolated), str(result_path), option],
                                       cwd=isolated, capture_output=True, text=True, timeout=600, check=False)
            if completed.returncode != 0 or not result_path.is_file():
                detail = (completed.stderr or completed.stdout).strip()[-3000:]
                raise ValueError(f"generated standalone run failed with exit {completed.returncode}: {detail}")
            result_bytes = result_path.read_bytes()
            result = json.loads(result_bytes)
            path_reference = {}
            if observe_paths:
                source = isolated / "execution_paths.json"
                if not source.is_file() or not isinstance(read_json(source), dict):
                    raise ValueError("generated standalone run omitted its execution paths")
                observation = attempt_dir / source.name
                shutil.copyfile(source, observation)
                path_reference = {"execution_paths_sha256": hash_file(observation)}
            if hybrid and (result.get("execution_mode") != "saved_scenario"
                           or result.get("source_sha256") != report["source_sha256"]
                           or result.get("hybrid_binding") != report["hybrid"]
                           or result.get("hybrid", {}).get("mode") != hybrid_mode):
                raise ValueError("hybrid result differs from the generated plan or requested mode")
            if request_bytes is not None and (result.get("execution_mode") != "variable_input"
                                               or not isinstance(result.get("input_sha256"), str)):
                raise ValueError("variable request did not produce a bound variable-input result")
            saved_result = attempt_dir / "model_result.json"
            saved_result.write_bytes(result_bytes)
        stage4_json = root / stage4_revision["artifact"]["json"]
        evidence = {"schema_version": "step5.execution_validation.v1", "tool": "step5.validate",
                    "status": "pass", "source_sha256": workflow["source"]["workbook_sha256"],
                    "stage4_artifact_sha256": stage4_revision["artifact"]["json_sha256"],
                    "generation_report_sha256": hash_file(stage4_json),
                    "bundle_path": str(bundle), "bundle_files": report["bundle"]["files"],
                    "result_path": str(saved_result), "result_sha256": hash_file(saved_result),
                    "execution_mode": result.get("execution_mode"),
                    "input_sha256": result.get("input_sha256"),
                    "dependency_sha256": result.get("dependency_sha256"),
                    "request_sha256": hashlib.sha256(request_bytes).hexdigest() if request_bytes is not None else None,
                    "compile_pass": True, "standalone_run_pass": True,
                    "runtime_dependencies": manifest["runtime_dependencies"] if hybrid else ["Python standard library only"],
                    "source_workbook_present_at_runtime": False, "project_package_required_at_runtime": False,
                    "result_summary": {"cell_count": result.get("cell_count"),
                                       "formula_count": result.get("formula_count"),
                                       "targets": result.get("targets", {})}}
        evidence.update(path_reference)
        if hybrid:
            evidence.update(hybrid=result["hybrid"], hybrid_binding=report["hybrid"])
        evidence_path = attempt_dir / "execution_validation.json"
        evidence_path.write_text(json.dumps(evidence, indent=2, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")
        markdown_path = attempt_dir / "execution_validation.md"
        markdown_path.write_text("\n".join(["# Generated-Code Validation", "", "Status: **Pass**", "",
                                              f"Source SHA-256: `{evidence['source_sha256']}`",
                                              f"Generation report SHA-256: `{evidence['stage4_artifact_sha256']}`",
                                              f"Generated cells: {result.get('cell_count')}; formulas: {result.get('formula_count')}.",
                                              *([_hybrid_summary(result["hybrid"])] if hybrid else []),
                                              "The generated model compiled and ran in an isolated folder without the source workbook or project package.",
                                              "This report contains no native Excel comparison; run `step5 reconcile` separately.", ""]), encoding="utf-8")
        return {"schema_version": evidence["schema_version"], "tool": evidence["tool"], "status": "pass",
                "validation": str(evidence_path), "markdown": str(markdown_path),
                "result": str(saved_result), "result_sha256": evidence["result_sha256"],
                **({"hybrid": result["hybrid"]} if hybrid else {}),
                "execution_mode": evidence["execution_mode"], "input_sha256": evidence["input_sha256"],
                "result_summary": evidence["result_summary"]}
    except Exception as exc:
        return {"schema_version": "step5.execution_validation.v1", "tool": "step5.validate",
                "status": "blocked", "reason": str(exc)}


def _matches(actual: Any, expected: Any, abs_tol: float, rel_tol: float) -> bool:
    if isinstance(actual, dict) or isinstance(expected, dict):
        return (isinstance(actual, dict) and isinstance(expected, dict)
                and set(actual) == set(expected) == {"excel_error"}
                and actual["excel_error"] == expected["excel_error"])
    if isinstance(actual, (list, tuple)) or isinstance(expected, (list, tuple)):
        if not isinstance(actual, (list, tuple)) or not isinstance(expected, (list, tuple)):
            return False
        return len(actual) == len(expected) and all(
            _matches(left, right, abs_tol, rel_tol) for left, right in zip(actual, expected)
        )
    if isinstance(actual, bool) or isinstance(expected, bool):
        return actual is expected
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return math.isclose(float(actual), float(expected), abs_tol=abs_tol, rel_tol=rel_tol)
    return actual == expected


def _value_has_shape(value: Any, shape: list[int]) -> bool:
    if not shape:
        return not isinstance(value, (list, tuple))
    if len(shape) == 1:
        return (isinstance(value, (list, tuple)) and len(value) == shape[0]
                and all(not isinstance(item, (list, tuple)) for item in value))
    if len(shape) == 2:
        return (isinstance(value, (list, tuple)) and len(value) == shape[0]
                and all(isinstance(row, (list, tuple)) and len(row) == shape[1]
                        and all(not isinstance(item, (list, tuple)) for item in row) for row in value))
    return False


def _with_native_errors(value: Any, errors: Any) -> Any:
    if isinstance(errors, str) and errors:
        return {"excel_error": errors}
    if isinstance(value, (list, tuple)) and isinstance(errors, (list, tuple)) and len(value) == len(errors):
        return [_with_native_errors(item, error) for item, error in zip(value, errors)]
    return value


def _compare_named_targets(
    expected_names: set[str],
    actual_targets: Any,
    native_targets: Any,
    target_specs: dict[str, Any],
    abs_tol: float,
    rel_tol: float,
    *,
    reject_extra=False,
) -> tuple[dict[str, Any], list[dict[str, Any]], int]:
    results: dict[str, Any] = {}
    mismatches: list[dict[str, Any]] = []
    compared = 0
    actual_targets = actual_targets if isinstance(actual_targets, dict) else {}
    native_targets = native_targets if isinstance(native_targets, dict) else {}
    if reject_extra:
        mismatches.extend(
            {"kind": "target_outside_approved_scope", "target": name}
            for name in sorted(actual_targets.keys() - expected_names)
        )
    for name in sorted(expected_names):
        native = native_targets.get(name)
        if not isinstance(native, dict) or "value" not in native:
            mismatches.append({"kind": "target_missing_from_oracle", "target": name})
            continue
        if name not in actual_targets:
            mismatches.append({"kind": "target_missing_from_model", "target": name})
            continue
        compared += 1
        target = target_specs.get(name)
        shape = target.get("shape", []) if isinstance(target, dict) else []
        if not isinstance(shape, list):
            shape = []
        model_value = actual_targets[name]
        excel_value = native["value"]
        native_errors = native.get("excel_errors")
        recorded_shape = native.get("shape")
        shape_mismatch = (
            (bool(shape) and recorded_shape != shape)
            or (recorded_shape is not None and recorded_shape != shape)
            or not _value_has_shape(model_value, shape)
            or not _value_has_shape(excel_value, shape)
        )
        if shape_mismatch:
            matched = False
            mismatches.append({"kind": "target_shape", "target": name,
                               "declared": shape, "model": model_value, "excel": excel_value,
                               "oracle_shape": recorded_shape})
        else:
            if shape:
                excel_value = _with_native_errors(excel_value, native_errors)
            elif isinstance(native.get("excel_error"), str) and native["excel_error"]:
                excel_value = {"excel_error": native["excel_error"]}
            matched = _matches(model_value, excel_value, abs_tol, rel_tol)
        results[name] = {"model": model_value, "excel": excel_value, "matched": matched}
        if not matched and not shape_mismatch:
            mismatches.append({"kind": "target_value", "target": name,
                               "model": model_value, "excel": excel_value})
    return results, mismatches, compared


def _preflight_oracle(oracle: Any, source_hash: str, stage4_hash: str,
                      input_sha256: str | None = None) -> dict[str, Any]:
    if not isinstance(oracle, dict) or oracle.get("schema_version") != "gp.excel_oracle.v1":
        raise ValueError("baseline must be a gp.excel_oracle.v1 JSON object from step5.oracle")
    if oracle.get("tool") != "step5.oracle" or oracle.get("status") != "pass" or oracle.get("engine") != "Microsoft Excel":
        raise ValueError("baseline must be a successful Step 5 Microsoft Excel full-rebuild result")
    if type(oracle.get("calculation_state")) is not int or oracle["calculation_state"] != 0:
        raise ValueError("native Excel calculation must be complete before its oracle can be reconciled")
    if oracle.get("source_sha256") != source_hash or oracle.get("source_copy_sha256") != source_hash:
        raise ValueError("oracle source and private-copy hashes must match the approved workbook")
    if oracle.get("stage4_artifact_sha256") != stage4_hash:
        raise ValueError("oracle was captured for a different approved Step 4 artifact")
    if not has_native_macro_policy(oracle):
        raise ValueError("oracle must confirm the required macro policy")
    if input_sha256 is not None:
        if (oracle.get("input_sha256") != input_sha256 or oracle.get("scenario_id") != input_sha256
                or not isinstance(oracle.get("input_overrides"), list) or not oracle["input_overrides"]
                or not isinstance(oracle.get("applied_inputs"), dict)):
            raise ValueError("varied oracle is not bound to the exact input and readback ledger")
        return oracle
    if oracle.get("input_overrides") != []:
        raise ValueError("saved-scenario oracle must use no input overrides")
    return oracle


@lru_cache(maxsize=131072)
def _address_key(address: str) -> str:
    reference = _parse_reference(address, "")
    if (reference is None or not reference.single or not reference.sheet):
        raise ValueError(f"formula address must be a qualified single cell: {address}")
    return f"{reference.sheet.casefold()}!{get_column_letter(reference.min_col)}{reference.min_row}"


def _varied_input_values(records: list[dict[str, Any]]) -> dict[str, Any]:
    values = {_address_key(item["qualified_address"]): item["value"] for item in records}
    if not values or len(values) != len(records):
        raise ValueError("varied input coordinates are empty or duplicated")
    return values


def _require_approved_raw_inputs(case: dict[str, Any], raw: Any) -> None:
    approved = _varied_input_values(read_json(Path(case["raw_request"]["path"]))["input_overrides"])
    if _canonical_hash(raw) != _canonical_hash(approved):
        raise ValueError("standalone raw inputs differ from the approved exact request")


def _compare_varied_primary_inputs(oracle: dict[str, Any], raw: Any) -> list[dict[str, Any]]:
    requested = _varied_input_values(oracle["input_overrides"])
    applied = oracle["applied_inputs"]
    applied_records = {_address_key(address): record for address, record in applied.items()
                       if isinstance(record, dict) and "value" in record}
    if (not isinstance(raw, dict) or set(raw) != set(requested)
            or set(raw) != set(applied_records) or len(applied_records) != len(applied)):
        raise ValueError("varied oracle input coordinates differ from the standalone request")
    return [{"address": address, "model_source": value, "excel": applied_records[address]["value"]}
            for address, value in raw.items()
            if (not _matches(value, requested[address], 0, 0)
                or not _matches(value, applied_records[address]["value"], 0, 0)
                or applied_records[address].get("excel_error")
                or applied_records[address].get("has_formula") is True
                or (applied_records[address].get("has_formula") is not False
                    and str(applied_records[address].get("formula", "")).startswith("=")))]


def _saved_primary_inputs(bundle: Path, manifest: dict[str, Any], report: dict[str, Any]) -> dict[str, Any] | None:
    layout_path = bundle / "input_layout.json"
    layout = read_json(layout_path) if layout_path.is_file() else {}
    if "scenario_guard" not in layout and "scenario_guard_sha256" not in manifest:
        return None
    guard = layout.get("scenario_guard")
    values = guard.get("source_values") if isinstance(guard, dict) else None
    if (not isinstance(values, dict) or guard.get("scenario_ids") != report.get("scenario_ids")
            or _canonical_hash(values) != manifest.get("scenario_guard_sha256")
            or len(values) != manifest.get("scenario_guard_coordinate_count")):
        raise ValueError("approved model's saved scenario guard is missing or inconsistent")
    primary = {_address_key(address): value for address, value in values.items()}
    if len(primary) != len(values):
        raise ValueError("approved saved scenario guard repeats a primary input coordinate")
    return primary


def _compare_saved_primary_inputs(oracle: dict[str, Any], expected: dict[str, Any], *,
                                  legacy: bool) -> list[dict[str, Any]]:
    native = oracle.get("primary_inputs", {})
    if not isinstance(native, dict):
        raise ValueError("oracle primary inputs must be a coordinate-to-record object")
    records: dict[str, Any] = {}
    for address, record in native.items():
        key = f"main!{address.upper()}" if address.upper() in _LEGACY_GP_PRIMARY else _address_key(address)
        if key in records:
            raise ValueError(f"native oracle repeats a primary input coordinate: {address}")
        records[key] = record
    mismatches = []
    for address, value in expected.items():
        record = records.get(address)
        if not isinstance(record, dict) or "value" not in record:
            mismatches.append({"address": address, "model_source": value, "excel": None,
                               "reason": "missing native value"})
            continue
        formula = record.get("formula")
        looks_like_formula = isinstance(formula, str) and formula.startswith("=")
        if "has_formula" in record:
            literal = record["has_formula"] is False and (not looks_like_formula or formula == record["value"])
        else:
            literal = (legacy or "formula" in record) and not looks_like_formula
        native_value = _with_native_errors(record["value"], record.get("excel_error"))
        if isinstance(native_value, dict) and "excel_error" in native_value:
            mismatches.append({"address": address, "model_source": value, "excel": native_value,
                               "reason": "native input contains an Excel error"})
            continue
        if (literal and isinstance(value, dict) and "excel_datetime" in value
                and type(native_value) in (int, float) and math.isfinite(native_value)):
            date_1904 = oracle.get("engine_settings", {}).get("date_1904")
            if type(date_1904) is bool:
                actual_date = from_excel(native_value, MAC_EPOCH if date_1904 else WINDOWS_EPOCH)
                if value.get("date_only") and hasattr(actual_date, "date"):
                    actual_date = actual_date.date()
                if hasattr(actual_date, "isoformat"):
                    native_value = {"excel_datetime": actual_date.isoformat(), "date_only": value.get("date_only")}
        matches = (native_value == value if isinstance(value, dict) and "excel_datetime" in value
                   else _matches(native_value, value, 0, 0))
        if not literal or not matches:
            mismatches.append({"address": address, "model_source": value, "excel": native_value,
                               "reason": "native input is not a verified literal" if not literal else "value differs",
                               **({"excel_formula": formula} if not literal and looks_like_formula else {})})
    return mismatches


def _oracle_range_cells(oracle: dict[str, Any]) -> tuple[dict[str, dict[str, Any]], list[str]]:
    ranges = oracle.get("ranges")
    if not isinstance(ranges, dict) or not ranges:
        raise ValueError("native oracle must include the requested formula ranges")
    cells: dict[str, dict[str, Any]] = {}
    selectors: list[str] = []
    for selector, record in ranges.items():
        if not isinstance(record, dict):
            raise ValueError(f"native oracle range record is invalid: {selector}")
        qualified = record.get("qualified_address", selector)
        bounds = _parse_reference(qualified, "")
        if bounds is None or not bounds.sheet:
            raise ValueError(f"native oracle range is not a qualified finite address: {qualified}")
        values, formulas = record.get("values"), record.get("formulas")
        row_count, column_count = bounds.max_row - bounds.min_row + 1, bounds.max_col - bounds.min_col + 1
        if (not isinstance(values, list) or len(values) != row_count
                or not isinstance(formulas, list) or len(formulas) != row_count
                or any(not isinstance(row, list) or len(row) != column_count for row in values)
                or any(not isinstance(row, list) or len(row) != column_count for row in formulas)):
            raise ValueError(f"native oracle values/formulas do not match range shape: {qualified}")
        errors = record.get("excel_errors")
        if errors is not None and (not isinstance(errors, list) or len(errors) != row_count
                                   or any(not isinstance(row, list) or len(row) != column_count for row in errors)):
            raise ValueError(f"native oracle error matrix does not match range shape: {qualified}")
        selectors.append(qualified)
        for row_offset, row_values in enumerate(values):
            for column_offset, value in enumerate(row_values):
                row = bounds.min_row + row_offset
                column = bounds.min_col + column_offset
                address = f"{bounds.sheet}!{get_column_letter(column)}{row}"
                key = _address_key(address)
                error = errors[row_offset][column_offset] if errors is not None else None
                if error:
                    value = {"excel_error": str(error)}
                record_value = {"address": address, "value": value,
                                "formula": formulas[row_offset][column_offset], "range": qualified}
                previous = cells.get(key)
                if previous is not None:
                    if previous["value"] != value or previous["formula"] != record_value["formula"]:
                        raise ValueError(f"overlapping native oracle ranges disagree at {address}")
                    continue
                cells[key] = record_value
    return cells, sorted(selectors)


def _active_formula_range_coverage(oracle: dict[str, Any], compared_addresses: list[str]) -> list[dict[str, Any]]:
    """Describe captured ranges against the exact active-formula addresses compared."""
    raw_ranges = oracle.get("ranges")
    if not isinstance(raw_ranges, dict):
        return []
    parsed_addresses = []
    for address in compared_addresses:
        reference = _parse_reference(address, "")
        if reference is not None and reference.sheet:
            parsed_addresses.append((address, reference))
    coverage = []
    for selector, record in sorted(raw_ranges.items()):
        if not isinstance(record, dict):
            continue
        qualified = record.get("qualified_address", selector)
        bounds = _parse_reference(qualified, "")
        if bounds is None or not bounds.sheet:
            continue
        matched = sorted(
            address for address, reference in parsed_addresses
            if reference.sheet.casefold() == bounds.sheet.casefold()
            and bounds.min_row <= reference.min_row <= bounds.max_row
            and bounds.min_col <= reference.min_col <= bounds.max_col
        )
        coverage.append({
            "selector": qualified,
            "status": ("contains_compared_active_formula_addresses" if matched
                       else "captured_only_for_active_formula_comparison"),
            "compared_active_formula_address_count": len(matched),
            "compared_active_formula_address_examples": matched[:5],
        })
    return coverage


def _read_active_trace(report: dict[str, Any], trace_ref: dict[str, Any]) -> dict[str, Any]:
    trace_path_value = trace_ref.get("path") if isinstance(trace_ref, dict) else None
    if not isinstance(trace_path_value, str):
        return {}
    trace_path = Path(trace_path_value).expanduser().resolve()
    if not trace_path.is_file() or hash_file(trace_path) != trace_ref.get("sha256"):
        raise ValueError("approved Step 4 active trace is missing or changed")
    trace = read_json(trace_path)
    if (not isinstance(trace, dict) or trace.get("source_sha256") != report.get("source_sha256")
            or not isinstance(trace.get("cells"), list)):
        raise ValueError("approved Step 4 active trace has the wrong source or cell list")
    return trace


def _reconciliation_targets(report: dict[str, Any], design: dict[str, Any]) -> tuple[set[str], dict[str, Any]]:
    names = report.get("target_names")
    if not isinstance(names, list) or not names or any(not isinstance(name, str) or not name for name in names):
        raise ValueError("Stage 4 must report a non-empty list of target names")
    reported = set(names)
    if "targets" not in design:
        return reported, {}
    specs = {item["selector"]: item for item in design["targets"]
             if isinstance(item, dict) and isinstance(item.get("selector"), str)}
    expected = set(specs)
    # Validation-plan names are calculated outputs only when the active trace resolves them.
    plan_names = {name for item in design.get("validation_plan", []) if isinstance(item, dict)
                  for name in item.get("compare", []) if isinstance(name, str) and "!" not in name and ":" not in name}
    if plan_names - expected:
        trace = _read_active_trace(report, report.get("active_trace", {}))
        trace_names = {item["name"].casefold() for item in trace.get("names", [])
                       if isinstance(item, dict) and isinstance(item.get("name"), str)}
        expected.update(name for name in plan_names if name.casefold() in trace_names)
    if expected != reported:
        raise ValueError("Stage 4 target names differ from the bound Stage 3 design "
                         f"(missing: {sorted(expected - reported)}, unexpected: {sorted(reported - expected)})")
    return expected, specs


def _active_formula_details(report: dict[str, Any], manifest: dict[str, Any],
                            source_path: Path | None = None,
                            source_hash: str | None = None,
                            case_trace: dict[str, str] | None = None,
                            *, trace: dict[str, Any] | None = None) -> tuple[list[str], dict[str, str]]:
    if trace is None:
        trace = _read_active_trace(report, case_trace if case_trace is not None else report.get("active_trace", {}))
    formula_texts: dict[str, str] = {}
    if trace:
        formula_cells = [cell for cell in trace["cells"]
                         if isinstance(cell, dict)
                         and cell.get("role") in {"calculated_formula", "calculated_array_formula"}]
        addresses = [cell.get("address") for cell in formula_cells]
        for cell in formula_cells:
            address, formula = cell.get("address"), cell.get("formula")
            if not isinstance(address, str) or not isinstance(formula, str) or not formula.startswith("="):
                raise ValueError("approved active trace must include formula text for every active formula member")
            key = _address_key(address)
            if key in formula_texts:
                raise ValueError(f"approved active trace duplicates formula address: {address}")
            formula_texts[key] = formula
    else:
        addresses = manifest.get("active_formula_addresses")
        if not isinstance(addresses, list):
            addresses = manifest.get("active_addresses")
    if not isinstance(addresses, list) or not addresses or any(not isinstance(item, str) for item in addresses):
        raise ValueError("Step 4 does not provide the complete active formula-member address set")
    normalized = [_address_key(item) for item in addresses]
    if len(normalized) != len(set(normalized)):
        raise ValueError("Step 4 active formula-member address set contains duplicates")
    declared = manifest.get("active_formula_addresses")
    if case_trace is None and isinstance(declared, list) and set(_address_key(item) for item in declared) != set(normalized):
        raise ValueError("model manifest active formula addresses differ from the bound trace")
    if not formula_texts and source_path is not None:
        if not isinstance(source_hash, str) or not source_path.is_file() or hash_file(source_path) != source_hash:
            raise ValueError("legacy active formula source is missing or differs from the bound workbook")
        workbook = load_formula_workbook(source_path)
        try:
            sheet_names = {name.casefold(): name for name in workbook.sheetnames}
            for address in addresses:
                reference = _parse_reference(address, "")
                if reference is None or not reference.sheet or not reference.single:
                    raise ValueError(f"active formula address is not a qualified source cell: {address}")
                sheet_title = sheet_names.get(reference.sheet.casefold())
                if sheet_title is None:
                    raise ValueError(f"active formula source sheet is missing: {reference.sheet}")
                cell = workbook[sheet_title].cell(reference.min_row, reference.min_col)
                if cell.data_type != "f" or not isinstance(cell.value, str) or not cell.value.startswith("="):
                    raise ValueError(f"active formula source text is missing: {address}")
                formula_texts[_address_key(address)] = cell.value
        finally:
            workbook.close()
        if hash_file(source_path) != source_hash:
            raise ValueError("source workbook changed while reading active formula text")
    if formula_texts and set(formula_texts) != set(normalized):
        raise ValueError("bound active formula text set differs from the active address set")
    return addresses, formula_texts


def _exact_case_matrix(contract: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    domain = contract.get("support_domain", {})
    cases, variants = domain.get("cases"), contract.get("verified_cases")
    if (domain.get("status") != "exact_cases" or not isinstance(cases, list) or not cases
            or not isinstance(variants, list) or len(cases) != len(variants)):
        raise ValueError("Step 5 needs the exact-case matrix from approved Steps 3 and 4. "
                         "Return to Step 3 to define the inputs and variation cases, then regenerate "
                         "and approve Step 4.")
    return cases, variants


def _exact_case_contract(bundle: Path) -> dict[str, Any]:
    layout = bundle / "input_layout.json"
    data = read_json(layout) if layout.is_file() else {}
    contract = data.get("variable_contract")
    contract = contract if isinstance(contract, dict) else {}
    _exact_case_matrix(contract)
    if not isinstance(data.get("branch_catalog"), dict):
        raise ValueError("Return to Step 3 and regenerate Step 4 with conditional coverage before new acceptance")
    return contract


def _current_exact_case(contract: dict[str, Any], validation: dict[str, Any],
                        source_sha: str) -> tuple[str, dict[str, Any], dict[str, Any], dict[str, Any]]:
    """Resolve a variable execution to its one approved, source-bound case trace."""
    cases, verified = _exact_case_matrix(contract)
    matching = [index for index, item in enumerate(verified)
                if item.get("input_sha256") == validation.get("input_sha256")
                and item.get("dependency_sha256") == validation.get("dependency_sha256")]
    if len(matching) != 1:
        raise ValueError("variable input has no unique approved exact case")
    index = matching[0]
    case, variant = cases[index], verified[index]
    if (not isinstance(case, dict) or not isinstance(variant, dict)
            or validation.get("request_sha256") != case.get("public_request", {}).get("sha256")):
        raise ValueError("variable execution request belongs to another exact case")
    for name in ("trace", "raw_request", "public_request", "producer", "profile", "plan"):
        ref = case.get(name)
        if not isinstance(ref, dict) or not isinstance(ref.get("path"), str):
            raise ValueError(f"exact case is missing its {name} reference")
        path = Path(ref["path"]).resolve()
        if not path.is_file() or hash_file(path) != ref.get("sha256"):
            raise ValueError(f"exact case {name} changed or is missing")
    boundary_sha = contract.get("input_boundary", {}).get("artifact", {}).get("json_sha256")
    plan, _profile, _nested = verify_case_semantic_pair(case, source_sha, boundary_sha)
    trace = read_json(Path(case["trace"]["path"]))
    producer = read_json(Path(case["producer"]["path"]))
    if (trace.get("source_sha256") != source_sha
            or trace.get("case_id") != plan["case_identity"]["case_id"]
            or trace.get("request_sha256") != case["raw_request"]["sha256"]
            or trace.get("producer_sha256") != case["producer"]["sha256"]
            or trace.get("input_sha256") != variant.get("raw_input_sha256")
            or variant.get("trace_sha256") != case["trace"]["sha256"]
            or variant.get("producer_sha256") != case["producer"]["sha256"]
            or producer.get("source_sha256") != source_sha):
        raise ValueError("exact case trace, request, producer or variant identity differs")
    return trace["case_id"], case, variant, trace


def _case_formula_ranges(trace: dict[str, Any]) -> list[str]:
    """Capture the exact case's formula sheets as finite native readback ranges."""
    bounds: dict[str, list[int]] = {}
    for cell in trace.get("cells", []):
        if cell.get("role") not in {"calculated_formula", "calculated_array_formula"}:
            continue
        reference = _parse_reference(cell.get("address"), "")
        if reference is None or not reference.sheet or not reference.single:
            raise ValueError("exact-case trace contains an unqualified formula cell")
        extent = bounds.setdefault(reference.sheet, [reference.min_row, reference.min_col,
                                                       reference.max_row, reference.max_col])
        extent[0] = min(extent[0], reference.min_row)
        extent[1] = min(extent[1], reference.min_col)
        extent[2] = max(extent[2], reference.max_row)
        extent[3] = max(extent[3], reference.max_col)
    if not bounds:
        raise ValueError("exact-case trace has no formula cells to capture")
    return [f"{sheet}!{get_column_letter(first_col)}{first_row}:{get_column_letter(last_col)}{last_row}"
            for sheet, (first_row, first_col, last_row, last_col) in sorted(bounds.items())]


def _active_formula_addresses(report: dict[str, Any], manifest: dict[str, Any]) -> list[str]:
    addresses, _formula_texts = _active_formula_details(report, manifest)
    return addresses


def _compare_active_formula_members(
    addresses: list[str],
    native_cells: dict[str, dict[str, Any]],
    model_cells: dict[str, Any],
    expected_formulas: dict[str, str],
    abs_tol: float,
    rel_tol: float,
    *,
    reject_extra: bool = False,
) -> tuple[int, int, float | None, set[str], list[dict[str, Any]]]:
    compared = 0
    formula_identity_matches = 0
    max_abs_difference: float | None = None
    compared_addresses: set[str] = set()
    mismatches: list[dict[str, Any]] = []
    for address in addresses:
        key = _address_key(address)
        native = native_cells.get(key)
        expected_formula = expected_formulas.get(key)
        if native is None:
            mismatches.append({"kind": "active_formula_missing_from_oracle", "address": address,
                               "source_formula": expected_formula})
            continue
        if key not in model_cells:
            mismatches.append({"kind": "active_formula_missing_from_model", "address": address,
                               "source_formula": expected_formula})
            continue
        compared_addresses.add(key)
        compared += 1
        actual_formula = native.get("formula")
        expected_signature = _formula_signature(expected_formula)
        actual_signature = _formula_signature(actual_formula)
        if expected_signature is None or actual_signature is None or expected_signature != actual_signature:
            mismatches.append({"kind": "active_formula_identity", "address": address,
                               "source_formula": expected_formula, "excel_formula": actual_formula})
        else:
            formula_identity_matches += 1
        if not _matches(model_cells[key], native["value"], abs_tol, rel_tol):
            mismatches.append({"kind": "formula_value", "address": address,
                               "source_formula": expected_formula, "formula": native.get("formula"),
                               "model": model_cells[key],
                               "excel": native["value"]})
        model_value = model_cells[key]
        excel_value = native["value"]
        if (isinstance(model_value, (int, float)) and not isinstance(model_value, bool)
                and isinstance(excel_value, (int, float)) and not isinstance(excel_value, bool)
                and math.isfinite(float(model_value)) and math.isfinite(float(excel_value))):
            difference = abs(float(model_value) - float(excel_value))
            max_abs_difference = difference if max_abs_difference is None else max(max_abs_difference, difference)
    if reject_extra:
        approved = {_address_key(address) for address in addresses}
        mismatches.extend(
            {"kind": "extra_formula_value", "address": address}
            for address in sorted(model_cells.keys() - approved)
        )
    return compared, formula_identity_matches, max_abs_difference, compared_addresses, mismatches


def _active_dependency_graph(
    trace: dict[str, Any], cells: dict[str, dict[str, Any]],
) -> dict[str, set[str]]:
    """Resolve the active consumer-to-cell dependencies, including range and lookup reads."""
    edges = trace.get("edges")
    if not isinstance(edges, list) or trace.get("unresolved_frontier_count", 0):
        raise ValueError("current trace has no complete active dependency ledger")
    lookups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for item in trace.get("lookups", []):
        if isinstance(item, dict) and item.get("function") == "VLOOKUP":
            lookups[item["formula_cell"].casefold(), item["table_range"].casefold()].append(item)
    graph: dict[str, set[str]] = {address: set() for address in cells}
    spans: dict[tuple[str, int, int, int, int], set[str]] = {}

    def rectangle(sheet: str, first_row: int, last_row: int, first_col: int, last_col: int) -> set[str]:
        key = (sheet, first_row, last_row, first_col, last_col)
        if key not in spans:
            size = (last_row - first_row + 1) * (last_col - first_col + 1)
            if size > len(cells):
                raise ValueError("dependency range exceeds the active cell ledger")
            spans[key] = {f"{sheet}!{get_column_letter(col)}{row}"
                          for col in range(first_col, last_col + 1) for row in range(first_row, last_row + 1)}
        return spans[key]

    for edge in edges:
        owner = edge["consumer"]
        prerequisite = edge["prerequisite"]
        relationship = edge["relationship"]
        consumers = graph[_address_key(owner)]
        if relationship in {"cell_reference", "array_formula_anchor"}:
            consumers.add(_address_key(prerequisite))
            continue
        ref = _parse_reference(prerequisite, "")
        if ref is None or not ref.sheet:
            raise ValueError("dependency range is not a qualified source reference")
        sheet = ref.sheet.casefold()
        if relationship == "range_read":
            consumers.update(rectangle(sheet, ref.min_row, ref.max_row, ref.min_col, ref.max_col))
        elif relationship == "lookup_table":
            selections = lookups.get((owner.casefold(), prerequisite.casefold()))
            if not selections:
                raise ValueError("lookup dependency has no selection evidence")
            for lookup in selections:
                column = ref.min_col + lookup["return_column"] - 1
                row = lookup["matched_row"]
                if (not ref.min_col <= column <= ref.max_col
                        or (row is not None and not ref.min_row <= row <= ref.max_row)):
                    raise ValueError("lookup selection is outside its dependency range")
                # The first successful exact match makes later keys irrelevant to this result.
                last_key_row = row if row is not None and lookup.get("match_mode") == "exact" else ref.max_row
                consumers.update(rectangle(sheet, ref.min_row, last_key_row, ref.min_col, ref.min_col))
                if row is not None:
                    consumers.add(f"{sheet}!{get_column_letter(column)}{row}")
        else:
            raise ValueError("unsupported active dependency relationship")
    if any(addr not in cells for inputs in graph.values() for addr in inputs):
        raise ValueError("active dependency is missing from the cell ledger")
    return graph


def _first_divergence(
    mismatches: list[dict[str, Any]], trace: dict[str, Any], implementation: list[dict[str, Any]],
    model_cells: dict[str, Any], native_cells: dict[str, dict[str, Any]],
) -> dict[str, Any] | None:
    if not mismatches:
        return None
    by_address: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for difference in mismatches:
        address = difference.get("address")
        if isinstance(address, str):
            by_address[_address_key(address)].append(difference)

    def priority(key: str) -> tuple[int, str]:
        kind = by_address[key][0]["kind"]
        return (0 if kind == "primary_input" else 1 if kind.startswith("external_") else 2, key)

    cells = {_address_key(cell["address"]): cell for cell in trace.get("cells", [])
             if isinstance(cell, dict) and isinstance(cell.get("address"), str)}
    address = min(by_address, key=priority) if by_address else None
    reason = "No mismatch has a source cell coordinate."
    affected_paths: set[str] = set()
    if address is not None:
        try:
            graph = _active_dependency_graph(trace, cells)
            order = list(TopologicalSorter(graph).static_order())
        except (CycleError, KeyError, TypeError, ValueError):
            reason = "The active dependency order could not be established from the current trace."
        else:
            depths: dict[str, int] = {}
            for key in order:
                depths[key] = max((depths[dependency] + 1 for dependency in graph[key]), default=0)
            traced_candidates = by_address.keys() & depths.keys()
            if traced_candidates:
                paths_by_address: dict[str, set[str]] = defaultdict(set)
                for evidence in implementation:
                    path_id, cell_address = evidence.get("path_id"), evidence.get("address")
                    formula = evidence.get("source_formula")
                    if isinstance(path_id, str) and isinstance(cell_address, str) and isinstance(formula, str):
                        key = _address_key(cell_address)
                        if key in graph and cells[key].get("formula") == formula:
                            paths_by_address[key].add(path_id)
                # Prefer cells with evidence that connects them to a result or a downstream mismatch.
                preferred = set(paths_by_address)
                for key in reversed(order):
                    if key in preferred or key in traced_candidates:
                        preferred.update(graph[key])
                address = min(traced_candidates, key=lambda key: (key not in preferred, depths[key], priority(key)))
                reached = {address}
                for key in order:
                    if graph[key] & reached:
                        reached.add(key)
                affected_paths = {path for key in reached for path in paths_by_address.get(key, ())}
                reason = ""
            else:
                reason = "No mismatched source cell is in the current active dependency trace."

    if address is None:
        return {"status": "unresolved", "reason": reason, "mismatch": mismatches[0]}
    records = by_address[address]
    source = cells.get(address, {})
    native = native_cells.get(address, {})
    model = next((item[field] for item in records for field in ("model", "model_source") if field in item),
                 model_cells.get(address))
    excel = next((item["excel"] for item in records if "excel" in item), native.get("value"))
    difference = records[0]
    excel_formula = difference.get("excel_formula")
    if difference["kind"] != "primary_input":
        excel_formula = difference.get("excel_formula", native.get("formula"))
    if not isinstance(excel_formula, str) or not excel_formula.startswith("="):
        excel_formula = None
    if not reason and (all(item["kind"].endswith(("_missing_from_oracle", "_missing_from_model"))
                           or item.get("reason") == "missing native value" for item in records)):
        reason = "The first affected cell has incomplete comparison evidence."
    return {
        "status": "unresolved" if reason else "located",
        "reason": reason or None,
        "address": source.get("address", records[0]["address"]),
        "model": model,
        "excel": excel,
        "source_formula": source.get("formula") or records[0].get("source_formula", records[0].get("captured_formula")),
        "excel_formula": excel_formula,
        "mismatches": records,
        "affected_path_ids": sorted(affected_paths),
    }


_LiteralAxisCache = dict[tuple[Path, str, CellRange, bytes], list[Any]]


def _read_literal_source_axis(source_path: Path, expected_source_sha256: Any,
                              axis_ref: CellRange, expected_values: list[Any], *,
                              cache: _LiteralAxisCache | None = None,
                              ) -> tuple[list[Any], list[dict[str, Any]]]:
    """Verify the captured age axis is a literal source range, without using cached formula values."""
    mismatches: list[dict[str, Any]] = []
    if not source_path.is_file():
        return [], [{"kind": "external_age_axis_source_missing", "path": str(source_path)}]
    # Verify the source bytes again after every pause between case receipts.
    source_before = conversion._file_digest(source_path)
    if source_before != hash_file(source_path):
        raise ValueError("Source changed during literal-axis verification")
    if source_before != expected_source_sha256:
        return [], [{"kind": "external_age_axis_source_binding",
                     "expected": expected_source_sha256, "actual": source_before}]
    if cache is not None:
        cache_key = (source_path.resolve(), source_before, axis_ref, conversion.json_bytes(expected_values))
        if cache_key in cache:
            return cache[cache_key], []
    try:
        # This workbook is inspected only; VBA parts are neither executed nor saved.
        workbook = load_workbook(source_path, data_only=False, read_only=False)
    except Exception as exc:
        return [], [{"kind": "external_age_axis_source_unreadable", "error": str(exc)}]
    source_values: list[Any] = []
    try:
        sheet_title = next((name for name in workbook.sheetnames
                            if name.casefold() == axis_ref.sheet.casefold()), None)
        if sheet_title is None:
            mismatches.append({"kind": "external_age_axis_source_sheet_missing", "sheet": axis_ref.sheet})
        else:
            worksheet = workbook[sheet_title]
            rows = worksheet.iter_rows(min_row=axis_ref.min_row, max_row=axis_ref.max_row,
                                       min_col=axis_ref.min_col, max_col=axis_ref.max_col)
            for offset, row in enumerate(rows):
                cell = row[0]
                address = f"{sheet_title}!{get_column_letter(axis_ref.min_col)}{axis_ref.min_row + offset}"
                source_values.append(cell.value)
                if cell.data_type == "f":
                    mismatches.append({"kind": "external_age_axis_source_formula", "address": address,
                                       "formula": cell.value})
                elif offset >= len(expected_values) or not _matches(cell.value, expected_values[offset], 0, 0):
                    mismatches.append({"kind": "external_age_axis_source_value", "address": address,
                                       "source": cell.value,
                                       "captured": expected_values[offset] if offset < len(expected_values) else None})
            if len(source_values) != len(expected_values):
                mismatches.append({"kind": "external_age_axis_source_coverage",
                                   "expected": len(expected_values), "actual": len(source_values)})
    finally:
        workbook.close()
    source_after = conversion._file_digest(source_path)
    if source_after != expected_source_sha256:
        mismatches.append({"kind": "external_age_axis_source_binding",
                           "expected": expected_source_sha256, "actual": source_after})
    if cache is not None and not mismatches:
        cache[cache_key] = source_values
    return source_values, mismatches


def _compare_external_boundary(manifest: dict[str, Any], bundle: Path,
                               model_result: dict[str, Any], native_cells: dict[str, dict[str, Any]],
                               abs_tol: float, rel_tol: float,
                               source_path: Path, variable_mode: bool = False, *,
                               rate_readback: dict[str, dict[str, Any]] | None = None,
                               literal_axis_cache: _LiteralAxisCache | None = None,
                               ) -> tuple[dict[str, int], list[dict[str, Any]]]:
    """Compare external rate values, source formula cuts and the age axis."""
    layout_path = bundle / "input_layout.json"
    if not layout_path.is_file():
        return ({"external_input_coordinates": 0, "external_age_axis_keys": 0,
                 "external_formula_cut_members": 0},
                [{"kind": "external_boundary_missing", "reason": "input layout file is missing"}])
    layout = read_json(layout_path)
    expected_ids = {item.get("variable_id") for item in layout.get("external_bindings", [])
                    if isinstance(item, dict) and isinstance(item.get("variable_id"), str)}
    expected_addresses = manifest.get("external_input_addresses", [])
    metrics = {"external_input_coordinates": 0, "external_age_axis_keys": 0,
               "external_formula_cut_members": 0}
    if not expected_ids:
        if expected_addresses or manifest.get("external_input_ranges"):
            return metrics, [{"kind": "external_boundary_manifest", "reason": "manifest declares coordinates without external bindings"}]
        return metrics, []

    payload_path = bundle / "external_values.json"
    if not payload_path.is_file():
        return metrics, [{"kind": "external_boundary_missing", "reason": "external value or layout file is missing"}]
    external_payload = read_json(payload_path)
    values = external_payload.get("values")
    model_values = model_result.get("external_inputs")
    mismatches: list[dict[str, Any]] = []
    if (external_payload.get("schema_version") != "step4.external_values.v1"
            or external_payload.get("source_sha256") != manifest.get("source_sha256")
            or external_payload.get("capture_artifact_sha256") != manifest.get("external_capture_artifact_sha256")
            or external_payload.get("capture_artifact_sha256") != layout.get("external_capture", {}).get("artifact_sha256")
            or external_payload.get("capture_sha256") != manifest.get("external_capture_sha256")
            or external_payload.get("values_sha256") != manifest.get("external_values_sha256")
            or not isinstance(values, dict)
            or not isinstance(model_values, dict)
            or set(values) != expected_ids
            or set(model_values) != expected_ids):
        mismatches.append({"kind": "external_boundary_binding",
                           "reason": "external values, model result, and manifest bindings do not agree"})
        return metrics, mismatches

    boundaries = external_payload.get("boundaries")
    if (not isinstance(boundaries, list)
            or {item.get("boundary_variable_id") for item in boundaries if isinstance(item, dict)} != expected_ids
            or external_payload.get("formula_cut_formula_set_sha256")
            != manifest.get("external_formula_cut_formula_set_sha256")):
        mismatches.append({"kind": "external_boundary_binding",
                           "reason": "captured boundaries or formula-set hash differ from the generated manifest"})
        return metrics, mismatches

    cut_records = external_payload.get("formula_cut_members")
    cut_by_address = {_address_key(item.get("address")): item for item in cut_records
                      if isinstance(item, dict) and isinstance(item.get("address"), str)} \
        if isinstance(cut_records, list) else {}
    expected_cut_count = manifest.get("external_formula_cut_member_count")
    if (not isinstance(cut_records, list) or len(cut_by_address) != len(cut_records)
            or len(cut_records) != expected_cut_count):
        mismatches.append({"kind": "external_formula_cut_ledger",
                           "expected": expected_cut_count,
                           "actual": len(cut_records) if isinstance(cut_records, list) else None})

    actual_addresses: set[str] = set()
    for boundary in boundaries:
        if not isinstance(boundary, dict):
            mismatches.append({"kind": "external_boundary_record", "reason": "boundary record is malformed"})
            continue
        variable_id, extent, shape = (boundary.get("boundary_variable_id"), boundary.get("source_range"),
                                      boundary.get("shape"))
        if (variable_id not in expected_ids or not isinstance(extent, str)
                or not isinstance(shape, list) or len(shape) != 1
                or not isinstance(shape[0], int) or shape[0] < 1):
            mismatches.append({"kind": "external_boundary_record", "variable_id": variable_id})
            continue
        try:
            parsed = _parse_reference(extent, "")
        except (TypeError, ValueError):
            parsed = None
        if (parsed is None or not parsed.sheet or parsed.min_col != parsed.max_col
                or parsed.max_row - parsed.min_row + 1 != shape[0]):
            mismatches.append({"kind": "external_boundary_shape", "variable_id": variable_id,
                               "source_range": extent, "shape": shape})
            continue
        captured_vector, result_vector = values.get(variable_id), model_values.get(variable_id)
        if (not isinstance(captured_vector, list) or len(captured_vector) != shape[0]
                or not isinstance(result_vector, list) or len(result_vector) != shape[0]):
            mismatches.append({"kind": "external_boundary_shape", "variable_id": variable_id,
                               "expected_length": shape[0]})
            continue
        for index, row in enumerate(range(parsed.min_row, parsed.max_row + 1)):
            address = f"{parsed.sheet}!{get_column_letter(parsed.min_col)}{row}"
            key = _address_key(address)
            actual_addresses.add(key)
            native = native_cells.get(key)
            if native is None:
                mismatches.append({"kind": "external_input_missing_from_oracle", "address": address})
                continue
            cut = cut_by_address.get(key)
            formula = (rate_readback[key]["original_formula"] if rate_readback is not None
                       else native.get("formula"))
            expected_formula = cut.get("formula") if isinstance(cut, dict) else None
            expected_formula_sha = (hashlib.sha256(expected_formula.encode("utf-8")).hexdigest()
                                    if isinstance(expected_formula, str) else None)
            same_formula = (formula == expected_formula if rate_readback is None else
                            _formula_signature(formula) == _formula_signature(expected_formula))
            if (not isinstance(expected_formula, str) or not same_formula
                    or cut.get("boundary_variable_id") != variable_id
                    or cut.get("formula_sha256") != expected_formula_sha):
                mismatches.append({"kind": "external_formula_cut_changed", "address": address,
                                   "captured_formula": expected_formula, "excel_formula": formula,
                                   "model": result_vector[index], "excel": native.get("value")})
                continue
            metrics["external_formula_cut_members"] += 1
            metrics["external_input_coordinates"] += 1
            captured, generated, excel_value = captured_vector[index], result_vector[index], native.get("value")
            expected_rate = generated if variable_mode else captured
            if rate_readback is not None and (str(native.get("formula")).startswith("=")
                                              or not _matches(expected_rate, excel_value, 0, 0)):
                mismatches.append({"kind": "external_rate_readback", "address": address,
                                   "model": expected_rate, "excel": excel_value,
                                   "excel_formula": native.get("formula")})
            if not variable_mode and not _matches(generated, captured, 0, 0):
                mismatches.append({"kind": "external_input_bundle_value", "variable_id": variable_id,
                                   "index": index, "address": address,
                                   "model": generated, "captured": captured})
            if not _matches(generated, excel_value, abs_tol, rel_tol):
                mismatches.append({"kind": "external_input_value", "variable_id": variable_id,
                                   "index": index, "address": address,
                                   "model": generated, "excel": excel_value})

    declared_addresses = {_address_key(address) for address in expected_addresses if isinstance(address, str)}
    if actual_addresses != declared_addresses:
        mismatches.append({"kind": "external_input_address_coverage",
                           "missing": sorted(actual_addresses - declared_addresses)[:10],
                           "extra": sorted(declared_addresses - actual_addresses)[:10]})

    age_axis = external_payload.get("age_axis")
    layout_age = layout.get("external_capture", {}).get("age_axis")
    manifest_age = manifest.get("external_age_axis")
    age_values = age_axis.get("values") if isinstance(age_axis, dict) else None
    model_axis = model_result.get("external_age_axis")
    if (not isinstance(age_axis, dict) or not isinstance(layout_age, dict)
            or age_axis.get("source_range") != layout_age.get("source_range")
            or not isinstance(manifest_age, dict)
            or age_axis.get("source_range") != manifest_age.get("source_range")
            or age_axis.get("value_sha256") != manifest.get("external_age_axis_sha256")
            or age_axis.get("value_sha256") != manifest_age.get("values_sha256")
            or not isinstance(layout_age.get("metadata_group"), str)
            or layout_age.get("metadata_group") != manifest_age.get("metadata_group")
            or not isinstance(age_values, list) or not isinstance(model_axis, list)
            or model_axis != age_values):
        mismatches.append({"kind": "external_age_axis_binding",
                           "reason": "captured, generated, and manifest age-key metadata do not agree"})
    else:
        try:
            axis_ref = _parse_reference(age_axis["source_range"], "")
        except (TypeError, ValueError):
            axis_ref = None
        if (axis_ref is None or not axis_ref.sheet or axis_ref.min_col != axis_ref.max_col
                or axis_ref.max_row - axis_ref.min_row + 1 != len(age_values)):
            mismatches.append({"kind": "external_age_axis_shape", "source_range": age_axis.get("source_range")})
        else:
            metadata_file = bundle / "adapter_metadata.json"
            metadata = read_json(metadata_file) if metadata_file.is_file() else {}
            metadata_group = layout_age.get("metadata_group")
            metadata_record = metadata.get("groups", {}).get(metadata_group, {})
            if (metadata_record.get("values") != age_values
                    or [_address_key(address) for address in metadata_record.get("addresses", [])]
                    != [_address_key(f"{axis_ref.sheet}!{get_column_letter(axis_ref.min_col)}{row}")
                        for row in range(axis_ref.min_row, axis_ref.max_row + 1)]):
                mismatches.append({"kind": "external_age_axis_bundle_value",
                                   "reason": "captured age keys differ from bundled source metadata"})
            source_values, source_errors = _read_literal_source_axis(
                source_path, manifest.get("source_sha256"), axis_ref, age_values, cache=literal_axis_cache)
            mismatches.extend(source_errors)
            for index, row in enumerate(range(axis_ref.min_row, axis_ref.max_row + 1)):
                address = f"{axis_ref.sheet}!{get_column_letter(axis_ref.min_col)}{row}"
                native = native_cells.get(_address_key(address))
                if native is None:
                    mismatches.append({"kind": "external_age_axis_missing_from_oracle", "address": address})
                elif ((isinstance(native.get("formula"), str) and native["formula"].startswith("="))
                      or not _matches(age_values[index], native.get("value"), 0, 0)):
                    mismatches.append({"kind": "external_age_axis_value", "address": address,
                                       "model": age_values[index], "excel": native.get("value")})
                elif index >= len(source_values) or not _matches(source_values[index], age_values[index], 0, 0):
                    mismatches.append({"kind": "external_age_axis_source_value", "address": address,
                                       "source": source_values[index] if index < len(source_values) else None,
                                       "captured": age_values[index]})
                else:
                    metrics["external_age_axis_keys"] += 1
    expected_coordinates = manifest.get("external_input_count", 0)
    expected_age_keys = len(age_values) if isinstance(age_values, list) else 0
    if metrics["external_input_coordinates"] != expected_coordinates:
        mismatches.append({"kind": "external_input_coordinate_coverage",
                           "expected": expected_coordinates,
                           "actual": metrics["external_input_coordinates"]})
    if metrics["external_formula_cut_members"] != expected_cut_count:
        mismatches.append({"kind": "external_formula_cut_coverage",
                           "expected": expected_cut_count,
                           "actual": metrics["external_formula_cut_members"]})
    if metrics["external_age_axis_keys"] != expected_age_keys:
        mismatches.append({"kind": "external_age_axis_coverage",
                           "expected": expected_age_keys,
                           "actual": metrics["external_age_axis_keys"]})
    return metrics, mismatches


def _execution_path_run(validation_path, validation, model, manifest):
    if manifest.get("execution_path_evidence") != 1 or manifest.get("hybrid"):
        return model
    path = validation_path.parent / "execution_paths.json"
    if not path.is_file() or hash_file(path) != validation.get("execution_paths_sha256"):
        raise ValueError("isolated execution path evidence is missing or changed")
    return model | {"execution_paths": read_json(path)}


def _formal_path_gap(manifest, comparison):
    if manifest.get("execution_path_evidence") != 1 or manifest.get("hybrid"):
        return None
    if isinstance(comparison, dict) and comparison.get("status") == "verified":
        return None
    reason = comparison.get("reason") if isinstance(comparison, dict) else None
    return "Independent execution paths are required for current formal acceptance: " + (
        reason or "execution path evidence is missing or not verified"
    )


def _require_formal_paths(manifest, records):
    for record in records:
        if gap := _formal_path_gap(manifest, record.get("execution_paths")):
            case = record.get("case_id", record.get("case"))
            raise ValueError(f"{case}: {gap}" if case else gap)


def _execution_path_comparison(manifest, trace, model, _active_addresses, *, include_gaps=False):
    if manifest.get("hybrid"):
        execution = model.get("hybrid", {})
        contribution = execution.get("direct_targets", 0) + execution.get("downstream_targets", 0)
        if execution.get("mode") == "require-device" and (
            not contribution or not execution.get("kernel_count")
        ):
            return {"status": "failed"}, [{"kind": "missing_device_contribution"}]
        if execution.get("mode") == "auto" and not contribution:
            return {
                "status": "fallback",
                "reason": "no CUDA result contributed to a model target",
            }, []
        return {"status": "research_only", "reason": "hybrid has separate research evidence"}, []
    if manifest.get("execution_path_evidence") != 1:
        return {
            "status": "unverified",
            "reason": "historical package has no execution path evidence",
        }, []
    if trace.get("execution_path_source") != "independent-v4":
        return {
            "status": "unverified",
            "reason": "source trace predates independent execution path evidence",
        }, []

    def normalize(observations):
        if not isinstance(observations, dict):
            raise ValueError("execution paths must be a source-addressed object")
        normalized = {}
        for address, events in observations.items():
            key = _address_key(address)
            if key in normalized or not isinstance(events, list) or not events:
                raise ValueError(f"invalid execution paths at {address}")
            normalized[key] = events
        return normalized

    def split_reads(paths):
        choices, reads, opaque = {}, {}, set()
        for address, events in paths.items():
            members = Counter()
            for event in events:
                op = event[0]
                if op == "SOURCE_READS":
                    reads[address, op, 0, "", 0, 0] = Counter(set(event[1]))
                elif op in {"VLOOKUP_READ", "INDEX_READ", "OFFSET_READ"}:
                    reads[address, op, members[op.removesuffix("_READ")], "", 0, 0] = Counter(
                        event[1]
                    )
                else:
                    members[op] += 1
                    if op in {"IF", "IFERROR", "IFNA"} and len(event) == 3:
                        witness = event[2]
                        opaque.update(
                            (address, op, int(arm)) for arm in witness.get("unverified_arms", ())
                        )
                        # A scalar can be read again or reused after materialization.
                        # Check the contributing addresses here and the array positions below.
                        reads[address, f"{op}_TEST_READ", members[op], "", 0, 0] = Counter(
                            set(witness["predicate"])
                        )
                        for arm, coordinates in witness["arms"].items():
                            reads[address, f"{op}_ARM_READ", members[op], arm, 0, 0] = Counter(
                                set(coordinates)
                            )
                        for row, column, coordinates in witness.get("elements", ()):
                            reads[address, f"{op}_ELEMENT_READ", members[op], "", row, column] = (
                                Counter(set(coordinates))
                            )
                        event = event[:2]
                    choices.setdefault(address, []).append(event)
        return choices, reads, opaque

    expected, source_reads, source_opaque = split_reads(normalize(trace["execution_paths"]))
    actual, model_reads, model_opaque = split_reads(normalize(model.get("execution_paths")))
    counts = {
        "observations": sum(map(len, actual.values())),
        "observed_cells": len(actual),
        "required_observations": sum(map(len, expected.values())),
    }
    unobserved = [
        {
            "address": address,
            "operation": operation,
            "arm": arm,
            "reason": "array arm produced values without observable source coordinates per element",
        }
        for address, operation, arm in sorted(source_opaque | model_opaque)
    ]
    mismatches = []
    for address in sorted(expected.keys() | actual.keys()):
        source, generated = expected.get(address, []), actual.get(address, [])
        # Optimized range reads can produce values without returning a worksheet reference.
        # Keep a missing coordinate unverified and still compare the other choices.
        for operation in ("OFFSET", "INDIRECT"):
            if any(event[0] == operation for event in source) and not any(
                event[0] == operation for event in generated
            ):
                unobserved.append({"address": address, "operation": operation})
                source = [event for event in source if event[0] != operation]
        for member in range(1, 1 + sum(event[0] == "OFFSET" for event in source)):
            key = (address, "OFFSET_READ", member, "", 0, 0)
            if key not in source_reads or key not in model_reads:
                unobserved.append(
                    {
                        "address": address,
                        "operation": "OFFSET_READ",
                        "reason": "no reference read observation",
                    }
                )
        comparable = []
        for event in source:
            if isinstance(event[1], dict) and event[1].get("event") is False:
                unobserved.append(
                    {"address": address, "operation": event[0], "reason": event[1]["unverified"]}
                )
            else:
                comparable.append(event)
        source = comparable
        for position, (expected_event, actual_event) in enumerate(zip(source, generated)):
            if expected_event[0] != actual_event[0]:
                continue
            if isinstance(expected_event[1], dict) and (
                reason := expected_event[1].get("unverified")
            ):
                unobserved.append(
                    {"address": address, "operation": expected_event[0], "reason": reason}
                )
                source[position] = actual_event
                continue
            if (
                expected_event[0] in {"INDEX", "MATCH", "VLOOKUP"}
                and expected_event[0] == actual_event[0]
                and expected_event[-1]
                and actual_event[-1] is None
            ):
                unobserved.append({"address": address, "operation": expected_event[0]})
                source[position] = [*expected_event[:-1], None]
        # Serialized comparison keeps booleans distinct from integral positions.
        if json.dumps(source, sort_keys=True) != json.dumps(generated, sort_keys=True):
            difference = {
                "kind": "execution_path",
                "address": address,
                "source": source,
                "model": generated,
            }
            for expected_event, actual_event in zip(source, generated):
                if expected_event == actual_event:
                    continue
                if (
                    expected_event[0] in {"IF", "IFERROR", "IFNA"}
                    and expected_event[0] == actual_event[0]
                    and isinstance(expected_event[1], list)
                    and isinstance(actual_event[1], list)
                ):
                    for row, (expected_row, actual_row) in enumerate(
                        zip(expected_event[1], actual_event[1]), 1
                    ):
                        column = next(
                            (
                                c
                                for c, (left, right) in enumerate(zip(expected_row, actual_row), 1)
                                if left != right
                            ),
                            None,
                        )
                        if column is not None:
                            difference["element"] = {"row": row, "column": column}
                            break
                break
            mismatches.append(difference)
    for key, required in sorted(source_reads.items()):
        address, operation, _member, arm, row, column = key
        actual_reads = model_reads.get(key, Counter())
        location = {"arm": int(arm)} if arm else {}
        if row:
            location["element"] = {"row": row, "column": column}
        if extra := sorted((actual_reads - required).elements()):
            mismatches.append(
                {
                    "kind": "execution_source_read",
                    "address": address,
                    "operation": operation,
                    "source": sorted(required.elements()),
                    "model": sorted(actual_reads.elements()),
                    "read_extra": extra,
                    **location,
                }
            )
        elif missing := sorted((required - actual_reads).elements()):
            unobserved.append(
                {
                    "address": address,
                    "operation": operation,
                    "source": missing[0],
                    "reason": "actual source coordinate was not observed",
                    **location,
                }
            )
    if mismatches:
        if include_gaps and unobserved:
            counts["unobserved_count"] = len(unobserved)
        return {"status": "failed", **counts}, mismatches
    if unobserved:
        return {
            "status": "unverified",
            "reason": "some execution choices lack independent path evidence",
            "unobserved_count": len(unobserved),
            "first_unobserved": unobserved[0],
            **counts,
        }, []
    return {"status": "verified", **counts}, []


def reconcile(workflow_dir: Path, validation_path: Path, oracle_path: Path,
              abs_tol: float = 1e-12, rel_tol: float = 1e-12) -> dict[str, Any]:
    """Write the Stage 5 comparison report from standalone output and a valid oracle."""
    try:
        root, workflow = load_workflow(workflow_dir)
        conversion._require_upstream_writable(workflow)
        workflow_manifest, stage4_revision, report, bundle = _stage4(root)
        stage5_root = (root / "stage5").resolve()
        validation_path, oracle_path = validation_path.resolve(), oracle_path.resolve()
        if not _inside(validation_path, stage5_root) or not _inside(oracle_path, stage5_root):
            raise ValueError("validation and oracle evidence must be inside this workflow's Stage 5 directory")
        validation = read_json(validation_path)
        if (validation.get("schema_version") != "step5.execution_validation.v1" or validation.get("status") != "pass"
                or validation.get("stage4_artifact_sha256") != stage4_revision["artifact"]["json_sha256"]
                or validation.get("source_sha256") != workflow["source"].get("workbook_sha256")):
            raise ValueError("execution validation is incomplete or bound to another source/Step 4 artifact")
        variable_mode = validation.get("execution_mode") == "variable_input"
        baseline_only = not variable_mode and conversion.workflow_origin(workflow_manifest) == "native"
        layout_path = bundle / "input_layout.json"
        contract = read_json(layout_path).get("variable_contract") if layout_path.is_file() else None
        if (baseline_only and isinstance(contract, dict)
                and contract.get("support_domain", {}).get("status") == "exact_cases"):
            raise ValueError("this approved package uses exact cases; run step5 run-variations "
                             "to reconcile its approved baseline and variations")
        result_path = Path(validation["result_path"]).resolve()
        if not _inside(result_path, stage5_root) or not result_path.is_file() or hash_file(result_path) != validation.get("result_sha256"):
            raise ValueError("standalone model result is missing or changed")
        model_result = read_json(result_path)
        if "hybrid" in report and (
                validation.get("execution_mode") != "saved_scenario" or model_result.get("execution_mode") != "saved_scenario"
                or validation.get("bundle_files") != report["bundle"]["files"]
                or validation.get("hybrid_binding") != report["hybrid"] or model_result.get("hybrid_binding") != report["hybrid"]
                or not model_result.get("hybrid") or validation.get("hybrid") != model_result["hybrid"]):
            raise ValueError("hybrid execution receipt differs from the approved bundle or standalone result")
        input_sha256 = model_result.get("input_sha256") if variable_mode else None
        if variable_mode and (not isinstance(input_sha256, str) or input_sha256 != validation.get("input_sha256")):
            raise ValueError("variable execution input digest differs from validation")
        oracle = _preflight_oracle(read_json(oracle_path), workflow["source"]["workbook_sha256"],
                                  stage4_revision["artifact"]["json_sha256"], input_sha256)
        if variable_mode and oracle.get("validation_sha256") != hash_file(validation_path):
            raise ValueError("varied oracle was captured from another validation receipt")
        mismatches: list[dict[str, Any]] = []
        compared_targets = 0
        design = _bound_stage3_design(root, workflow_manifest, stage4_revision)
        expected_targets, target_specs = _reconciliation_targets(report, design)
        generated_manifest = read_json(bundle / "model_manifest.json")
        target_results, target_mismatches, compared_targets = _compare_named_targets(
            expected_targets,
            model_result.get("targets"),
            oracle.get("named_targets"),
            target_specs,
            abs_tol,
            rel_tol,
            reject_extra=generated_manifest.get("execution_path_evidence") == 1
            and not generated_manifest.get("hybrid"),
        )
        mismatches.extend(target_mismatches)
        if variable_mode:
            axes = model_result.get("target_axes")
            for name in sorted(expected_targets):
                declared = target_specs.get(name, {}).get("axes", [])
                if not isinstance(axes, dict) or axes.get(name) != declared:
                    mismatches.append({"kind": "target_axis", "target": name,
                                       "declared": declared, "model": axes.get(name) if isinstance(axes, dict) else None})
        primary_mismatches = []
        rate_readback = _check_direct_rates(bundle, generated_manifest, oracle, model_result, variable_mode)
        if variable_mode:
            raw = model_result.get("raw_inputs")
            primary_mismatches = _compare_varied_primary_inputs(oracle, raw)
            required_primary_count = len(raw)
        else:
            primary = _saved_primary_inputs(bundle, generated_manifest, report)
            legacy = primary is None
            if legacy:
                raw = read_json(bundle / "source_values.json")
                primary = {f"main!{address}": raw[f"main!{address}"] for address in sorted(_LEGACY_GP_PRIMARY)}
            required_primary_count = len(primary)
            primary_mismatches = _compare_saved_primary_inputs(oracle, primary, legacy=legacy)
        if primary_mismatches:
            mismatches.extend({"kind": "primary_input", **item} for item in primary_mismatches)

        native_formula_values, captured_ranges = _oracle_range_cells(oracle)
        source_workbook = Path(workflow["source"]["workbook_path"]).resolve()
        case_id = None
        case_refs = None
        case_variant = None
        if variable_mode:
            if not isinstance(contract, dict):
                raise ValueError("approved exact-case variable contract is missing")
            if contract.get("support_domain", {}).get("status") == "exact_cases":
                case_id, case_refs, case_variant, _case_trace = _current_exact_case(
                    contract, validation, workflow["source"]["workbook_sha256"])
                _require_approved_raw_inputs(case_refs, raw)
        case_trace_ref = case_refs["trace"] if case_refs is not None else None
        active_trace = _read_active_trace(report, case_trace_ref or report.get("active_trace", {}))
        active_formula_addresses, expected_formula_texts = _active_formula_details(
            report, generated_manifest, source_workbook, workflow["source"]["workbook_sha256"],
            case_trace_ref, trace=active_trace)
        external_metrics, external_mismatches = _compare_external_boundary(
            generated_manifest, bundle, model_result, native_formula_values, abs_tol, rel_tol,
            source_workbook, variable_mode, rate_readback=rate_readback)
        mismatches.extend(external_mismatches)
        formula_values = model_result.get("cells", {})
        if not isinstance(formula_values, dict):
            raise ValueError("standalone model result must include a source-addressed cells object")
        model_formula_values: dict[str, Any] = {}
        for address, value in formula_values.items():
            if not isinstance(address, str):
                raise ValueError("standalone model cells must use qualified source addresses")
            key = _address_key(address)
            if key in model_formula_values:
                raise ValueError(f"standalone model result contains duplicate cell addresses: {address}")
            model_formula_values[key] = value
        (
            compared_formulas,
            formula_identity_matches,
            max_abs_formula_difference,
            compared_formula_addresses,
            formula_mismatches,
        ) = _compare_active_formula_members(
            active_formula_addresses,
            native_formula_values,
            model_formula_values,
            expected_formula_texts,
            abs_tol,
            rel_tol,
            reject_extra=generated_manifest.get("execution_path_evidence") == 1
            and not generated_manifest.get("hybrid"),
        )
        mismatches.extend(formula_mismatches)
        if (
            generated_manifest.get("execution_path_evidence") == 1
            and "hybrid" not in report
            and (
                validation.get("bundle_files") != report["bundle"]["files"]
                or validation.get("generation_report_sha256")
                != stage4_revision["artifact"]["json_sha256"]
                or model_result.get("source_sha256") != workflow["source"]["workbook_sha256"]
            )
        ):
            raise ValueError("isolated execution path evidence belongs to another generated model")
        path_comparison, path_mismatches = _execution_path_comparison(
            generated_manifest,
            active_trace,
            _execution_path_run(validation_path, validation, model_result, generated_manifest),
            active_formula_addresses,
        )
        mismatches.extend(path_mismatches)
        comparison_addresses = sorted(
            (address for address in active_formula_addresses
             if _address_key(address) in compared_formula_addresses),
            key=str.casefold,
        )
        active_formula_range_coverage = _active_formula_range_coverage(oracle, comparison_addresses)
        path_gap = _formal_path_gap(generated_manifest, path_comparison)
        values_matched = not mismatches and compared_targets == len(expected_targets)
        status = "ready_for_review" if values_matched and not path_gap else "not_ready"
        stage4_paths = report.get("path_coverage", {})
        implementation_evidence = stage4_paths.get("implementation_evidence", [])
        first_divergence = _first_divergence(
            mismatches, active_trace if not variable_mode or case_trace_ref is not None else {},
            implementation_evidence, model_formula_values, native_formula_values)
        runtime_evidence: list[dict[str, Any]] = []
        for item in implementation_evidence:
            path_id, address, source_formula = item.get("path_id"), item.get("address"), item.get("source_formula")
            if (not isinstance(path_id, str) or not isinstance(address, str) or not isinstance(source_formula, str)
                    or path_id not in stage4_paths.get("numerical_path_ids", [])):
                continue
            address_key = _address_key(address)
            trace_match = any(cell.get("address", "").casefold() == address.casefold()
                              and cell.get("formula") == source_formula
                              for cell in active_trace.get("cells", []) if isinstance(cell, dict))
            generated_addresses = generated_manifest.get("active_formula_addresses",
                                                        generated_manifest.get("formula_addresses", []))
            generated_match = isinstance(generated_addresses, list) and address_key in {
                _address_key(value) for value in generated_addresses if isinstance(value, str)}
            if not trace_match or not generated_match or address_key not in model_formula_values:
                continue
            if address_key in compared_formula_addresses:
                comparison = {"kind": "native_formula_range", "address": address}
            else:
                aliases = [entry.get("name") for entry in active_trace.get("names", [])
                           if isinstance(entry, dict) and isinstance(entry.get("destination"), str)
                           and entry["destination"].casefold() == address.casefold()]
                target_alias = next((name for name in aliases
                                     if isinstance(name, str) and name in target_results
                                     and target_results[name].get("matched") is True), None)
                if target_alias is None:
                    continue
                comparison = {"kind": "native_named_target", "target": target_alias, "address": address}
            if values_matched:
                runtime_evidence.append({"path_id": path_id, "status": "matched", "address": address,
                                         "source_formula": source_formula, "comparison": comparison})
        condition_ids = set(stage4_paths.get("condition_only_path_ids", []))
        condition_evidence = []
        if status == "ready_for_review" and report.get("active_trace", {}).get("source") == "stage4_discovery":
            for path in design.get("paths", []):
                if isinstance(path, dict) and path.get("path_id") in condition_ids:
                    condition_evidence.append({"path_id": path["path_id"],
                                               "status": "inactive_condition_checked_no_solver",
                                               "evidence": "fresh active trace completed and the approved targets reconciled; no feedback solver was generated"})
        path_coverage = {"known_path_ids": stage4_paths.get("known_path_ids", []),
                         "planned_path_ids": stage4_paths.get("planned_path_ids", []),
                         "numerical_path_ids": stage4_paths.get("numerical_path_ids", []),
                         "condition_only_path_ids": sorted(condition_ids),
                         "implemented_path_ids": stage4_paths.get("implemented_path_ids", []),
                         "runtime_verified_path_ids": sorted({item["path_id"] for item in runtime_evidence}),
                         "implementation_evidence": implementation_evidence,
                         "runtime_evidence": runtime_evidence,
                         "condition_evidence": condition_evidence}
        delegation = workflow_manifest.get("review_delegation")
        delegated = (isinstance(delegation, dict)
                     and isinstance(delegation.get("stages"), list)
                     and 5 in delegation["stages"])
        review_policy = {"required_reviewer_pair": ["agent", "typesafe"] if delegated else ["agent", "human"],
                         "delegated_typesafe_active": delegated,
                         "delegation": ({"authorization_sha256": delegation.get("authorization_sha256"),
                                         "source_sha256": delegation.get("source_sha256"),
                                         "stages": delegation.get("stages"),
                                         "requested_model": delegation.get("requested_model"),
                                         "minimum_approval_probability": delegation.get("minimum_approval_probability")}
                                        if delegated else None)}
        payload = {"schema_version": "step5.validation_report.v1", "tool": "step5.reconcile",
                   "status": status, "source_sha256": workflow["source"]["workbook_sha256"],
                   "execution_mode": "variable_input" if variable_mode else "saved_scenario",
                   "input_sha256": input_sha256,
                   "dependency_sha256": model_result.get("dependency_sha256") if variable_mode else None,
                   "stage4_artifact_sha256": stage4_revision["artifact"]["json_sha256"],
                   "review_policy": review_policy,
                   "standalone_validation": {"path": str(validation_path), "sha256": hash_file(validation_path),
                                             "result_sha256": validation["result_sha256"]},
                   "oracle": {"path": str(oracle_path), "sha256": hash_file(oracle_path),
                              "engine": oracle.get("engine"), "engine_settings": oracle.get("engine_settings"),
                              "source_copy_sha256": oracle.get("source_copy_sha256"),
                              **({"macros_executed": oracle["macros_executed"]}
                                 if "macros_executed" in oracle else {}),
                              "input_overrides": oracle.get("input_overrides"),
                              **({"external_source_mode": "rate_file", "rate_override_count": len(rate_readback)}
                                 if rate_readback is not None else {})},
                   "captured": {"range_selectors": captured_ranges,
                                "active_formula_range_coverage": active_formula_range_coverage},
                   "tolerances": {"absolute": abs_tol, "relative": rel_tol},
                   "target_results": target_results,
                   "path_coverage": path_coverage,
                   "compared": {"named_targets": compared_targets, "required_targets": len(expected_targets),
                                "primary_inputs": required_primary_count - len(primary_mismatches),
                                "required_primary_inputs": required_primary_count,
                                "active_formula_members": compared_formulas,
                                "required_active_formula_members": len(active_formula_addresses),
                                "active_formula_identity_matches": formula_identity_matches,
                                "required_active_formula_identities": len(active_formula_addresses),
                                "active_formula_max_abs_difference": max_abs_formula_difference,
                                **external_metrics,
                                "required_external_input_coordinates": generated_manifest.get("external_input_count", 0),
                                "required_external_formula_cut_members": generated_manifest.get(
                                    "external_formula_cut_member_count", 0),
                                "required_external_age_axis_keys": len(
                                    read_json(bundle / "external_values.json").get("age_axis", {}).get("values", []))
                                    if (bundle / "external_values.json").is_file() else 0,
                                "active_premium_formula_cells": sum(
                                    1 for item in active_formula_addresses if item.split("!", 1)[0].casefold() == "premium"),
                                "comparison_addresses": comparison_addresses},
                   "mismatch_count": len(mismatches), "mismatch_examples": mismatches[:50],
                   "first_divergence": first_divergence,
                   "formula_cache_inputs": False, "standalone_project_imports": False}
        payload["execution_paths"] = path_comparison
        if path_gap:
            payload["formal_path_gap"] = path_gap
        if variable_mode:
            if contract["support_domain"]["tolerances"] != payload["tolerances"]:
                raise ValueError("varied reconciliation tolerances differ from approved support domain")
            if case_id is not None:
                payload["exact_case"] = {"case_id": case_id, "references": case_refs,
                                         "variant": case_variant,
                                         "formula_member_count": len(active_formula_addresses)}
                payload["stage4_bundle_manifest_sha256"] = hash_file(bundle / "model_manifest.json")
                payload["stage3_design_sha256"] = contract["design"]["artifact"]["json_sha256"]
            payload["case_definition_sha256"] = hashlib.sha256(json.dumps({
                "source": payload["source_sha256"], "stage4": payload["stage4_artifact_sha256"],
                "support_domain": contract["support_domain"], "targets": sorted(expected_targets),
                "ranges": captured_ranges, "tolerances": payload["tolerances"],
            }, sort_keys=True, separators=(",", ":")).encode()).hexdigest()
            payload["native_verified_exact_input"] = status == "ready_for_review"
            case_dir = _reserve_evidence_dir(root / "stage5" / "cases", f"{input_sha256}-")
            case_path = case_dir / "case_report.json"
            case_path.write_text(json.dumps(payload, indent=2, sort_keys=True, ensure_ascii=False) + "\n", encoding="utf-8")
            (case_dir / "case_report.md").write_text(_reconciliation_markdown(
                payload, design=design, machine_link="case_report.json",
                workflow_link="../../../workflow.json"), encoding="utf-8")
            return {
                "schema_version": payload["schema_version"],
                "tool": payload["tool"],
                "status": "pass" if status == "ready_for_review" else "fail",
                "artifact": str(case_path),
                "artifact_sha256": hash_file(case_path),
                "input_sha256": input_sha256,
                "native_verified_exact_input": payload["native_verified_exact_input"],
                "compared": payload["compared"],
                "mismatch_count": payload["mismatch_count"],
                "execution_paths": path_comparison,
                **({"reason": path_gap} if path_gap and not mismatches else {}),
                "first_divergence": first_divergence,
            }
        if "hybrid" in report:
            payload.update(hybrid=model_result["hybrid"], hybrid_binding=report["hybrid"])
        if baseline_only:
            payload["acceptance_scope"] = "baseline_only"
        next_revision = len(workflow["stages"]["5"]["revisions"]) + 1
        revision_dir = root / "stage5" / f"revision-{next_revision:04d}"
        if revision_dir.exists():
            raise ValueError("Stage 5 report output already exists; preserve it and create a new workflow revision")
        markdown = _reconciliation_markdown(payload, design=design)
        revision = append_stage_artifact(
            root,
            5,
            "validation_report.json",
            payload,
            markdown,
            input_files={
                "standalone_validation": validation_path,
                "standalone_result": result_path,
                "native_oracle": oracle_path,
                "source_workbook": source_workbook,
                **(
                    {"execution_paths": validation_path.parent / "execution_paths.json"}
                    if validation.get("execution_paths_sha256")
                    else {}
                ),
                **{f"generated:{name}": bundle / name for name in report["bundle"]["files"]},
            },
            input_stages={4: stage4_revision["artifact"]["json_sha256"]},
        )
        return {
            "schema_version": payload["schema_version"],
            "tool": payload["tool"],
            "status": "pass" if status == "ready_for_review" else "fail",
            "workflow": str(root),
            "revision": revision["revision"],
            "artifact": revision["artifact"],
            **({"acceptance_scope": "baseline_only"} if baseline_only else {}),
            "compared": payload["compared"],
            "mismatch_count": payload["mismatch_count"],
            "execution_paths": path_comparison,
            **({"reason": path_gap} if path_gap and not mismatches else {}),
            "first_divergence": first_divergence,
        }
    except Exception as exc:
        return {
            "schema_version": "step5.validation_report.v1",
            "tool": "step5.reconcile",
            "status": "blocked",
            "reason": str(exc),
        }


def _verify_case_receipts(root: Path, paths: list[Path], contract: dict[str, Any],
                          source_sha: str, stage4_sha: str, manifest_sha: str,
                          target_names: list[str], bundle_files: dict[str, str], *, scope=None
                          ) -> tuple[list[dict[str, Any]], dict[str, Path]]:
    """Recheck every exact-case receipt and its live native, package and source lineage."""
    cases, variants = _exact_case_matrix(contract)
    if len(paths) != len(cases):
        raise ValueError(f"formal Step 5 needs one receipt for each of its {len(cases)} approved cases")
    if len({(item["input_sha256"], item["dependency_sha256"]) for item in variants}) != len(cases):
        raise ValueError("approved Step 4 contract duplicates an exact request")
    expected_ids: set[str] = set()
    for case in cases:
        plan_path = Path(case["plan"]["path"])
        if not plan_path.is_file() or hash_file(plan_path) != case["plan"]["sha256"]:
            raise ValueError("approved exact-case plan is missing or changed")
        expected_ids.add(read_json(plan_path)["case_identity"]["case_id"])
    if len(expected_ids) != len(cases):
        raise ValueError("approved exact-case contract duplicates a case ID")
    target_specs = {
        provenance["selector"]: {"shape": spec["x-shape"], "axes": spec["x-axes"]}
        for name, spec in contract.get("outputs", {}).get("properties", {}).items()
        if "selector" in (provenance := contract.get("output_provenance", {}).get(name, {}))
    }
    records: list[dict[str, Any]] = []
    inputs: dict[str, Path] = {}
    observed: set[str] = set()
    stage5_root = root / "stage5"
    literal_axis_cache: _LiteralAxisCache = {}
    for index, path in enumerate(paths, start=1):
        conversion.verification_progress(f"正在核验第 5 步场景 {index}/{len(paths)}")
        path = path.resolve()
        if not _inside(path, stage5_root / "cases") or path.name != "case_report.json" or not path.is_file():
            raise ValueError("case receipt must be an existing Stage 5 case_report.json")
        receipt = read_json(path)
        validation_ref = receipt.get("standalone_validation", {})
        validation_path = Path(validation_ref.get("path", "")).resolve()
        if (not _inside(validation_path, stage5_root) or not validation_path.is_file()
                or hash_file(validation_path) != validation_ref.get("sha256")):
            raise ValueError("exact-case standalone validation changed or is missing")
        validation = read_json(validation_path)
        case_id, case, variant, trace = _current_exact_case(contract, validation, source_sha)
        if case_id in observed or case_id not in expected_ids:
            raise ValueError(f"duplicate or unsupported exact case: {case_id}")
        observed.add(case_id)
        exact = receipt.get("exact_case", {})
        comparison = receipt.get("compared", {})
        addresses, formulas = _active_formula_details({}, {}, case_trace=case["trace"], trace=trace)
        formula_addresses = {_address_key(address) for address in addresses}
        compared = comparison.get("comparison_addresses")
        if (receipt.get("schema_version") != "step5.validation_report.v1"
                or receipt.get("execution_mode") != "variable_input"
                or receipt.get("status") != "ready_for_review"
                or receipt.get("native_verified_exact_input") is not True
                or receipt.get("mismatch_count") != 0
                or receipt.get("source_sha256") != source_sha
                or receipt.get("stage4_artifact_sha256") != stage4_sha
                or receipt.get("stage4_bundle_manifest_sha256") != manifest_sha
                or receipt.get("stage3_design_sha256") != contract["design"]["artifact"]["json_sha256"]
                or receipt.get("input_sha256") != variant["input_sha256"]
                or receipt.get("dependency_sha256") != variant["dependency_sha256"]
                or receipt.get("tolerances") != contract["support_domain"]["tolerances"]
                or receipt.get("formula_cache_inputs") is not False
                or receipt.get("standalone_project_imports") is not False
                or exact.get("case_id") != case_id or exact.get("references") != case
                or exact.get("variant") != variant
                or exact.get("formula_member_count") != len(formula_addresses)
                or not isinstance(compared, list)
                or len(compared) != len(formula_addresses)
                or {_address_key(item) for item in compared} != formula_addresses
                or comparison.get("active_formula_members") != len(formula_addresses)
                or comparison.get("active_formula_identity_matches") != len(formula_addresses)
                or comparison.get("named_targets") != len(target_names)
                or comparison.get("required_targets") != len(target_names)):
            raise ValueError(f"{case_id}: current receipt did not compare its own complete formula set")
        result_path = Path(validation.get("result_path", "")).resolve()
        request_path = validation_path.parent / "input_request.json"
        if (validation.get("schema_version") != "step5.execution_validation.v1"
                or validation.get("status") != "pass"
                or validation.get("compile_pass") is not True
                or validation.get("standalone_run_pass") is not True
                or validation.get("source_sha256") != source_sha
                or validation.get("stage4_artifact_sha256") != stage4_sha
                or validation.get("request_sha256") != case["public_request"]["sha256"]
                or validation.get("bundle_files") != bundle_files
                or validation.get("result_sha256") != validation_ref.get("result_sha256")
                or not _inside(result_path, stage5_root) or not result_path.is_file()
                or hash_file(result_path) != validation.get("result_sha256")
                or not request_path.is_file() or hash_file(request_path) != validation["request_sha256"]):
            raise ValueError(f"{case_id}: package result or exact request is stale")
        model = read_json(result_path)
        if (model.get("status") != "pass" or model.get("input_sha256") != variant["input_sha256"]
                or model.get("dependency_sha256") != variant["dependency_sha256"]):
            raise ValueError(f"{case_id}: isolated model result belongs to another request")
        oracle_ref = receipt.get("oracle", {})
        oracle_path = Path(oracle_ref.get("path", "")).resolve()
        if (not _inside(oracle_path, stage5_root) or not oracle_path.is_file()
                or hash_file(oracle_path) != oracle_ref.get("sha256")):
            raise ValueError(f"{case_id}: native oracle is missing or changed")
        oracle = _preflight_oracle(read_json(oracle_path), source_sha, stage4_sha, variant["input_sha256"])
        if (oracle.get("validation_sha256") != validation_ref["sha256"]
                or oracle.get("engine") != "Microsoft Excel"
                or oracle.get("source_copy_sha256") != source_sha
                or not has_native_macro_policy(oracle)):
            raise ValueError(f"{case_id}: native oracle does not bind this exact execution")
        raw = model.get("raw_inputs")
        try:
            _require_approved_raw_inputs(case, raw)
            if (_compare_varied_primary_inputs(oracle, raw)
                    or comparison.get("primary_inputs") != len(raw)
                    or comparison.get("required_primary_inputs") != len(raw)):
                raise ValueError("incomplete or mismatched native readback")
        except (KeyError, TypeError, ValueError) as exc:
            raise ValueError(f"{case_id}: required inputs did not reconcile: {exc}") from exc
        native_cells, _selectors = _oracle_range_cells(oracle)
        tolerances = contract["support_domain"]["tolerances"]
        if contract.get("external_specs"):
            external_data = read_json(request_path)["external_data"]
            external_values = validate_same_request_external_data(external_data, contract, variant["input_sha256"])
            if (_canonical_hash(external_data) != variant["dependency_sha256"]
                    or _canonical_hash(model.get("external_inputs")) != _canonical_hash(external_values)):
                raise ValueError(f"{case_id}: isolated model inputs differ from the approved vectors")
            bundle = Path(validation.get("bundle_path", "")).resolve()
            manifest_path = bundle / "model_manifest.json"
            if not _inside(bundle, root / "stage4") or hash_file(manifest_path) != manifest_sha:
                raise ValueError(f"{case_id}: generated bundle for the external input comparison changed")
            manifest = read_json(manifest_path)
            rate_readback = _check_direct_rates(bundle, manifest, oracle, model, True)
            _metrics, external_mismatches = _compare_external_boundary(
                manifest, bundle, model, native_cells, tolerances["absolute"], tolerances["relative"],
                Path(oracle["source_path"]), True, rate_readback=rate_readback,
                literal_axis_cache=literal_axis_cache)
            if external_mismatches:
                raise ValueError(f"{case_id}: external inputs did not reconcile: {external_mismatches[0]}")
        model_cells = model.get("cells")
        if not isinstance(model_cells, dict):
            raise ValueError(f"{case_id}: isolated model has no formula-cell output")
        model_cells_by_address = {_address_key(address): value for address, value in model_cells.items()}
        if len(model_cells_by_address) != len(model_cells):
            raise ValueError(f"{case_id}: isolated model has duplicate formula-cell addresses")
        generated_manifest = {}
        if "bundle_path" in validation:
            manifest_path = Path(validation["bundle_path"]) / "model_manifest.json"
            if (
                not _inside(manifest_path, root / "stage4")
                or hash_file(manifest_path) != manifest_sha
            ):
                raise ValueError(f"{case_id}: generated manifest binding changed")
            generated_manifest = read_json(manifest_path)
        formula_results = _compare_active_formula_members(
            sorted(formula_addresses),
            native_cells,
            model_cells_by_address,
            formulas,
            tolerances["absolute"],
            tolerances["relative"],
            reject_extra=generated_manifest.get("execution_path_evidence") == 1
            and not generated_manifest.get("hybrid"),
        )
        target_results, target_mismatches, target_count = _compare_named_targets(
            set(target_names),
            model.get("targets"),
            oracle.get("named_targets"),
            target_specs,
            tolerances["absolute"],
            tolerances["relative"],
            reject_extra=generated_manifest.get("execution_path_evidence") == 1,
        )
        if target_mismatches:
            raise ValueError(
                f"{case_id}: current native/model targets differ: {target_mismatches[0]}"
            )
        if formula_results[4]:
            raise ValueError(
                f"{case_id}: current native/model formula or target values do not reconcile: {formula_results[4][0]}"
            )
        if (
            formula_results[0] != len(formula_addresses)
            or formula_results[1] != len(formula_addresses)
            or target_count != len(target_names)
            or receipt.get("target_results") != target_results
            or any(
                model.get("target_axes", {}).get(name) != spec["axes"]
                for name, spec in target_specs.items()
                if name in target_names
            )
        ):
            raise ValueError(f"{case_id}: current native/model formula or target values do not reconcile")
        path_comparison = None
        if generated_manifest:
            path_model = _execution_path_run(validation_path, validation, model, generated_manifest)
            path_comparison, path_mismatches = _execution_path_comparison(
                generated_manifest, trace, path_model, addresses
            )
            if path_mismatches:
                first = _first_divergence(
                    path_mismatches, trace, [], model_cells_by_address, native_cells
                )
                raise ValueError(f"{case_id}: source and generated execution path differ: {first}")
            if (
                generated_manifest.get("execution_path_evidence") == 1
                or "execution_paths" in receipt
            ) and (receipt.get("execution_paths") != path_comparison):
                raise ValueError(f"{case_id}: execution path evidence differs from the receipt")
        elif "execution_paths" in receipt:
            raise ValueError(f"{case_id}: execution path evidence has no generated model binding")
        if scope is not None:
            scope.check_case(trace, model.get("branch_hits"))
        record = {"case_id": case_id, "input_sha256": variant["input_sha256"],
                  "request_sha256": case["public_request"]["sha256"],
                  "trace_sha256": case["trace"]["sha256"],
                  "profile_sha256": case["profile"]["sha256"],
                  "plan_sha256": case["plan"]["sha256"],
                  "producer_sha256": case["producer"]["sha256"],
                  "report": {"path": str(path), "sha256": hash_file(path)},
                  "validation": {"path": str(validation_path), "sha256": validation_ref["sha256"]},
                  "model_result": {"path": str(result_path), "sha256": validation["result_sha256"]},
                  "native_oracle": {"path": str(oracle_path), "sha256": oracle_ref["sha256"]},
                  "formula_member_count": len(formula_addresses)}
        if "execution_paths" in receipt:
            record["execution_paths"] = path_comparison
        records.append(record)
        prefix = f"exact_case_{len(records):02d}"
        inputs.update({f"{prefix}_{name}": file for name, file in
                       (("report", path), ("validation", validation_path), ("model_result", result_path),
                        ("native_oracle", oracle_path), ("public_request", request_path))})
        if validation.get("execution_paths_sha256"):
            inputs[f"{prefix}_execution_paths"] = validation_path.parent / "execution_paths.json"
        for name, ref in case.items():
            inputs[f"{prefix}_{name}"] = Path(ref["path"])
        plan = read_json(Path(case["plan"]["path"]))
        profile = read_json(Path(case["profile"]["path"]))
        for name, ref in (("semantic_map", plan.get("semantic_map_input")),
                          ("case_manifest", plan.get("case_identity", {}).get("case_manifest")),
                          ("inventory", profile.get("inventory"))):
            if not isinstance(ref, dict) or not Path(ref.get("path", "")).is_file() \
                    or hash_file(Path(ref["path"])) != ref.get("sha256"):
                raise ValueError(f"{case_id}: nested {name} is missing or changed")
            inputs[f"{prefix}_{name}"] = Path(ref["path"])
    if observed != expected_ids:
        raise ValueError("formal Stage 5 omits approved exact cases")
    return sorted(records, key=lambda item: item["case_id"]), inputs


def finalize_cases(workflow_dir: Path, case_reports: list[Path],
                   exception_reports: list[Path] | None = None, *, output_scope=False, progress=None) -> dict[str, Any]:
    """Append one formal Stage 5 pair after every approved exact-case receipt passes."""
    try:
        root, workflow = load_workflow(workflow_dir)
        conversion._require_upstream_writable(workflow)
        workflow_manifest, stage4_revision, stage4, bundle = _stage4(root)
        model_manifest = read_json(bundle / "model_manifest.json")
        contract = _exact_case_contract(bundle)
        coverage = variation_coverage(contract)
        source_sha = workflow["source"]["workbook_sha256"]
        stage4_sha = stage4_revision["artifact"]["json_sha256"]
        manifest_sha = hash_file(bundle / "model_manifest.json")
        design = _bound_stage3_design(root, workflow_manifest, stage4_revision)
        targets, _target_specs = _reconciliation_targets(stage4, design)
        scope = None
        if output_scope:
            from .output_scope import load_scope
            scope = load_scope(root, contract, targets)
        records, input_files = _verify_case_receipts(
            root, case_reports, contract, source_sha, stage4_sha, manifest_sha,
            sorted(targets), stage4["bundle"]["files"], **({"scope": scope} if scope else {}))
        _require_formal_paths(model_manifest, records)
        layout = read_json(bundle / "input_layout.json")
        source_workbook = Path(workflow["source"]["workbook_path"])
        if hash_file(source_workbook) != source_sha:
            raise ValueError("source workbook changed before formal Stage 5 finalization")
        if output_scope and exception_reports is None:
            from excel_to_act.views.studio_probes import prepare_exception_reports

            exception_reports = prepare_exception_reports(root, workflow, stage4, progress or (lambda _: None))
        try:
            acceptance = verify_branch_acceptance(layout, records, exception_reports or [], source_sha, manifest_sha, scope=scope)
        except BranchCoverageGaps as exc:
            branches = exc.coverage
            sites = layout["branch_catalog"]["sites"]
            diagnostic = {
                "schema_version": "step5.branch_gaps.v1", "stage4_artifact_sha256": stage4_sha,
                "source_sha256": source_sha, "cases": len(records), "outputs": len(targets) * len(records),
                "formulas": sum(record["formula_member_count"] for record in records), "differences": 0,
                "covered": branches["covered"], "outcomes": branches["outcomes"],
                "exceptions": len(branches["exception_verified"]),
                "gaps": [{"arm": arm, "cell": sites[arm.rsplit("/", 1)[0]].get("origin")}
                         for arm in branches["gaps"]],
            }
            stage_dir = root / "stage5"
            try:
                stage_dir.mkdir(exist_ok=True)
                with tempfile.TemporaryDirectory(dir=stage_dir, prefix=".branch-gaps-") as temporary:
                    pending = Path(temporary) / "branch-gaps.json"
                    pending.write_text(json.dumps(diagnostic, ensure_ascii=False, separators=(",", ":")) + "\n",
                                       encoding="utf-8")
                    pending.replace(stage_dir / pending.name)
            except OSError as write_error:
                raise ValueError(f"{exc}\nCould not write branch-gap diagnostic: {write_error}") from write_error
            raise
        exceptions = acceptance["exception_branch_tests"]
        branches = acceptance["branch_coverage"]
        input_files.update({"source_workbook": source_workbook,
                            "bundle_manifest": bundle / "model_manifest.json",
                            **{f"generated:{name}": bundle / name for name in stage4["bundle"]["files"]},
                            **{f"exception:{probe['arm']}": Path(probe["path"])
                               for probe in exceptions["probes"]}})
        payload = {"schema_version": "step5.validation_report.v1", "tool": "step5.finalize-cases",
                   "status": "ready_for_review", "execution_mode": "exact_cases",
                   "source_sha256": source_sha, "stage4_artifact_sha256": stage4_sha,
                   "stage4_bundle_manifest_sha256": manifest_sha,
                   "stage4_bundle_manifest_path": str(bundle / "model_manifest.json"),
                   "stage3_design_sha256": contract["design"]["artifact"]["json_sha256"],
                   "support_certificate_sha256": model_manifest["support_certificate_sha256"],
                   "variable_input_contract_sha256": model_manifest["variable_input_contract_sha256"],
                   "tolerances": contract["support_domain"]["tolerances"],
                   "case_count": len(records), "cases": records, "variation_coverage": coverage,
                   **acceptance,
                   "compared": {"exact_cases": len(records),
                                "active_formula_members": sum(item["formula_member_count"] for item in records),
                                "required_active_formula_members": sum(item["formula_member_count"] for item in records),
                                "named_targets": len(targets) * len(records),
                                "required_targets": len(targets) * len(records)},
                   "mismatch_count": 0, "formula_cache_inputs": False,
                   "standalone_project_imports": False}
        markdown = "\n".join(["# Stage 5 variation validation", "",
                              "Status: **Ready for independent review**", "",
                              f"Source SHA-256: `{source_sha}`",
                              f"Approved Stage 4 report: `{stage4_sha}`",
                              f"Exact native and isolated cases: {len(records)} / {coverage['case_count']}",
                              f"Formula members compared: {payload['compared']['active_formula_members']} across all cases",
                              f"Tolerances: {payload['tolerances']}", "",
                              "## Branch coverage", "",
                              f"Selected outcomes: {branches['covered']} / {branches['outcomes']}",
                              f"Both outcomes: {branches['both']} / {branches['sites']} sites",
                              "Approved exclusions are counted as unobserved.",
                              *(f"- `{key}` — {reason}" for key, reason in branches["exclusions"].items()), "",
                              "## Exception branch tests", "",
                              f"Status: **{exceptions['status']}**",
                              "Fault tests do not change observed counts or the number of possible outcomes.",
                              *(f"- `{probe['arm']}` — `{probe['case_id']}`, `{probe['forced_cell']}` "
                                f"→ `{probe['cell']}`, `{probe['path']}`, SHA-256 `{probe['sha256']}`"
                                for probe in exceptions["probes"]), "",
                              "## Variation coverage", "",
                              f"Baseline case: `{coverage['baseline_case_id']}`",
                              f"Single-input variations: {coverage['single_count']}",
                              f"Combined variations: {coverage['combined_count']}",
                              f"Declared boundary and random samples: "
                              f"`{json.dumps(coverage['variation_groups']) if coverage['variation_groups'] else 'not declared'}`",
                              f"Changed inputs: {', '.join(coverage['changed_inputs'])}",
                              f"Inputs changed only in combinations relative to the baseline: "
                              f"{', '.join(coverage['combined_only_inputs']) or 'none'}", "",
                              "Beyond baseline, the approved cases require "
                              f"{len(coverage['additional_positions']['literals'])} additional literal positions, "
                              f"{len(coverage['additional_positions']['vector_positions'])} vector positions, and "
                              f"{len(coverage['additional_positions']['formulas'])} formula positions. "
                              "See [validation_report.json](validation_report.json) for the addresses.", "",
                              "| Case | Variation | Changed inputs | Added literals | Added vector positions | Added formulas |",
                              "| --- | --- | --- | ---: | ---: | ---: |",
                              *(f"| `{item['case_id']}` | {item['kind']} | {', '.join(item['changed_inputs'])} | "
                                f"{item['additional_positions']['literals']} | "
                                f"{item['additional_positions']['vector_positions']} | "
                                f"{item['additional_positions']['formulas']} |"
                                for item in coverage["cases"]), "",
                              "Each case has its own request, formula trace, package validation and Excel oracle.",
                              *(["", "## Single-input comparisons across the matrix", "",
                                 "Each pair differs in one scalar or supplied vector. "
                                 "These comparisons use the same cases as the baseline counts above.", "",
                                 "| Input | Reference case | Comparison case |",
                                 "| --- | --- | --- |",
                                 *(f"| `{name}` | `{a}` | `{b}` |"
                                   for name, (a, b) in sorted(coverage["single_input_pairs"].items())),
                                 "", "Varied inputs without an isolated pair: "
                                 + (", ".join(sorted(set(coverage["changed_inputs"]) -
                                                     coverage["single_input_pairs"].keys())) or "none"), ""]
                                if "single_input_pairs" in coverage else []),
                              "No Agent or human decision is recorded by this report.", ""])
        path_rows = [
            f"- {item['case_id']}: {item['execution_paths']['status']}"
            for item in records
            if "execution_paths" in item
        ]
        if path_rows:
            markdown += "\n## Execution paths\n\n" + "\n".join(path_rows) + "\n"
        if scope:
            from .output_scope import supplemental_summary, scope_markdown
            from .supplement import run_supplement

            summary = scope.summary(branches)
            extra = run_supplement(root, layout, progress or (lambda _: None), output_targets=scope.targets)
            summary["supplement"] = supplemental_summary(extra, source_sha, stage4_sha)
            payload["output_scope"] = summary
            payload["supplemental_evidence"] = extra
            markdown += scope_markdown(summary)
        revision = append_stage_artifact(root, 5, "validation_report.json", payload, markdown,
                                         input_files=input_files, input_stages={4: stage4_sha})
        return {"schema_version": payload["schema_version"], "tool": payload["tool"],
                "status": "pass", "workflow": str(root), "revision": revision["revision"],
                "artifact": revision["artifact"], "case_count": len(records), "mismatch_count": 0,
                "variation_coverage": coverage, **acceptance}
    except Exception as exc:
        return {"schema_version": "step5.validation_report.v1", "tool": "step5.finalize-cases",
                "status": "blocked", "reason": str(exc)}


def run_variations(
    workflow_dir: Path,
    exception_reports: list[Path] | None = None,
    *,
    progress: Callable[[str], None] | None = None, output_scope=False,
) -> dict[str, Any]:
    """Run every currently approved Step 3/4 exact case through formal Step 5 validation."""
    tool = "step5.run-variations"
    stage = "preflight"
    case_id = None
    reports: list[Path] = []
    evidence: dict[str, str] = {}
    result: dict[str, Any] = {}
    try:
        root, workflow = load_workflow(workflow_dir)
        conversion._require_upstream_writable(workflow)
        _manifest, _revision, _report, bundle = _stage4(root)
        contract = _exact_case_contract(bundle)
        coverage = variation_coverage(contract)
        domain = contract["support_domain"]
        tolerances = domain["tolerances"]
        pairs = zip(domain["cases"], coverage["cases"], strict=True)
        python_checks: _PythonChecks = set()
        for index, (case, covered) in enumerate(pairs, start=1):
            case_id = covered["case_id"]
            stage = "validate"
            evidence = {}
            result = {}
            if progress is not None:
                progress(f"Step 5 · {index}/{len(domain['cases'])} · {case_id}")
            request = Path(case["public_request"]["path"])
            if not request.is_file() or hash_file(request) != case["public_request"]["sha256"]:
                raise ValueError("approved public request is missing or changed")
            evidence["request"] = str(request)
            result = validate_generated(root, request_path=request, python_checks=python_checks)
            if result.get("status") != "pass":
                break
            evidence["validation"] = result["validation"]
            stage = "oracle"
            validation = Path(evidence["validation"])
            result = capture_oracle(root, validation_path=validation)
            if result.get("status") != "pass":
                break
            evidence["oracle"] = result["artifact"]
            stage = "reconcile"
            result = reconcile(root, validation, Path(evidence["oracle"]),
                               abs_tol=tolerances["absolute"], rel_tol=tolerances["relative"])
            if result.get("artifact"):
                evidence["case_report"] = result["artifact"]
            if result.get("status") != "pass":
                break
            reports.append(Path(result["artifact"]))
        else:
            stage, case_id, evidence = "finalize", None, {}
            if progress is not None:
                progress("Step 5 · Finalizing the variation report")
            result = finalize_cases(root, reports, exception_reports=exception_reports,
                                    **({"output_scope": True, "progress": progress} if output_scope else {}))
            if result.get("status") == "pass":
                return {**result, "tool": tool}
        reason = (result.get("reason") or (result.get("first_divergence") or {}).get("reason")
                  or f"Step 5 {stage} reported {result.get('mismatch_count', 0)} mismatches")
    except Exception as exc:
        reason = str(exc)
    return {"schema_version": "step5.validation_report.v1", "tool": tool,
            "status": "fail" if result.get("status") == "fail" else "blocked",
            "stage": stage, "case_id": case_id, "reason": reason,
            "completed_case_count": len(reports), "evidence": evidence, "result": result}


def _reconciliation_evidence_markdown(value: dict[str, Any], design: dict[str, Any] | None = None) -> str:
    compared = value["compared"]
    lines = [
        "# Validation and Reconciliation",
        "",
        f"Status: **{'Ready for review' if value['status'] == 'ready_for_review' else 'Not ready'}**",
        "",
        f"Source SHA-256: `{value['source_sha256']}`",
        f"Approved generation report: `{value['stage4_artifact_sha256']}`",
        "",
        "## Standalone execution and native Excel comparison",
        "",
        "- Generated code compile and isolated execution: passed.",
        *(
            [
                f"- Execution path comparison: **{value['execution_paths']['status']}**."
                + (
                    f" {value['execution_paths']['reason']}."
                    if "reason" in value["execution_paths"]
                    else ""
                )
            ]
            if "execution_paths" in value
            else []
        ),
        f"- Microsoft Excel engine: `{value['oracle']['engine']}`",
        f"- Private copy SHA-256: `{value['oracle']['source_copy_sha256']}`",
        f"- Native macro policy verified: `{has_native_macro_policy(value['oracle'])}`; "
        f"input overrides: `{value['oracle']['input_overrides']}`",
        f"- Primary inputs matched: {compared['primary_inputs']} / {compared.get('required_primary_inputs')}",
        f"- Named targets matched: {compared['named_targets']} / {compared['required_targets']}",
        f"- Active source formula members compared: {compared['active_formula_members']} / {compared['required_active_formula_members']}",
        f"- Active source formula identities matched: {compared.get('active_formula_identity_matches', 'unknown')} / {compared.get('required_active_formula_identities', 'unknown')}",
        f"- Maximum absolute difference across numeric active formula values: {compared.get('active_formula_max_abs_difference') if compared.get('active_formula_max_abs_difference') is not None else 'unknown'}",
        f"- External input coordinates compared: {compared.get('external_input_coordinates', 0)} / {compared.get('required_external_input_coordinates', 0)}; source formula cuts checked: {compared.get('external_formula_cut_members', 0)} / {compared.get('required_external_formula_cut_members', 0)}; key-axis values checked: {compared.get('external_age_axis_keys', 0)} / {compared.get('required_external_age_axis_keys', 0)}.",
        f"- Active Premium formula cells compared: {compared['active_premium_formula_cells']}",
        f"- Tolerances: abs={value['tolerances']['absolute']}, rel={value['tolerances']['relative']}",
        f"- Mismatches: {value['mismatch_count']}",
        "",
    ]
    if value["oracle"].get("external_source_mode") == "rate_file":
        lines.extend(["Excel received the bundle's literal rates in a private workbook copy before rebuilding.",
                      f"The oracle records the original formulas and the readback for "
                      f"{value['oracle']['rate_override_count']} replaced rate cells.", ""])
    if value.get("target_results"):
        requested = {item.get("selector") for item in (design or {}).get("targets", []) if isinstance(item, dict)}
        diagnostics = {name for item in (design or {}).get("targets", []) if isinstance(item, dict)
                       for name in item.get("diagnostic_intermediates", []) if isinstance(name, str)}
        lines.extend(["## Native named result checks", ""])
        for name, record in sorted(value["target_results"].items()):
            kind = ("requested design target" if name in requested else
                    "diagnostic value" if name in diagnostics else
                    "classification not recorded")
            lines.append(f"- `{name}` ({kind}): model `{record.get('model')}`, Excel `{record.get('excel')}`, matched `{record.get('matched')}`")
    coverage = value.get("path_coverage", {})
    lines.extend(["", "## Generated path evidence", "",
                  f"- Implemented numerical routes: {len(coverage.get('implemented_path_ids', []))} / {len(coverage.get('numerical_path_ids', []))}.",
                  f"- Runtime-verified numerical routes: {len(coverage.get('runtime_verified_path_ids', []))} / {len(coverage.get('numerical_path_ids', []))}.",
                  f"- Inactive condition-only checks: {len(coverage.get('condition_evidence', []))} / {len(coverage.get('condition_only_path_ids', []))}; no feedback solver is included."])
    for item in coverage.get("runtime_evidence", []):
        lines.append(f"- `{item['path_id']}`: `{item['address']}` · {item['comparison']['kind']} · `{item['source_formula']}`.")
    for item in coverage.get("condition_evidence", []):
        lines.append(f"- `{item['path_id']}`: {item['evidence']}.")
    if value["mismatch_examples"]:
        lines.extend(["## Mismatch examples", ""])
        lines.extend(f"- `{json.dumps(item, ensure_ascii=False, sort_keys=True)}`" for item in value["mismatch_examples"])
    pair = value.get("review_policy", {}).get("required_reviewer_pair", ["agent", "human"])
    reviewer_text = "Agent and delegated TypeSafe" if pair == ["agent", "typesafe"] else "Agent and human"
    delegation = value.get("review_policy", {}).get("delegation")
    if isinstance(delegation, dict):
        lines.append(f"TypeSafe delegation: stages {delegation.get('stages')}; model `{delegation.get('requested_model')}`; authorization SHA-256 `{delegation.get('authorization_sha256')}`.")
    lines.extend(["", f"Review pair for this revision: {reviewer_text}. Current decisions are in workflow.json.", ""])
    return "\n".join(lines)


def _reconciliation_markdown(
    value: dict[str, Any], *, design: dict[str, Any] | None = None,
    machine_link: str = "validation_report.json", workflow_link: str = "../../workflow.json",
) -> str:
    design = design if isinstance(design, dict) else {}
    compared = value.get("compared")
    compared = compared if isinstance(compared, dict) else {}
    raw_results = value.get("target_results")
    target_results = raw_results if isinstance(raw_results, dict) else {}
    raw_design_targets = design.get("targets")
    design_targets = raw_design_targets if isinstance(raw_design_targets, list) else []
    declared_targets = [item for item in design_targets if isinstance(item, dict)]
    target_by_name = {
        item.get("selector"): item for item in declared_targets if isinstance(item.get("selector"), str)
    }
    requested_names = set(target_by_name)
    diagnostic_names = {
        name for item in declared_targets
        for name in (item.get("diagnostic_intermediates") if isinstance(item.get("diagnostic_intermediates"), list) else [])
        if isinstance(name, str)
    }
    requested_results = {name: record for name, record in target_results.items() if name in requested_names}
    diagnostic_results = {name: record for name, record in target_results.items() if name in diagnostic_names}
    unclassified_results = {name: record for name, record in target_results.items()
                            if name not in requested_names and name not in diagnostic_names}

    def result_count(records: dict[str, Any]) -> str:
        if not records:
            return "Not recorded" if not target_results else "0 / 0"
        matched = sum(isinstance(record, dict) and record.get("matched") is True for record in records.values())
        return f"{matched} / {len(records)} matched"

    def cell(value_item: Any) -> str:
        text = display_report_value(value_item).replace("|", "\\|")
        return text.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")

    def readable_value(item: Any, limit: int = 12) -> tuple[str, bool]:
        if not isinstance(item, (list, dict)):
            return cell(item), False
        leaves: list[tuple[tuple[Any, ...], Any]] = []

        def visit(current: Any, path: tuple[Any, ...]) -> None:
            if len(leaves) > limit:
                return
            if isinstance(current, list):
                if not current:
                    leaves.append((path, "[]"))
                else:
                    for index, child in enumerate(current):
                        visit(child, (*path, index))
                        if len(leaves) > limit:
                            return
            elif isinstance(current, dict):
                if not current:
                    leaves.append((path, "{}"))
                else:
                    for key, child in current.items():
                        visit(child, (*path, key))
                        if len(leaves) > limit:
                            return
            else:
                leaves.append((path, current))

        visit(item, ())
        rows = []
        for path, leaf in leaves[:limit]:
            label = f"position {list(path)}" if all(isinstance(part, int) for part in path) else f"field path {list(path)}"
            rows.append(f"{label} = {cell(leaf)}")
        if len(leaves) > limit:
            rows.append("Additional values omitted; see linked machine report")
        return "<br>".join(rows), True

    def axis_summary(target: dict[str, Any] | None) -> str:
        if target is None:
            return "Not recorded"
        axes = target.get("axes", target.get("axis"))
        if axes is None:
            return "Not recorded"
        if not isinstance(axes, list):
            return cell(axes)
        if not axes:
            return "[]"
        summaries = []
        for axis in axes:
            if not isinstance(axis, dict):
                summaries.append(cell(axis))
                continue
            details = [f"{key}: {cell(axis[key])}" for key in ("name", "axis_id", "role", "units", "source_range") if key in axis]
            if "keys" in axis:
                keys_text, _ = readable_value(axis["keys"], limit=6)
                details.append(f"keys: {keys_text}")
            summaries.append("; ".join(details) or "Not recorded")
        return " / ".join(summaries)

    path_coverage = value.get("path_coverage")
    path_coverage = path_coverage if isinstance(path_coverage, dict) else {}
    numerical_ids = path_coverage.get("numerical_path_ids")
    runtime_ids = path_coverage.get("runtime_verified_path_ids")
    condition_ids = path_coverage.get("condition_only_path_ids")
    condition_evidence = path_coverage.get("condition_evidence")
    status = value.get("status")
    is_ready = status == "ready_for_review"
    baseline_only = value.get("acceptance_scope") == "baseline_only"
    readiness = "ready for review" if is_ready else "not ready" if isinstance(status, str) else "Not recorded"
    maximum_difference = compared.get("active_formula_max_abs_difference")
    review_policy = value.get("review_policy")
    review_policy = review_policy if isinstance(review_policy, dict) else {}
    required_reviewers = review_policy.get("required_reviewer_pair", ["agent", "human"])
    if baseline_only:
        next_review = (
            "- For formal reconciliation, approve the scenario matrix and the generated model, then run "
            "`step5 run-variations --workflow DIR`. This saved-scenario result covers the baseline only."
        )
    elif required_reviewers == ["agent", "typesafe"]:
        next_review = (
            "- Next: Agent PASS is followed by the explicitly authorized TypeSafe decision on this exact pair. "
            "TypeSafe is not a human receipt. Agent and delegated TypeSafe confirmation are pending."
        )
    else:
        next_review = (
            "- The Agent reviews this exact JSON/Markdown pair first. A human reviews it next by default. "
            "A delegate may give the second approval only with explicit user authorization for this native production run and Stage 5. "
            "Technical reconciliation readiness and Agent PASS are not human acceptance."
        )
    lines = [
        "# Validation and Reconciliation", "",
        "## Baseline evidence only" if baseline_only else "## What this report asks you to accept", "",
        "The standalone model's comparison with the bound native Excel calculation for the declared source and scenario, including the reported input, formula and result checks.", "",
        "## Purpose and scope", "",
        *(["Formal acceptance requires passing variation coverage."] if baseline_only else []),
        f"Technical reconciliation: **{readiness}**. "
        f"Mismatch count: {cell(value.get('mismatch_count'))}.",
        "The Excel oracle used a private copy, disabled macros, and recorded its calculation settings and input overrides in the evidence appendix.", "",
        "## Verified results", "",
        f"- Requested design targets: {result_count(requested_results)}.",
        f"- Diagnostic values: {result_count(diagnostic_results)}.",
    ]
    if unclassified_results:
        lines.append(f"- Other named checks (classification not recorded): {result_count(unclassified_results)}.")

    result_order: list[str] = []
    for target in sorted(
        declared_targets,
        key=lambda item: item.get("result_order") if isinstance(item.get("result_order"), int)
        and not isinstance(item.get("result_order"), bool) else 10**9,
    ):
        selector = target.get("selector")
        if isinstance(selector, str) and selector in target_results and selector not in result_order:
            result_order.append(selector)
    for target in declared_targets:
        names = target.get("diagnostic_intermediates")
        if isinstance(names, list):
            for name in names:
                if isinstance(name, str) and name in target_results and name not in result_order:
                    result_order.append(name)
    result_order.extend(name for name in target_results if name not in result_order)
    has_non_scalar = False
    if target_results:
        lines.extend(["", "### Named result comparison", "",
                      "Requested targets follow the Step 3 result order. Diagnostic and unclassified checks follow them.", "",
                      "| Result | Classification | Kind | Declared shape | Units | Axes | Model | Excel | Matched |",
                      "| --- | --- | --- | --- | --- | --- | --- | --- | :---: |"])
        for name in result_order:
            record = target_results[name]
            record = record if isinstance(record, dict) else {}
            target = target_by_name.get(name)
            classification = ("Requested target" if name in requested_names else
                              "Diagnostic" if name in diagnostic_names else
                              "Not classified in design")
            metadata = target if isinstance(target, dict) else None
            kind = cell(metadata.get("result_kind")) if metadata is not None else "Not recorded"
            shape = cell(metadata.get("shape")) if metadata is not None else "Not recorded"
            units = cell(metadata.get("units")) if metadata is not None else "Not recorded"
            axes = axis_summary(metadata)
            model, model_array = readable_value(record.get("model"))
            excel, excel_array = readable_value(record.get("excel"))
            has_non_scalar = has_non_scalar or model_array or excel_array
            lines.append(
                f"| {cell(name)} | {classification} | {kind} | {shape} | {units} | {axes} | "
                f"{model} | {excel} | {cell(record.get('matched'))} |"
            )
        if has_non_scalar:
            lines.extend(["", "Array and table values show zero-based positions or recorded field paths. Position labels do not imply a quarter, year, or other business-axis origin; only explicitly recorded axis keys provide semantic labels. The full Model and Excel values remain in the linked machine report."])
        else:
            lines.append("")
    captured = value.get("captured")
    captured = captured if isinstance(captured, dict) else {}
    range_coverage = captured.get("active_formula_range_coverage")
    range_coverage = range_coverage if isinstance(range_coverage, list) else []
    comparison_addresses = compared.get("comparison_addresses")
    if range_coverage or isinstance(comparison_addresses, list):
        lines.extend(["### Native active-formula range coverage", "",
                      "This view covers only active formula values compared with generated cells. The report lists named targets, primary inputs, external values, formula cuts, and age keys separately.",
                      f"- Native range selectors captured: {len(range_coverage)}."])
        if isinstance(comparison_addresses, list):
            lines.append(
                f"- Exact active formula addresses compared: {len(comparison_addresses)} / "
                f"{cell(compared.get('required_active_formula_members'))}."
            )
            if comparison_addresses:
                shown_addresses = comparison_addresses[:12]
                address_text = ", ".join(f"`{cell(address)}`" for address in shown_addresses)
                if len(comparison_addresses) > len(shown_addresses):
                    address_text += f" (and {len(comparison_addresses) - len(shown_addresses)} more)"
                lines.append(f"- Address examples: {address_text}. The full list is in the linked machine report.")
        for item in range_coverage:
            if not isinstance(item, dict):
                continue
            selector = cell(item.get("selector"))
            if item.get("status") == "captured_only_for_active_formula_comparison":
                detail = "captured-only for active-formula comparison; no active formula address from this selector was compared"
            elif item.get("status") == "contains_compared_active_formula_addresses":
                count = item.get("compared_active_formula_address_count")
                examples = item.get("compared_active_formula_address_examples")
                detail = f"contains {cell(count)} compared active formula address(es)"
                if isinstance(examples, list) and examples:
                    detail += ": " + ", ".join(f"`{cell(address)}`" for address in examples)
            else:
                detail = "comparison coverage not recorded"
            lines.append(f"- Captured selector `{selector}`: {detail}.")
    tolerances = value.get("tolerances")
    if isinstance(tolerances, dict):
        lines.append(
            f"- Recorded result tolerances: absolute={cell(tolerances.get('absolute'))}, relative={cell(tolerances.get('relative'))}."
        )
    else:
        lines.append("- Recorded result tolerances: Not recorded.")
    if value.get("hybrid"):
        lines.append("- " + _hybrid_summary(value["hybrid"]))
    formula_identities = compared.get("active_formula_identity_matches")
    required_identities = compared.get("required_active_formula_identities")
    lines.extend([
        f"- Primary inputs matched: {cell(compared.get('primary_inputs'))} / "
        f"{cell(compared.get('required_primary_inputs'))}.",
        f"- Active formula identities matched: {cell(formula_identities)} / {cell(required_identities)}.",
        f"- External coordinates and formula cuts checked: {cell(compared.get('external_input_coordinates'))} / "
        f"{cell(compared.get('required_external_input_coordinates'))} coordinates; "
        f"{cell(compared.get('external_formula_cut_members'))} / "
        f"{cell(compared.get('required_external_formula_cut_members'))} formula cut members.",
        f"- Numerical routes runtime-verified: {cell(len(runtime_ids) if isinstance(runtime_ids, list) else None)} / "
        f"{cell(len(numerical_ids) if isinstance(numerical_ids, list) else None)}.",
    ])
    if isinstance(condition_ids, list) and condition_ids:
        if isinstance(condition_evidence, list) and condition_evidence:
            lines.append(f"- Condition-only inactive checks: {len(condition_evidence)} / {len(condition_ids)}; no feedback solver is included.")
        else:
            lines.append(f"- Condition-only routes: {len(condition_ids)}; inactive-condition evidence is not recorded here and they are not counted as numerical routes.")
    lines.append(
        f"- Maximum absolute difference across compared active formula values: {cell(maximum_difference)}."
    )
    if value.get("mismatch_count"):
        examples = value.get("mismatch_examples")
        examples = examples if isinstance(examples, list) else []
        lines.append(f"- Mismatch examples: {', '.join(str(item.get('kind', 'unclassified')) for item in examples[:5] if isinstance(item, dict)) or 'Not recorded'}.")
    first_divergence = value.get("first_divergence")
    if isinstance(first_divergence, dict):
        lines.extend(["", "### First calculation divergence", ""])
        if first_divergence["status"] == "unresolved":
            lines.append(f"- Location unresolved. {first_divergence['reason']}")
        if "address" in first_divergence:
            label = "Earliest mismatched cell in the active dependency order" if first_divergence["status"] == "located" else "Mismatch candidate"
            lines.extend([
                f"- {label} **{cell(first_divergence['address'])}**.",
                f"- Python {cell(first_divergence['model'])} · Excel {cell(first_divergence['excel'])}.",
            ])
            for key, label in (("source_formula", "Source formula"), ("excel_formula", "Excel formula")):
                if first_divergence[key] is not None:
                    lines.append(f"- {label} `{cell(first_divergence[key])}`.")
            if first_divergence["affected_path_ids"]:
                paths = ", ".join(cell(path) for path in first_divergence["affected_path_ids"])
                lines.append(f"- Affected numerical paths {paths}.")
        elif first_divergence.get("mismatch"):
            mismatch = first_divergence["mismatch"]
            lines.append(f"- Reported check {cell(mismatch['kind'])} for {cell(mismatch.get('target', 'the comparison'))}.")
    lines.extend(["", "## Limits and unresolved items", "",
                  "This report describes one bound workbook and scenario. The Stage 4 generated-code smoke is not an Excel comparison; these native Excel checks are separate. Route and result coverage does not establish all-configuration behavior or an unimplemented solver."])
    lines.extend(design_question_lines(design.get("open_questions")))
    lines.extend([
        "", "## Handover and review", "",
        f"- Machine reconciliation: [{'case_report.json' if machine_link == 'case_report.json' else 'validation_report.json'}](<{machine_link}>).",
        f"- Current acceptance ledger: [workflow.json](<{workflow_link}>).",
        next_review,
        "- To reject: route the decision to the responsible current or earlier Step, preserve this revision, refresh affected evidence and reports, then inspect the ledger before continuing.",
        "- The linked ledger records current formal acceptance separately from `ready_for_review` technical status.", "",
        "## Detailed comparison evidence", "",
        re.sub(r"(?m)^## ", "#### ", _reconciliation_evidence_markdown(value, design).replace(
            "# Validation and Reconciliation", "### Original reconciliation details", 1)), "",
    ])
    return "\n".join(lines)

def tool_catalog() -> dict[str, Any]:
    from excel_to_act.steps.step5.tools import tool_catalog as catalog

    return catalog()
