"""Independent test only. All reviews are simulated in an ephemeral synthetic fixture."""

import json
import os
from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import calculation_plan, conversion_workflow as wf
from excel_to_act.steps.step3.design import _STATIC_ARTIFACTS
from excel_to_act.steps.step4.generator import _bundle_files
from excel_to_act.steps.step5.workflow import _verify_python, reconcile, validate_generated


def write(path: Path, data: dict) -> Path:
    path.write_bytes(wf.json_bytes(data))
    return path


def ref(path: Path) -> dict:
    return {"path": str(path), "sha256": wf.hash_file(path)}


def cli(*args: str | Path) -> dict:
    result = CliRunner().invoke(app, [str(arg) for arg in args])
    assert result.exit_code == 0, (args, str(result.exception), result.output[:1500])
    return json.loads(result.stdout)


@pytest.mark.parametrize("report", [
    {"design": {}, "execution_plan": {"partitions": [{"device": "cpu"}]}},
    {"design": {"execution_plan": {"partitions": [{"device": "cuda"}]}}},
    {"design": {"tool_interface": {"support_domain": {"status": "exact_cases"}}}},
])
def test_hybrid_keeps_approved_partitions_and_request_contracts(tmp_path, report):
    with pytest.raises(ValueError, match="unpartitioned"):
        _bundle_files(report, tmp_path, tmp_path, hybrid=True, plan={"schema_version": "calculation.plan.v2"})


@pytest.mark.parametrize("hybrid", [False, True], ids=["standard", "hybrid"])
@pytest.mark.parametrize("formula", [
    '=Amounts!B2*(1+IF("Annually"="annually",费率!A1,0))',
    '=Amounts!B2*(1+IF("Annually"="annually",费率!A1*INDEX({1,2,3},MOD(Amounts!B2,5)+1)'
    '*SUMPRODUCT(--ISNUMBER(MATCH({1;2},{1},0)),--({4;1}>1)),0))',
], ids=["scalar", "array-operators"])
def test_named_saved_scenario_from_workbook_to_python(tmp_path: Path, monkeypatch, formula, hybrid) -> None:
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    path = source_dir / "sample.xlsx"
    book = Workbook()
    book.active.title = "Amounts"
    book.create_sheet("费率")
    inputs = {"amount": ("Amounts", "B2", 125), "rate": ("费率", "A1", 0.08)}
    for sheet, cell, value in inputs.values():
        book[sheet][cell] = value
    book.create_sheet("Summary")["D4"] = formula
    book.defined_names.add(DefinedName("TotalCost", attr_text="'Summary'!$D$4"))
    book.save(path)
    book.close()
    source_digest = wf.hash_file(path)

    step1_root = tmp_path / "step1"
    entries = cli("step1", "convert", source_dir, "--out", step1_root)["entries"]
    run = step1_root / entries[0]["run_path"]
    cli("step1", "check", "--run", run)
    final = step1_root / cli("step1", "finalize", "--run", run)["final_output"]
    workflow = tmp_path / "workflow"
    cli("step1", "report", "--run", final, "--out", workflow)
    manifest = wf.read_json(workflow / "workflow.json")
    assert manifest["schema_version"] == "conversion.workflow.v2"
    manifest["mode"] = "synthetic_fixture"
    wf._write_manifest(workflow, manifest)

    def simulate_review(stage: int) -> None:
        assert wf.read_json(workflow / "workflow.json")["mode"] == "synthetic_fixture"
        for reviewer in ("agent", "human"):
            wf.record_decision(
                workflow, stage, reviewer, "approve", "Simulation in temporary synthetic test only."
            )

    simulate_review(1)
    index_dir = tmp_path / "index"
    cli(
        "step2",
        "index",
        "--handoff",
        final / "handoff.json",
        "--step1-root",
        step1_root,
        "--out",
        index_dir,
    )
    index_args = ["--index", index_dir / "index.json", "--step1-root", step1_root]
    cli("step2", "validate", *index_args)
    cli("step2", "report", *index_args, "--workflow", workflow)
    simulate_review(2)

    def prepare(directory: Path, *scope_args: str | Path) -> dict:
        cli("step3", "prepare", *index_args, "--workflow", workflow, "--out", directory, *scope_args)
        for action in ["fields", "dependencies", "plan", "check"]:
            cli("step3", action, "--analysis", directory)
        return wf.read_json(directory / "analysis.json")

    # Confirm the inputs before writing any semantic evidence.
    initial = tmp_path / "catalog-analysis"
    analysis = prepare(initial)
    src_info = analysis["binding"]["source"]
    ids = {"run_id": src_info["run_id"], "source_id": src_info["source_id"]}
    src_ref = {
        **ids,
        "workbook_sha256": source_digest,
        "analysis_binding_sha256": analysis["binding_sha256"],
    }
    case = {"scenario_id": "saved", "selectors": {"source": "test-workbook"}, "overrides": {}}
    case["scenario_sha256"] = wf.hash_bytes(wf.json_bytes(case))
    target = {
        "target_id": "total",
        "selector": "TotalCost",
        "shape": [],
        "start_cells": ["Summary!D4"],
        "result_order": 0,
    }
    selection = {"source": src_ref, "scenario": case, "targets": [target]}
    targets = write(
        tmp_path / "targets.json", {"schema_version": "step3.input_targets.v1", **selection}
    )
    before_draft = wf.read_json(workflow / "workflow.json")
    catalog_draft = cli(
        "step3",
        "draft-catalog",
        "--analysis",
        initial,
        "--targets",
        targets,
        "--out",
        tmp_path / "raw",
    )
    catalog = wf.read_json(Path(catalog_draft["catalog"]))
    assert {
        (extent["sheet"], extent["range"])
        for variable in catalog["variables"]
        for extent in variable["source_extents"]
    } == {("Amounts", "B2"), ("费率", "A1")}
    assert wf.read_json(workflow / "workflow.json") == before_draft

    scope = write(tmp_path / "scope.json", {
        "schema_version": "analysis.scope.v1",
        "workbook_sha256": source_digest,
        "ignored_sheets": ["费率"],
    })
    scoped = tmp_path / "scoped"
    scoped_analysis = prepare(scoped, "--scope", scope)
    scoped_targets = write(tmp_path / "scoped_targets.json", {
        "schema_version": "step3.input_targets.v1", **selection,
        "source": {**src_ref, "analysis_binding_sha256": scoped_analysis["binding_sha256"]},
    })
    scoped_draft = cli("step3", "draft-catalog", "--analysis", scoped, "--targets", scoped_targets,
                       "--out", tmp_path / "scoped_draft")
    scoped_catalog = wf.read_json(Path(scoped_draft["catalog"]))
    assert {
        (extent["sheet"], extent["range"])
        for variable in scoped_catalog["variables"]
        for extent in variable["source_extents"]
    } == {("Amounts", "B2")}
    assert any("费率!A1" in question for question in scoped_catalog["open_questions"])
    scoped_review = wf.read_json(Path(scoped_draft["review"]))
    assert scoped_review["candidate_source_coordinates"] == 1
    assert {"address": "Summary!D4", "category": "ignored_sheet_boundary",
            "evidence": "费率!A1"} in scoped_review["trace_unknowns"]
    assert wf.read_json(workflow / "workflow.json") == before_draft

    cli(
        "step3",
        "input-catalog",
        "--analysis",
        initial,
        "--workflow",
        workflow,
        "--targets",
        targets,
        "--catalog",
        catalog_draft["catalog"],
    )
    simulate_review(3)

    # Keep the analysis bound by the confirmed catalog immutable.
    original_hash = wf.hash_file(initial / "analysis.json")
    continuation = tmp_path / "continuation"
    continuation_info = prepare(continuation)
    assert continuation_info["binding_sha256"] == analysis["binding_sha256"]
    candidate = Path(
        cli(
            "step3",
            "source-trace",
            "--analysis",
            continuation,
            "--workflow",
            workflow,
            "--out",
            tmp_path / "candidate",
        )["trace"]
    )
    profile = Path(
        cli(
            "step3",
            "profile",
            "--analysis",
            continuation,
            "--source-trace",
            candidate,
            "--out",
            tmp_path / "profile",
        )["profile"]
    )
    family_id = wf.read_json(profile)["families"][0]["family_id"]
    before_map = wf.read_json(workflow / "workflow.json")
    mapping = cli(
        "step3",
        "draft-semantic-map",
        "--analysis",
        continuation,
        "--source-trace",
        candidate,
        "--profile",
        profile,
        "--out",
        tmp_path / "mapped",
    )
    assert wf.read_json(workflow / "workflow.json") == before_map
    semantic_map = wf.read_json(Path(mapping["semantic_map"]))
    variables = semantic_map["variables"]
    (source_mapping,) = semantic_map["source_mappings"]
    assert source_mapping["source_family_id"] == family_id
    cost_id = source_mapping["variable_id"]
    cli(
        "step3",
        "plan",
        "--analysis",
        continuation,
        "--semantic-map",
        mapping["semantic_map"],
    )
    cli(
        "step3",
        "check",
        "--analysis",
        continuation,
        "--semantic-plan",
        continuation / "semantic_plan.json",
    )
    artifacts = {n: ref(continuation / fn) for n, fn in _STATIC_ARTIFACTS.items()}
    for n in ["semantic_plan", "semantic_check"]:
        artifacts[n] = {
            **ref(continuation / (n + ".json")),
            "md_path": str(continuation / (n + ".md")),
            "md_sha256": wf.hash_file(continuation / (n + ".md")),
        }
    design = {
        "schema_version": "step3.analysis_design.input.v1",
        "source": {
            **ids,
            "workbook_sha256": source_digest,
            "binding_sha256": analysis["binding_sha256"],
        },
        "analysis": {"artifacts": artifacts},
        "semantic_mapping_required": True,
        "targets": [target],
        "scenarios": [
            {
                **case,
                "input_overrides": [],
                "primary_inputs": {
                    n: {"source_cell": s + "!" + c, "source_literal": v}
                    for n, (s, c, v) in inputs.items()
                },
            }
        ],
        "coverage": {"known_path_ids": ["total_cost"], "planned_path_ids": ["total_cost"]},
        "paths": [
            {
                "path_id": "total_cost",
                "target_id": "total",
                "scenario_id": "saved",
                "source_formula": formula,
                "ordered_steps": [cost_id],
            }
        ],
        "options": [{"selected_for_draft": True, "numerical_paths": ["total_cost"]}],
        "validation_plan": [],
    }
    design_file = write(tmp_path / "design.json", design)
    preview = tmp_path / "preview"
    before = wf.read_json(workflow / "workflow.json")
    inspection = cli("step3", "report", "--analysis", continuation, "--design", design_file,
                     "--workflow", workflow, "--preview-out", preview)
    assert not inspection["revision_created"]
    assert wf.read_json(workflow / "workflow.json") == before
    draft = wf.read_json(preview / "analysis_design.json")
    assert draft["status"] == "preview"
    assert draft["object_analysis"]["objects"][cost_id]["role"] == "result"
    assert "P/S/T dependency analysis" in (preview / "analysis_design.md").read_text(encoding="utf-8")
    design_report = cli(
        "step3",
        "report",
        "--analysis",
        continuation,
        "--design",
        design_file,
        "--workflow",
        workflow,
    )
    recorded = wf.read_json(workflow / design_report["artifact"]["json"])
    assert recorded["status"] == "ready_for_review"
    assert recorded["object_analysis"] == draft["object_analysis"]
    assert recorded["ontology"] == draft["ontology"]
    assert recorded["ontology"]["outputs"]["total"]["refs"] == [cost_id]
    assert recorded["ontology"]["calculations"][cost_id]["formulas"][0]["expression"] == formula
    assert recorded["ontology"]["calculations"][cost_id]["formulas"][0]["program"]["op"] == "multiply"
    assert list(recorded["branch_catalog"]["sites"]) == [cost_id + ":1:if"]
    simulate_review(3)

    # The implementation binds these exact approved files and this discovery revision.
    discovery = cli("step4", "discover", "--workflow", workflow)

    def reject_reparse(*_args):
        raise AssertionError("Step 4 must compile the reviewed operator tree")

    monkeypatch.setattr("excel_to_act.steps.step4.modular_compiler._Parser", reject_reparse)
    implementation = {
        "schema_version": "step4.active_implementation.v1",
        "binding": {
            "active_trace_sha256": discovery["active_trace_sha256"],
            "candidate_trace_sha256": wf.hash_file(candidate),
            "external_capture_sha256": None,
            "semantic_check_sha256": wf.hash_file(continuation / "semantic_check.json"),
            "semantic_plan_sha256": wf.hash_file(continuation / "semantic_plan.json"),
            "source_profile_sha256": wf.hash_file(profile),
            "source_sha256": source_digest,
            "stage3_artifact_sha256": design_report["artifact"]["json_sha256"],
            "stage3_revision": design_report["revision"],
        },
        "reference_resolution": {
            "cell_ranges": [
                {
                    "variable_id": variable["variable_id"],
                    "source_ref": extent["ref"],
                    "role": extent["role"],
                    "coordinate_mapping": extent["coordinate_mapping"],
                }
                for variable in variables
                for extent in variable["source_extents"]
            ],
            "named_references": [
                {
                    "name": "TotalCost",
                    "scope": "workbook",
                    "kind": "scalar",
                    "source_ref": "Summary!D4",
                    "variable_id": cost_id,
                }
            ],
        },
        "execution_plan": {
            "passes": [
                {
                    "pass_id": "cost_pass",
                    "module_id": source_mapping["module_id"],
                    "order": 0,
                    "source_family_ids": [family_id],
                    "variable_ids": [cost_id],
                }
            ]
        },
    }
    cli(
        "step4",
        "plan",
        "--workflow",
        workflow,
        "--implementation",
        write(tmp_path / "implementation.json", implementation),
    )
    if hybrid and "INDEX" in formula:
        calculation_plan.calculate(workflow)
    before_plan = wf.read_json(workflow / "workflow.json").get("calculation_plan")
    generated = cli("step4", "generate", "--workflow", workflow, *(["--hybrid"] if hybrid else []))
    assert "external_values.json" not in generated["bundle"]["files"]
    assert validate_generated(workflow)["status"] == "blocked"
    simulate_review(4)
    validation = cli("step5", "validate", "--workflow", workflow)
    assert validation["result_summary"]["targets"] == {"TotalCost": 135.0}
    if hybrid:
        bundle = Path(generated["bundle"]["path"])
        report = wf.read_json(workflow / generated["artifact"]["json"])
        manifest = wf.read_json(bundle / "model_manifest.json")
        plan = wf.read_json(bundle / "hybrid_plan.json")
        pointer = wf.read_json(workflow / "workflow.json")["calculation_plan"]
        if before_plan:
            assert pointer == before_plan
        assert report["calculation_plan"] == pointer
        assert wf.read_json(workflow / pointer["artifact"]["json"])["schema_version"] == "calculation.plan.v2"
        assert plan["binding"]["calculation_plan_sha256"] == pointer["artifact"]["json_sha256"]
        assert plan["binding"] == report["hybrid"] == manifest["hybrid"]
        assert report["runtime_dependencies"] == manifest["runtime_dependencies"]
        cpu = cli("step5", "validate", "--workflow", workflow, "--hybrid-mode", "cpu")
        for execution, mode in ((cpu, "cpu"), (validation, "auto")):
            receipt = wf.read_json(Path(execution["validation"]))
            result = wf.read_json(Path(execution["result"]))
            assert execution["execution_mode"] == "saved_scenario"
            assert receipt["hybrid"] == execution["hybrid"] == result["hybrid"]
            assert receipt["hybrid_binding"] == result["hybrid_binding"] == report["hybrid"]
            assert receipt["hybrid"]["mode"] == mode and receipt["hybrid"]["kernel_count"] == 0
            assert receipt["stage4_artifact_sha256"] == generated["artifact"]["json_sha256"]
            assert receipt["result_sha256"] == wf.hash_file(Path(execution["result"]))
            assert result["targets"] == {"TotalCost": 135.0}
        assert "requires CUDA" in validate_generated(workflow, hybrid_mode="require-device")["reason"]
        assert validate_generated(workflow, hybrid_mode="unsupported")["status"] == "blocked"
        assert validate_generated(workflow, design_file)["status"] == "blocked"
    else:
        assert "hybrid" not in validation and "hybrid.py" not in generated["bundle"]["files"]
        assert validate_generated(workflow, hybrid_mode="require-device")["status"] == "blocked"

    if os.environ.get("EXCEL_TO_ACT_TEST_NATIVE") == "1":
        oracle = cli("step5", "oracle", "--workflow", workflow)
        if hybrid:
            altered = write(Path(validation["validation"]).with_name("altered.json"),
                            {**receipt, "hybrid": cpu["hybrid"]})
            assert "hybrid execution receipt" in reconcile(workflow, altered, Path(oracle["artifact"]))["reason"]
        result = cli(
            "step5",
            "reconcile",
            "--workflow",
            workflow,
            "--validation",
            validation["validation"],
            "--oracle",
            oracle["artifact"],
        )
        assert result["mismatch_count"] == 0
        assert result["first_divergence"] is None
        assert (
            result["compared"]["primary_inputs"]
            == result["compared"]["required_primary_inputs"]
            == 2
        )
        assert result["compared"]["comparison_addresses"] == ["Summary!D4"]
        if hybrid:
            reconciled = wf.read_json(workflow / result["artifact"]["json"])
            assert reconciled["hybrid"] == validation["hybrid"]
            assert reconciled["acceptance_scope"] == "baseline_only"
            with pytest.raises(ValueError, match="variation matrix"):
                simulate_review(5)

    if hybrid:
        checks = set()
        assert not _verify_python(bundle, manifest, checks, hybrid=True)
        assert any("unsupported module cuda" in item for item in _verify_python(bundle, manifest, checks))
        for name, change, reason in (("hybrid.py", b"\n# modified\n", "trusted"),
                                     ("pricing.py", b"\nimport ctypes\n", "unsupported module ctypes")):
            file = bundle / name
            original = file.read_bytes()
            file.write_bytes(original + change)
            altered = {**manifest, "files": {**manifest["files"], name: wf.hash_file(file)}}
            assert any(reason in item for item in _verify_python(bundle, altered, checks, hybrid=True))
            assert validate_generated(workflow)["status"] == "blocked"
            file.write_bytes(original)
        plan_path = workflow / pointer["artifact"]["json"]
        plan_path.write_bytes(plan_path.read_bytes() + b" ")
        assert validate_generated(workflow)["status"] == "blocked"

    assert wf.hash_file(initial / "analysis.json") == original_hash
    assert wf.hash_file(path) == source_digest
