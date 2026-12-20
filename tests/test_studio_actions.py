from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName

from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.views import studio_actions
from excel_to_act.views.studio_live import Studio


def test_selector_resolves_defined_name_on_quoted_sheet(tmp_path):
    source = tmp_path / "model.xlsx"
    book = Workbook()
    book.active.title = "O'Brien Rates"
    book.active["B1"] = "=1+1"
    book.defined_names.add(DefinedName("Result", attr_text="'O''Brien Rates'!$B$1:$B$1"))
    book.defined_names.add(DefinedName("TwoCells", attr_text="'O''Brien Rates'!$B$1:$C$1"))
    book.save(source)
    book.close()
    book = load_workbook(source, read_only=True)
    try:
        for selector in ("Result", "'O''Brien Rates'!$B$1:$B$1"):
            assert studio_actions._selector_address(book, selector) == "O'Brien Rates!B1"
        with pytest.raises(ValueError, match="TwoCells"):
            studio_actions._selector_address(book, "TwoCells")
    finally:
        book.close()


def test_studio_actions_extract_index_and_submit_input_boundary(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Model"
    sheet["A1"], sheet["B1"] = 10, "=A1*2"
    workbook.defined_names.add(DefinedName("Result", attr_text="'Model'!$B$1"))
    source = tmp_path / "model.xlsx"
    workbook.save(source)
    workbook.close()
    messages = []

    result = studio_actions.create_project(source, tmp_path / "project", messages.append)
    root = Path(result["workflow"])
    assert conversion.workflow_status(root)["next_permitted_stage"] == 1
    data = {"origin": "native"}
    assert {item["stage"] for item in studio_actions.action_catalog(root, data)} == set(range(1, 8))
    with pytest.raises(ValueError, match="approval"):
        studio_actions.run_action(root, data, "step2-index", {}, None, messages.append)

    # Synthetic approvals exercise the same stage transitions without production receipts.
    _, manifest = conversion.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    conversion._write_manifest(root, manifest)
    for role in ("agent", "human"):
        conversion.record_decision(root, 1, role, "approve", "Studio synthetic test")
    indexed = studio_actions.run_action(root, data, "step2-index", {}, None, messages.append)
    assert indexed["status"] == "pass", indexed
    for role in ("agent", "human"):
        conversion.record_decision(root, 2, role, "approve", "Studio synthetic test")
    prepared = studio_actions.run_action(root, data, "step3-prepare", {}, None, messages.append)
    assert (Path(prepared["analysis"]) / "validation.json").is_file()
    boundary = studio_actions.run_action(root, data, "step3-input", {"outputs": "Result"}, None, messages.append)
    assert boundary["status"] == "pass", boundary
    report = conversion.read_json(root / boundary["artifact"]["json"])
    assert report["target_selection"]["targets"][0]["start_cells"] == ["Model!B1"]
    assert report["variables"][0]["source_extents"][0]["range"] == "A1"
    for role in ("agent", "human"):
        conversion.record_decision(root, 3, role, "approve", "Studio synthetic test")
    checked = studio_actions.run_action(root, data, "step3-semantics", {}, None, messages.append)
    assert checked["status"] == "pass", checked
    assert Path(checked["analysis"]) != Path(prepared["analysis"])
    assert conversion.input_boundary_status(root, conversion.load_workflow(root)[1])["status"] == (
        "simulated_input_boundary_confirmed"
    )
    studio = Studio(tmp_path, "project")
    draft = studio.snapshot("project")
    assert draft["ontology"] and draft["ontologyProvenance"]["kind"] == "draft", draft["stages"][2]["reasons"]
    assert draft["stages"][2]["boundaryOnly"] and draft["stages"][3]["guide"]["status"] == "blocked"
    assert draft["ontology"]["outputs"]
    # A project from before ontology previews should build from its checked mappings.
    pointer = Path(checked["design"]).with_suffix(".preview.json")
    pointer.write_bytes(b"{}")
    pending = studio.snapshot("project")
    assert not pending["ontology"]
    actions = {item["id"]: item for item in pending["live"]["actions"]}
    assert actions["step3-preview"]["label"] == "建立本体"
    assert actions["step3-submit"]["disabledReason"]
    rebuilt = studio_actions.run_action(root, pending, "step3-preview", {}, None, messages.append)
    assert rebuilt["ontologyReady"]
    draft = studio.snapshot("project")
    assert draft["ontologyProvenance"]["kind"] == "draft"
    manifest_before_preview = (root / conversion.MANIFEST_NAME).read_bytes()
    preview = studio_actions.run_action(root, draft, "step3-preview", {}, draft["designDraft"], messages.append)
    assert preview["status"] == "pass", preview
    assert preview["markdown"] and not preview["revision_created"]
    assert (root / conversion.MANIFEST_NAME).read_bytes() == manifest_before_preview
    assert studio.snapshot("project")["fingerprint"] == draft["fingerprint"]
    submitted = studio_actions.run_action(root, draft, "step3-submit", {}, draft["designDraft"], messages.append)
    assert submitted["status"] == "pass", submitted
    for role in ("agent", "human"):
        conversion.record_decision(root, 3, role, "approve", "Studio synthetic test")
    generated = studio_actions.run_action(root, data, "step4-generate", {}, None, messages.append)
    assert generated["status"] == "pass", generated
    for role in ("agent", "human"):
        conversion.record_decision(root, 4, role, "approve", "Studio synthetic test")
    validation = studio_actions.step5.validate_generated(root)
    assert validation["status"] == "pass", validation
    native_capture = root / "stage5" / "synthetic-oracle.json"
    monkeypatch.setattr(studio_actions.step5, "capture_oracle",
                        lambda path: {"status": "pass", "artifact": str(native_capture)})

    def check_baseline(path: Path, result_path: Path, oracle_path: Path) -> dict:
        assert path == root and oracle_path == native_capture
        assert conversion.read_json(result_path)["execution_mode"] == "saved_scenario"
        return {"status": "pass", "acceptance_scope": "baseline_only"}

    monkeypatch.setattr(studio_actions.step5, "reconcile", check_baseline)
    baseline = studio_actions.run_action(root, data, "step5-baseline", {}, None, messages.append)
    assert baseline["acceptance_scope"] == "baseline_only"
    assert messages


def test_variations_reports_progress_for_each_approved_case(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    source = tmp_path / "request.json"
    source.write_text("{}")
    request = {"path": str(source), "sha256": conversion.hash_file(source)}
    cases = [{"public_request": request}, {"public_request": request}]
    covered = [{"case_id": "saved"}, {"case_id": "changed"}]
    contract = {"support_domain": {"cases": cases, "tolerances": {"absolute": 0, "relative": 0}}}
    workflow = studio_actions.step5
    monkeypatch.setattr(workflow, "load_workflow", lambda path: (path, {"origin": "native"}))
    monkeypatch.setattr(workflow.conversion, "_require_upstream_writable", lambda manifest: None)
    monkeypatch.setattr(workflow, "_stage4", lambda path: ({}, {}, {}, path))
    monkeypatch.setattr(workflow, "_exact_case_contract", lambda bundle: contract)
    monkeypatch.setattr(workflow, "variation_coverage", lambda contract: {"cases": covered})
    monkeypatch.setattr(workflow, "validate_generated",
                        lambda path, request_path: {"status": "pass", "validation": str(source)})
    monkeypatch.setattr(workflow, "capture_oracle",
                        lambda path, validation_path: {"status": "pass", "artifact": str(source)})
    monkeypatch.setattr(workflow, "reconcile",
                        lambda *args, **kwargs: {"status": "pass", "artifact": str(source)})
    monkeypatch.setattr(workflow, "finalize_cases",
                        lambda path, reports, exception_reports: {"status": "pass", "count": len(reports)})

    messages = []
    result = workflow.run_variations(tmp_path, progress=messages.append)
    assert result["count"] == 2
    assert messages == [
        "Step 5 · 1/2 · saved",
        "Step 5 · 2/2 · changed",
        "Step 5 · Finalizing the variation report",
    ]


def test_literal_axis_reuses_only_validated_workbook_and_exact_expectations(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    workflow = studio_actions.step5
    source = tmp_path / "ages.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = 40
    workbook.active["B1"] = "=A1"
    workbook.save(source)
    digest = conversion.hash_file(source)
    read_workbook = workflow.load_workbook
    opens = []

    def read(*args, **kwargs):
        opens.append(args[0])
        return read_workbook(*args, **kwargs)

    monkeypatch.setattr(workflow, "load_workbook", read)
    axis = workflow.CellRange("Sheet", 1, 1, 1, 1)
    cache = {}
    for _ in range(2):
        assert workflow._read_literal_source_axis(source, digest, axis, [40], cache=cache) == ([40], [])
    assert len(opens) == 1

    _, mismatch = workflow._read_literal_source_axis(source, digest, axis, [41], cache=cache)
    assert mismatch[0]["kind"] == "external_age_axis_source_value"
    other_axis = workflow.CellRange("Sheet", 1, 2, 1, 2)
    _, mismatch = workflow._read_literal_source_axis(source, digest, other_axis, [40], cache=cache)
    assert mismatch[0]["kind"] == "external_age_axis_source_formula"
    assert len(opens) == 3

    workbook.active["A1"] = 41
    workbook.save(source)
    workbook.close()
    _, mismatch = workflow._read_literal_source_axis(source, digest, axis, [40], cache=cache)
    assert mismatch[0]["kind"] == "external_age_axis_source_binding"
    assert len(opens) == 3


def test_receipt_verification_reports_progress_before_reading_case(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch,
) -> None:
    workflow = studio_actions.step5
    plan = tmp_path / "plan.json"
    plan.write_bytes(conversion.json_bytes({"case_identity": {"case_id": "saved"}}))
    case = {"plan": {"path": str(plan), "sha256": conversion.hash_file(plan)}}
    contract = {"support_domain": {"status": "exact_cases", "cases": [case]},
                "verified_cases": [{"input_sha256": "input", "dependency_sha256": "dependency"}]}
    messages = []
    monkeypatch.setattr(conversion, "verification_progress", messages.append)

    with pytest.raises(ValueError, match="existing Stage 5 case_report"):
        workflow._verify_case_receipts(tmp_path, [tmp_path / "missing"], contract,
                                       "source", "stage4", "manifest", [], {})
    assert any("1/1" in message for message in messages)
