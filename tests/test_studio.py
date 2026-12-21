import json

import pytest

from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.views.studio import _snapshot, build_studio


@pytest.fixture
def studio_workflow(tmp_path):
    source = {"source_id": "example", "run_id": "run", "workbook_sha256": "1" * 64,
              "workbook_path": str(tmp_path / "Example.xlsm")}
    root, _ = conversion.create_workflow(tmp_path / "workflow", source)
    boundary = conversion.append_stage_artifact(root, 3, "input_boundary.json", {
        "schema_version": "step3.input_boundary.v1", "phase": "input_boundary", "source": source,
        "boundary_sha256": "2" * 64, "target_selection": {},
    }, "Pending boundaries")
    analysis = {"path": str(tmp_path / "analysis"), "artifacts": {"semantic_plan": {"sha256": "3" * 64}}}
    target = {"target_id": "premium", "selector": "GP", "result_order": 0, "shape": [], "units": "USD"}
    output = {"refs": [], "selector": "GP", "result_order": 0, "shape": [], "axes": [], "value_type": None,
              "unit": "USD", "start_cells": []}
    ontology = {"schema_version": "step3.ontology.v2", "source_sha256": source["workbook_sha256"],
                "semantic_plan_sha256": "3" * 64, "formula_language": "act.operators.v1", "scope": "test",
                "request_hashes": {}, "dependency_basis": "static", "case_ids": [],
                "inputs": {}, "calculations": {}, "outputs": {"premium": output},
                "review": ["Unmapped output premium"]}
    report = {"schema_version": "step3.analysis_design.v1", "source": source, "binding_sha256": "4" * 64,
              "analysis": analysis, "design": {"scope": {"objective": "Original"}, "targets": [target]}}
    return root, boundary, report, ontology


@pytest.fixture
def studio_reconciliation():
    return {"schema_version": "step5.validation_report.v1", "execution_mode": "exact_cases",
            "status": "ready_for_review", "case_count": 32, "mismatch_count": 0,
            "variation_coverage": {"status": "pass", "case_count": 32},
            "compared": {"exact_cases": 32, "named_targets": 128, "active_formula_members": 900},
            "branch_coverage": {"covered": 8, "outcomes": 14},
            "output_scope": {"schema_version": "step5.output_scope.v1", "calculations": ["calc:example"],
                             "targets": {"<GP>": "Premium!J1", "PVFB": "Premium!H3",
                                         "AnnuityDue": "Premium!H1", "PVLoading": "Premium!H2"},
                             "calculation_count": 27, "ontology_calculations": 58, "formula_addresses": 50,
                             "active_sites": 5, "catalog_sites": 7, "required_outcomes": 8,
                             "observed_outcomes": 8, "verified_fallbacks": 1, "unobserved_outcomes": 6,
                             "supplement": {"status": "pass", "cases": 6, "matched": 6, "new_branches": 0}},
            "supplemental_evidence": {"new_branch_path_count": 6}}


def test_live_reconciliation_scope_uses_the_verified_pair(studio_workflow, studio_reconciliation):
    root, _, report, ontology = studio_workflow
    conversion.append_stage_artifact(root, 3, "analysis_design.json", {**report, "ontology": ontology}, "Design")
    legacy = {key: value for key, value in studio_reconciliation.items()
              if key not in {"output_scope", "supplemental_evidence"}}
    conversion.append_stage_artifact(root, 5, "validation_report.json", legacy, "Earlier reconciliation")
    old = _snapshot(root, None, reports_only=True, live=True)["stages"][4]
    assert old["comparison"] == {"cases": 32, "outputs": 128, "formulas": 900, "differences": 0,
                                 "covered": 8, "outcomes": 14}

    expected_scope = {key: value for key, value in studio_reconciliation["output_scope"].items()
                      if key not in {"schema_version", "calculations"}}
    conversion.append_stage_artifact(root, 5, "validation_report.json", {
        **legacy, "output_scope": studio_reconciliation["output_scope"],
    }, "Reconciliation before path counts")
    earlier = _snapshot(root, None, reports_only=True, live=True)["stages"][4]
    assert earlier["comparison"] == {**old["comparison"], "outputScope": expected_scope}

    revision = conversion.append_stage_artifact(root, 5, "validation_report.json", studio_reconciliation, "Reconciliation")
    current = _snapshot(root, None, reports_only=True, live=True)["stages"][4]
    assert current["comparison"] == {**old["comparison"],
                                     "outputScope": {**expected_scope, "new_branch_path_count": 6}}

    (root / revision["artifact"]["md"]).write_text("Unverified replacement", encoding="utf-8")
    stale = _snapshot(root, None, reports_only=True, live=True)["stages"][4]
    assert stale["status"] == "stale"
    assert stale["comparison"] == old["comparison"]


def test_build_offline_html_preserves_workflow_and_escapes_data(tmp_path, studio_workflow):
    root, boundary, report, ontology = studio_workflow
    markdown = "# Stage report\n</ScRiPt><script>__STUDIO_JS__</script>"
    revision = conversion.append_stage_artifact(root, 3, "analysis_design.json",
                                                {**report, "ontology": ontology}, markdown)
    before = {path: path.read_bytes() for path in root.rglob("*") if path.is_file()}
    output = tmp_path / "studio.html"

    result = build_studio(root, output)

    assert result == {"status": "pass", "path": str(output), "stages": 8, "ontology": True}
    assert {path: path.read_bytes() for path in root.rglob("*") if path.is_file()} == before
    embedded = output.read_text(encoding="utf-8").split('id="studio-data" type="application/json">')[1]
    payload, _ = embedded.split("</script>", 1)
    assert "<" not in payload
    data = json.loads(payload)
    assert data["title"] == "Example.xlsm"
    assert data["activeDelivery"] is False
    assert [stage["stage"] for stage in data["stages"]] == list(range(1, 8))
    assert data["stages"][6]["status"] == "pending"
    assert data["stages"][2]["markdown"] == markdown
    assert data["stages"][2]["jsonSha256"] == revision["artifact"]["json_sha256"]
    assert data["inputBoundary"]["revision"] == boundary["revision"]
    assert data["inputBoundary"]["markdown"] == "Pending boundaries"
    assert data["ontology"] == ontology
    assert data["ontologyProvenance"]["kind"] == "embedded"
    assert data["designDraft"] == {
        **report["design"], "schema_version": "step3.analysis_design.input.v1", "analysis": report["analysis"],
        "source": {key: report["source"][key] for key in ("source_id", "run_id", "workbook_sha256")}
        | {"binding_sha256": report["binding_sha256"]},
    }
    assert data["fingerprint"] == _snapshot(root, None)["fingerprint"]
    with pytest.raises(FileExistsError):
        build_studio(root, output)


@pytest.mark.parametrize("preview", [False, True])
def test_external_ontology_is_source_bound(tmp_path, studio_workflow, preview):
    root, _, report, ontology = studio_workflow
    if not preview:
        report["ontology"] = {"schema_version": "step3.ontology.v1"}
    conversion.append_stage_artifact(root, 3, "analysis_design.json", report, "Analysis design")
    assert _snapshot(root, None)["ontology"] is None
    external = tmp_path / "external.json"
    object_model = {"variables": {"premium": {"name": "Original premium"}}}
    candidate = {**report, "status": "preview", "ontology": ontology,
                 "design": {"object_model": object_model, "targets": report["design"]["targets"]}}
    external.write_bytes(conversion.json_bytes(candidate if preview else ontology))

    data = _snapshot(root, external)

    assert data["ontology"] == ontology
    assert data["ontologyProvenance"]["kind"] == ("external-preview" if preview else "external")
    assert data["designDraft"]["scope"] == report["design"]["scope"]
    assert data["designDraft"].get("object_model") == (object_model if preview else None)
    assert data["analysisPath"] == report["analysis"]["path"]
    ontology["semantic_plan_sha256"] = "a" * 64
    external.write_bytes(conversion.json_bytes(candidate if preview else ontology))
    with pytest.raises(ValueError, match="semantic plan hash"):
        build_studio(root, tmp_path / "rejected.html", external)
    assert not (tmp_path / "rejected.html").exists()


def test_reopen_preview_preserves_target_metadata_and_rejects_rebinding(tmp_path, studio_workflow):
    root, _, report, ontology = studio_workflow
    conversion.append_stage_artifact(root, 3, "analysis_design.json", {**report, "ontology": ontology}, "Design")
    external = tmp_path / "edited-preview.json"
    target = {**report["design"]["targets"][0], "label": "Policy premium", "module": "Pricing",
              "definition": "Annual premium due", "units": "EUR"}
    candidate = {**report, "status": "preview", "ontology": ontology,
                 "design": {**report["design"], "targets": [target]}}
    ontology["outputs"]["premium"]["unit"] = target["units"]
    external.write_bytes(conversion.json_bytes(candidate))

    data = _snapshot(root, external)

    assert data["ontologyProvenance"]["kind"] == "external-preview"
    assert data["designDraft"]["targets"] == [target]
    assert data["ontology"]["outputs"]["premium"]["unit"] == "EUR"
    assert _snapshot(root, None)["designDraft"]["targets"][0]["units"] == "USD"
    for binding in (target, ontology["outputs"]["premium"]):
        binding["selector"] = "Other cell"
        external.write_bytes(conversion.json_bytes(candidate))
        with pytest.raises(ValueError, match="incompatible output binding"):
            _snapshot(root, external)
        binding["selector"] = "GP"


def test_stale_markdown_stays_unpublished_and_legacy_has_no_pending_stage7(studio_workflow):
    root, _, report, _ = studio_workflow
    revision = conversion.append_stage_artifact(root, 3, "analysis_design.json", report, "Original")
    (root / revision["artifact"]["md"]).write_text("Unverified replacement", encoding="utf-8")
    _, manifest = conversion.load_workflow(root)
    manifest["schema_version"] = "conversion.workflow.v1"
    del manifest["origin"], manifest["stages"]["7"]
    (root / conversion.MANIFEST_NAME).write_bytes(conversion.json_bytes(manifest))

    data = _snapshot(root, None)

    assert data["stages"][2]["status"] == "stale"
    assert data["stages"][2]["markdown"] == ""
    assert data["stages"][5]["meaning"] == "saved final report"
    assert data["stages"][6]["status"] == "unavailable"


def test_suggestion_packet_is_bound_to_the_snapshot_fingerprint(tmp_path, studio_workflow):
    root, _, _, _ = studio_workflow
    fingerprint = _snapshot(root, None)["fingerprint"]
    packet = {"schema_version": "studio.suggestions.v1", "fingerprint": fingerprint,
              "suggestions": [{"label": "<candidate>"}]}
    suggestions = tmp_path / "suggestions.json"
    suggestions.write_bytes(conversion.json_bytes(packet))
    out = tmp_path / "suggested.html"

    build_studio(root, out, suggestions=suggestions)

    embedded = out.read_text(encoding="utf-8").split('id="studio-data" type="application/json">')[1]
    data = json.loads(embedded.split("</script>", 1)[0])
    assert data["suggestionPacket"] == packet
    assert data["fingerprint"] == fingerprint
    packet["fingerprint"] = "x" * 64
    suggestions.write_bytes(conversion.json_bytes(packet))
    with pytest.raises(ValueError, match="snapshot fingerprint"):
        build_studio(root, tmp_path / "unbound.html", suggestions=suggestions)


@pytest.mark.parametrize("legacy", [False, True])
def test_reports_only_verifies_pairs_without_loading_approval_status(studio_workflow, monkeypatch, legacy):
    root, boundary, report, _ = studio_workflow
    revision = conversion.append_stage_artifact(root, 3, "analysis_design.json", report, "Original")
    if legacy:
        _, manifest = conversion.load_workflow(root)
        manifest["schema_version"] = "conversion.workflow.v1"
        del manifest["origin"], manifest["stages"]["7"]
        (root / conversion.MANIFEST_NAME).write_bytes(conversion.json_bytes(manifest))

    def should_not_read_status(_root):
        pytest.fail("Reports-only Studio called full workflow status")

    monkeypatch.setattr(conversion, "workflow_status", should_not_read_status)
    data = _snapshot(root, None, reports_only=True)
    assert data["reportsOnly"] and data["activeDelivery"] is None and data["nextPermittedStage"] is None
    assert data["stages"][0]["status"] == "pending"
    assert data["stages"][2]["status"] == "unverified"
    assert data["stages"][2]["markdown"] == "Original"
    assert data["inputBoundary"]["revision"] == boundary["revision"]
    assert data["inputBoundary"]["status"] == "unverified"
    assert data["stages"][6]["status"] == ("unavailable" if legacy else "pending")

    (root / revision["artifact"]["md"]).write_text("Unverified replacement", encoding="utf-8")
    (root / revision["artifact"]["json"]).write_text("{}", encoding="utf-8")
    tampered = _snapshot(root, None, reports_only=True)
    assert tampered["stages"][2]["status"] == "stale"
    assert tampered["stages"][2]["markdown"] == ""
    assert tampered["stages"][2]["jsonPath"] == ""
    assert tampered["design"] is None
