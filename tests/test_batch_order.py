import asyncio
from copy import deepcopy
import json
import os
from pathlib import Path

import pytest
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import calculation_plan as plans, conversion_workflow as workflow
from excel_to_act.views import studio_drafts
from excel_to_act.views import studio as studio_module
from excel_to_act.views.studio import _snapshot, build_studio
from excel_to_act.views.studio_live import Studio
from test_execution_design import execution_project  # noqa: F401
from test_studio import studio_workflow  # noqa: F401


def save_basis(root, axes, inputs=("P", "S"), *, schema="calculation.plan.v2",
               mismatch=False, reviewed=(), ineligible=()):
    _, manifest = workflow.load_workflow(root)
    revision = workflow.current_revision(manifest, 3)
    binding = plans._binding(manifest, revision)
    objects = {str(i): {"axes": axis, "reuse_candidate": axis not in ("review", "PS", "PST") and i not in ineligible,
                       "method": "review" if i in reviewed else "scalar", "uses_lookup": False}
               for i, axis in enumerate(axes)}
    optimization = plans._optimization(objects)
    summary = {"axes": {axis: axes.count(axis) for axis in set(axes)}, "classified_ontology": False,
               "input_axes": {axis: inputs.count(axis) for axis in set(inputs)},
               "reuse_candidates": len(optimization["reuse_axes"]),
               "total": len(axes), "classified": len(axes), "previously_classified": len(axes),
               "methods": {"scalar": len(axes)}, "ready": 0, "observed": 0,
               "axes_classified": len(axes), "axes_previously_classified": 0, "axes_observed_classified": 0}
    if schema == "calculation.plan.v1":
        summary = {"classified": len(objects)}
    plan = {"schema_version": schema, "summary": summary,
            "binding": {**binding, "design_revision": 999} if mismatch else binding,
            "objects": objects, "optimization": optimization,
            "input_axes": {str(i): {"axes": axis, "axis_evidence": ["Declared input axis."], "axis_risks": []}
                           for i, axis in enumerate(inputs)}}
    paths = {"json": "calculation.json", "md": "calculation.md"}
    workflow._atomic_write(root / paths["json"], workflow.json_bytes(plan))
    workflow._atomic_write(root / paths["md"], b"# Classification fixture")
    artifact = {**paths, **{f"{kind}_sha256": workflow.hash_file(root / path) for kind, path in paths.items()}}
    manifest["calculation_plan"] = {"revision": 1, "binding": binding, "summary": summary, "artifact": artifact}
    workflow._write_manifest(root, manifest)
    return artifact


@pytest.fixture
def order_workflow(studio_workflow):  # noqa: F811
    root, _, report, ontology = studio_workflow
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "Order fixture")
    return root


@pytest.mark.parametrize(("axes", "inputs", "order", "reason", "outer", "inner"), [
    (["P"] * 7 + ["PT"] * 724 + ["S"] * 3 + ["T"] * 240 + ["PS"] * 25 + ["PST"] * 2633,
     ("P", "S"), "policy_first", "policy_candidates", "policy", "scenario"),
    (["P", "S", "ST"], ("PT", "ST"), "scenario_first", "scenario_candidates", "scenario", "policy"),
    (["P", "ST"], ("P", "S"), "keep_order", "tie", None, None),
    (["fixed", "T", "PS", "PST", "review"], ("P", "S"), "keep_order", "no_directional_candidates", None, None),
    (["P", "PT"], ("P", "PS", "review"), "keep_order", "no_comparable_variation", None, None),
])
def test_batch_order_directions(order_workflow, axes, inputs, order, reason, outer, inner):
    save_basis(order_workflow, axes, inputs)
    result = plans.recommend_batch_order(order_workflow)
    assert result["schema_version"] == "calculation.batch_order.v1"
    assert result["status"] == "pass" and result["available"]
    assert (result["suggestion"], result["reason_code"], result["outer"], result["inner"]) == (
        order, reason, outer, inner)
    assert result["evidence"]["candidate_counts"] == {axis: axes.count(axis) for axis in ("P", "PT", "S", "ST")}
    assert result["limits"]


def test_batch_order_requires_directional_reuse_candidates(order_workflow):
    save_basis(order_workflow, ["P", "PT", "S", "PS"], reviewed=(0,), ineligible=(1,))
    result = plans.recommend_batch_order(order_workflow)
    assert result["suggestion"] == "scenario_first"
    assert result["evidence"]["candidate_counts"] == dict(P=0, PT=0, S=1, ST=0)


@pytest.mark.parametrize("basis", ["missing", "unsupported", "stale"])
def test_unusable_batch_order_skips_upstream_input_checks(order_workflow, basis, monkeypatch):
    root = order_workflow
    if basis == "unsupported":
        save_basis(root, ["P"], schema="calculation.plan.v1")
        workflow.append_stage_artifact(root, 4, "model.json", {}, "Existing model")
    elif basis == "stale":
        artifact = save_basis(root, ["P"])
        (root / artifact["md"]).write_text("Changed plan")

    def unexpected(*args, **kwargs):
        pytest.fail("checked upstream assets for an unusable recommendation")

    monkeypatch.setattr(plans, "batch_order_upstream_current", unexpected)
    monkeypatch.setattr(studio_module, "batch_order_upstream_current", unexpected)
    result = plans.recommend_batch_order(root)
    assert result["reason_code"] == basis
    snapshot = _snapshot(root, None, reports_only=True)
    assert snapshot["calculation"]["batchOrder"] == result
    if basis == "unsupported":
        assert snapshot["calculation"]["status"] == "pass"
        assert snapshot["calculation"]["markdown"] == "# Classification fixture"


def test_studio_batch_order_is_optional_without_changing_verified_cache(execution_project, monkeypatch):  # noqa: F811
    root, _, _, report = execution_project
    save_basis(root, ["P"])
    project = root.parent.name
    studio = Studio(root.parent.parent, project)
    verify = studio.snapshot(project, verify=True, include_batch_order=False)
    assert verify["calculation"]["status"] == "pass"
    assert "batchOrder" not in verify["calculation"]
    visible = studio.page(project)
    assert visible["calculation"]["batchOrder"]["suggestion"] == "policy_first"
    assert visible["live"]["verifiedAt"] == verify["live"]["verifiedAt"]
    assert visible["fingerprint"] == verify["fingerprint"]

    verified_with_order = studio.snapshot(project, verify=True)
    with monkeypatch.context() as patch:
        patch.setattr(studio_module, "batch_order_upstream_current",
                      lambda *args, **kwargs: pytest.fail("verified cache leaked recommendation-only checks"))
        metadata = studio.snapshot(project, include_batch_order=False)
        assert "batchOrder" not in metadata["calculation"]
        assert metadata["live"]["verifiedAt"] == verified_with_order["live"]["verifiedAt"]
        assert metadata["fingerprint"] == verified_with_order["fingerprint"]

    # A full check catches a changed raw workbook that the reports-only path intentionally skips.
    source = Path(report["source"]["workbook_path"])
    source.write_bytes(source.read_bytes() + b"\n")
    verify = studio.snapshot(project, verify=True, include_batch_order=False)
    assert verify["calculation"]["status"] == "stale"
    assert studio.page(project)["calculation"]["batchOrder"]["reason_code"] == "stale"


def test_batch_order_cli_snapshot_and_unavailable_basis(order_workflow, tmp_path, monkeypatch):
    root = order_workflow
    runner = CliRunner()

    def check(status, reason):
        result = plans.recommend_batch_order(root)
        assert result["status"] == status and result["reason_code"] == reason
        if status == "blocked":
            assert result["suggestion"] is None and result["evidence"] is None
        cli = runner.invoke(app, ["workflow", "recommend-order", "--workflow", str(root)])
        assert cli.exit_code == (0 if status == "pass" else 1), cli.output
        assert json.loads(cli.output) == result
        for live in (False, True):
            assert _snapshot(root, None, reports_only=True, live=live)["calculation"]["batchOrder"] == result

    check("blocked", "missing")
    save_basis(root, ["P"], schema="calculation.plan.v1")
    workflow.append_stage_artifact(root, 4, "model.json", {}, "Existing model")
    check("blocked", "unsupported")
    save_basis(root, ["P"], mismatch=True)
    check("blocked", "stale")
    artifact = save_basis(root, ["P"])
    before = {p: p.read_bytes() for p in root.rglob("*") if p.is_file()}
    monkeypatch.setattr(plans, "build_plan", lambda *_: pytest.fail("reclassified"))
    check("pass", "policy_candidates")
    offline = tmp_path / "studio.html"
    build_studio(root, offline, reports_only=True)
    assert '"suggestion": "policy_first"' in offline.read_text(encoding="utf-8")
    assert {p: p.read_bytes() for p in root.rglob("*") if p.is_file()} == before
    (root / artifact["md"]).write_text("Changed plan markdown")
    check("blocked", "stale")
    save_basis(root, ["P"])
    workflow.append_stage_artifact(root, 3, "new-design.json", {}, "New design")
    check("blocked", "stale")


@pytest.mark.parametrize("report", [
    "stage1", "stage2", "boundary", "semantic_changed", "semantic_missing",
    "design_input", "step2_index", "step2_index_missing", "promotion.json", "catalog_input",
])
def test_batch_order_blocks_changed_bound_reports(execution_project, report, monkeypatch):  # noqa: F811
    pytest.importorskip("mcp")
    from excel_to_act.interfaces.mcp_server import make_mcp

    root, boundary, design, _ = execution_project
    save_basis(root, ["P", "PT", "S"])
    _, manifest = workflow.load_workflow(root)
    records = {"stage1": workflow.current_revision(manifest, 1),
               "stage2": workflow.current_revision(manifest, 2), "boundary": boundary}
    mcp = make_mcp(root.parent.parent, root.parent.name)
    studio = Studio(root.parent.parent, root.parent.name)
    assert _snapshot(root, None)["calculation"]["batchOrder"]["suggestion"] == "policy_first"
    assert studio.snapshot(root.parent.name, verify=True)["calculation"]["batchOrder"]["suggestion"] == "policy_first"
    hash_file = workflow.hash_file
    workbook_paths = {Path(manifest["source"][key]) for key in ("workbook_path", "step1_source_copy_path")}
    hashed = []

    def report_hash(path):
        assert path not in workbook_paths and path.suffix.lower() not in (".xlsx", ".xlsm")
        hashed.append(path)
        return hash_file(path)

    with monkeypatch.context() as patch:
        patch.setattr(workflow, "hash_file", report_hash)
        assert plans.recommend_batch_order(root)["suggestion"] == "policy_first"
        shared = Path(design["input_files"]["step3_analysis"]["path"])
        archived_pair = [root / boundary["artifact"][kind] for kind in ("json", "md")]
        assert hashed.count(shared) == 1
        assert all(hashed.count(path) == 1 for path in archived_pair)
        hashed.clear()
        quick = _snapshot(root, None, reports_only=True, live=True)
        assert quick["calculation"]["batchOrder"]["suggestion"] == "policy_first"
        assert hashed.count(shared) == 1
        assert all(path not in hashed for path in archived_pair)
    if report.startswith("semantic_"):
        path = Path(design["input_files"]["step3_semantic_plan"]["path"])
        if report == "semantic_changed":
            content = workflow.read_json(path)
            content["selection_basis"] = "observed_union"
            path.write_bytes(workflow.json_bytes(content))
        else:
            path.unlink()
    elif report in records:
        path = root / records[report]["artifact"]["md"]
        path.write_bytes(path.read_bytes() + b"\nChanged report")
    else:
        bindings = {
            "design_input": design, "step2_index": records["stage2"],
            "promotion.json": records["stage1"], "catalog_input": boundary,
        }
        key = report.removesuffix("_missing")
        path = Path(bindings[key]["input_files"][key]["path"])
        if report.endswith("_missing"):
            path.unlink()
        elif report == "design_input":
            # A restored file can retain the old size and modification time.
            stamp = path.stat()
            content = path.read_bytes()
            changed = content.replace(b"Projection!E1", b"Projection!E2")
            assert changed != content and len(changed) == len(content)
            path.write_bytes(changed)
            os.utime(path, ns=(stamp.st_atime_ns, stamp.st_mtime_ns))
        else:
            path.write_bytes(path.read_bytes() + b"\n")
    assert workflow.stage_status(root, manifest, 3)["status"] == "stale"
    with monkeypatch.context() as patch:
        patch.setattr(workflow, "hash_file", report_hash)
        expected = plans.recommend_batch_order(root)
        assert expected["suggestion"] is None and expected["reason_code"] == "stale"
        cli = CliRunner().invoke(app, ["workflow", "recommend-order", "--workflow", str(root)])
        assert cli.exit_code == 1 and json.loads(cli.output) == expected
        _, response = asyncio.run(mcp.call_tool("recommend_batch_order", {}))
        assert response == expected
    assert _snapshot(root, None)["calculation"]["batchOrder"] == expected
    quick = _snapshot(root, None, reports_only=True)["calculation"]
    assert quick["status"] == "pass"
    assert quick["batchOrder"] == expected
    assert studio.snapshot(root.parent.name)["calculation"]["batchOrder"] == expected
    assert Studio(root.parent.parent, root.parent.name).snapshot(root.parent.name)["calculation"]["batchOrder"] == expected


@pytest.mark.parametrize("reports_only", [False, True])
def test_batch_order_preserves_studio_suggestion_identity(execution_project, tmp_path, reports_only):  # noqa: F811
    root, _, _, _ = execution_project
    save_basis(root, ["P", "PT", "S"])
    snapshot = _snapshot(root, None, reports_only=reports_only)
    assert snapshot["calculation"]["batchOrder"]["suggestion"] == "policy_first"
    # Recreate the data that the previous implementation hashed before adding display-only fields.
    previous = deepcopy(snapshot)
    previous.pop("fingerprint")
    previous.pop("workspace")
    previous["calculation"].pop("batchOrder")
    previous["stages"][2].pop("scenarioAvailability")
    previous["inputBoundary"].pop("scenarioAvailability")
    stamp = workflow.hash_file(root / workflow.MANIFEST_NAME)
    fingerprint = workflow.hash_bytes(workflow.json_bytes([stamp, previous]))
    packet = tmp_path / "previous-suggestions.json"
    packet.write_text(json.dumps({
        "schema_version": "studio.suggestions.v1", "fingerprint": fingerprint,
        "suggestions": [{"key": "output:total", "source": "Projection!E1", "reason": "Fixture suggestion",
                         "changes": {"definition": "Total for the test projection"}}],
    }), encoding="utf-8")
    output = tmp_path / "snapshot.html"
    assert build_studio(root, output, suggestions=packet, reports_only=reports_only)["status"] == "pass"
    data = output.read_text(encoding="utf-8").split('id="studio-data" type="application/json">')[1]
    assert json.loads(data.split("</script>", 1)[0])["suggestionPacket"]["fingerprint"] == fingerprint

    studio = Studio(root.parent.parent, root.parent.name)
    live = studio.snapshot(root.parent.name)
    before = deepcopy(live)
    before["calculation"].pop("batchOrder")
    prior_identity = studio_drafts.identity(before)
    draft = studio_drafts.empty_packet({**before, "fingerprint": prior_identity})
    studio_drafts.persist(root, {**before, "fingerprint": prior_identity}, 0, draft)
    reloaded = studio.snapshot(root.parent.name)
    assert reloaded["fingerprint"] == prior_identity
    assert reloaded["live"]["draft"] == draft and reloaded["live"]["version"] == 1
