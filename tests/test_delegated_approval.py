import json

import pytest
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import conversion_workflow as workflow


@pytest.fixture
def delegated_workflow(tmp_path):
    source = {"workbook_sha256": "a" * 64, "source_id": "pricing", "run_id": "source-run"}
    root, manifest = workflow.create_workflow(tmp_path / "workflow", source)
    revisions = {}
    for stage in range(1, 5):
        inputs = {stage - 1: revisions[stage - 1]["artifact"]["json_sha256"]} if stage > 1 else {}
        revisions[stage] = workflow.append_stage_artifact(
            root, stage, "checkpoint.json", {"status": "pass"}, "Ready", input_stages=inputs,
        )
        if stage < 4:
            workflow.record_decision(root, stage, "agent", "approve", "Checked evidence")
            workflow.record_decision(root, stage, "human", "approve", "I approve")
    authorization = {
        "schema_version": "workflow.delegated_approval.authorization.v1", "authorized_by": "human",
        "workflow": str(root), "source_sha256": source["workbook_sha256"], "source_id": source["source_id"],
        "run_id": source["run_id"], "workflow_created_at": manifest["created_at"],
        "authorized_at": manifest["created_at"], "user_instruction": "之后自行完成审批",
        "stages": [4, 5, 6, 7], "design": workflow._artifact_binding(revisions[3]),
        "model": workflow._artifact_binding(revisions[4]),
    }
    path = tmp_path / "authorization.json"
    path.write_bytes(workflow.json_bytes(authorization))
    return root, path


def _status(root, stage=4):
    return workflow.stage_status(root, workflow.load_workflow(root)[1], stage)


def test_studio_and_mcp_show_delegated_receipts_and_notice_changed_authorization(delegated_workflow):
    from excel_to_act.interfaces.mcp_server import _summary
    from excel_to_act.views.studio_guidance import _annotate, _recorded
    from excel_to_act.views.studio_live import _input_stamps

    root, path = delegated_workflow
    workflow.record_decision(root, 4, "agent", "approve", "Reviewed generation")
    workflow.record_decision(root, 4, "delegate", "approve", "Checked report", evidence_path=path)
    _, manifest = workflow.load_workflow(root)
    rev = workflow.current_revision(manifest, 4)
    snapshot = dict(stage=4, revision=rev["revision"], status="unverified",
                    jsonSha256=rev["artifact"]["json_sha256"], mdSha256=rev["artifact"]["md_sha256"])
    before = _input_stamps(manifest)
    state = snapshot.copy()
    _annotate(root, state, manifest, rev)
    assert _recorded(state)
    assert not _recorded(dict(state, boundaryOnly=True))
    assert _summary(state)["decisions"] == {"agent": "approve", "delegate": "approve"}
    path.write_bytes(path.read_bytes() + b"\n")
    assert before != _input_stamps(manifest)
    _annotate(root, snapshot, manifest, rev)
    assert snapshot["status"] == "stale" and not _recorded(snapshot)
    workflow.record_decision(root, 4, "human", "approve", "I approve the same generation report")
    _, manifest = workflow.load_workflow(root)
    fresh = {**snapshot, "status": "unverified"}
    _annotate(root, fresh, manifest, workflow.current_revision(manifest, 4))
    assert _recorded(fresh) and "delegate" not in fresh
    assert _status(root)["reviewer_pair"] == ["agent", "human"]


def test_cli_records_distinct_approval_and_preserves_the_human_veto(delegated_workflow):
    root, path = delegated_workflow
    with pytest.raises(ValueError, match="Agent must approve"):
        workflow.record_decision(root, 4, "delegate", "approve", "Checked model", evidence_path=path)
    workflow.record_decision(root, 4, "agent", "approve", "Checked generated model")
    assert _status(root)["reviewer_pair"] == ["agent", "human"]
    args = ["workflow", "confirm", "--workflow", str(root), "--stage", "4", "--reviewer", "delegate",
            "--decision", "approve", "--message", "Checked model", "--evidence", str(path)]
    result = CliRunner().invoke(app, args)
    assert result.exit_code == 0, result.output
    receipt = json.loads(result.stdout)["receipt"]
    state = _status(root)
    assert state["status"] == "approved"
    assert state["reviewer_pair"] == ["agent", "delegate"]
    assert state["human"] is None
    assert state["delegate"] == receipt
    assert receipt["delegated_authorization"]["sha256"] == workflow.hash_file(path)
    assert CliRunner().invoke(app, args).exit_code == 1

    path.write_bytes(path.read_bytes() + b"\n")
    assert _status(root)["status"] == "stale"
    workflow.record_decision(root, 4, "human", "reject", "I reject this model", return_to=4)
    assert _status(root)["status"] == "rejected"
    workflow.record_decision(root, 4, "human", "reject", "I also reject the design", return_to=3)
    assert _status(root, 3)["status"] == "stale"


def test_human_approval_preserves_only_a_valid_delegated_receipt(delegated_workflow):
    root, path = delegated_workflow
    workflow.record_decision(root, 4, "agent", "approve", "Checked model")
    delegate = workflow.record_decision(root, 4, "delegate", "approve", "Checked model", evidence_path=path)
    human = workflow.record_decision(root, 4, "human", "approve", "I approve the same model")
    state = _status(root)
    assert state["status"] == "approved"
    assert state["reviewer_pair"] == ["agent", "human"]
    assert state["human"] == human
    assert state["delegate"] == delegate

    path.unlink()
    state = _status(root)
    assert state["status"] == "approved"
    assert state["reviewer_pair"] == ["agent", "human"]
    assert state["human"] == human
    assert "delegate" not in state


@pytest.mark.parametrize("field,value", [
    ("workflow", "C:/other-workflow"), ("source_sha256", "b" * 64), ("workflow_created_at", "another run"),
    ("stages", [3, 4]), ("stages", [5]), ("user_instruction", ""),
    ("design", {"revision": 99}), ("model", {"revision": 99}),
])
def test_delegation_rejects_missing_or_unbound_evidence(delegated_workflow, field, value):
    root, path = delegated_workflow
    workflow.record_decision(root, 4, "agent", "approve", "Checked generated model")
    with pytest.raises(ValueError, match="requires approval with --evidence"):
        workflow.record_decision(root, 4, "delegate", "approve", "Missing authorization")
    authorization = workflow.read_json(path)
    authorization[field] = value
    path.write_bytes(workflow.json_bytes(authorization))
    with pytest.raises(ValueError, match="delegated approval authorization"):
        workflow.record_decision(root, 4, "delegate", "approve", "Unchecked grant", evidence_path=path)
    assert _status(root)["status"] == "awaiting_confirmation"


def test_model_revision_cannot_reuse_a_delegated_approval(delegated_workflow):
    root, path = delegated_workflow
    workflow.record_decision(root, 4, "agent", "approve", "Checked generated model")
    workflow.record_decision(root, 4, "delegate", "approve", "Checked authorization", evidence_path=path)
    _, manifest = workflow.load_workflow(root)
    design = workflow.current_revision(manifest, 3)
    workflow.append_stage_artifact(root, 4, "checkpoint.json", {"status": "pass"}, "Ready",
                                   input_stages={3: design["artifact"]["json_sha256"]})
    workflow.record_decision(root, 4, "agent", "approve", "Checked replacement model")
    with pytest.raises(ValueError, match="current model artifact pair"):
        workflow.record_decision(root, 4, "delegate", "approve", "Stale grant", evidence_path=path)
    assert _status(root)["status"] == "awaiting_confirmation"
