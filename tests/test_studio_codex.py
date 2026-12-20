import hashlib
import json
from pathlib import Path
from subprocess import CompletedProcess, TimeoutExpired

import pytest

from excel_to_act.views import studio_codex as codex


def test_discovery_batches_selected_evidence_and_validates_suggestions(monkeypatch):
    data = {
        "source": {"workbook_path": "workbook-should-not-leave-local-machine.xlsm"},
        "ontology": {"calculations": {
            str(i): {
                "output": {"sources": [f"Pricing!A{i + 1}"], "unit": "currency"},
                "formulas": [{"expression": "=PVFB/Ann", "origin": f"Pricing!A{i + 1}", "program": {"internal": 1}}],
            } for i in range(10)
        }},
        "designDraft": {"object_model": {"objects": {"0": {"definition": "Current edited definition"}}}},
    }
    requests = []

    def invoke(task):
        requests.append(task)
        obj = task["objects"][0]
        valid = {"key": obj["key"], "source": obj["sources"][0], "reason": "Formula",
                 "changes": [{"field": "definition", "value": "Suggested definition"},
                             {"field": "sources", "value": "Injected binding"}]}
        return {"answer": "Result", "decision": "uncertain", "suggestions": [
            {**valid, "source": "Pricing!B1"}, {**valid, "key": "calc:unselected"}, valid,
        ]}

    monkeypatch.setattr(codex, "_invoke", invoke)
    messages = []
    result = codex.run_codex(
        data, "discover", "", [f"calc:{i}" for i in range(10)],
        [{"role": "assistant", "content": "Earlier opinion"}], 3, messages.append,
    )
    no_work = codex.run_codex(data, "discover", "", ["calc:0"], [], 3, messages.append)
    assert no_work["suggestions"] == []
    assert [len(request["objects"]) for request in requests] == [8, 1]
    assert len(messages) == 2
    assert all(obj["key"] != "calc:0" for request in requests for obj in request["objects"])
    assert requests[0]["objects"][0]["missing"] == ["definition"]
    assert requests[0]["objects"][0]["formulas"] == [{"expression": "=PVFB/Ann", "origin": "Pricing!A2"}]
    assert all(request["history"] == [] for request in requests)
    assert "workbook-should-not-leave" not in repr(requests)
    assert result["decision"] == "uncertain"
    assert result["suggestions"] == [
        {"key": f"calc:{i}", "source": f"Pricing!A{i + 1}", "reason": "Formula",
         "changes": {"definition": "Suggested definition"}} for i in (1, 9)
    ]
    with pytest.raises(ValueError, match="不属于当前本体"):
        codex.run_codex(data, "discover", "", ["calc:missing"], [], 3, messages.append)


def test_discovery_respects_excel_and_authored_names_and_uses_formula_context(monkeypatch):
    data = {
        "cellNames": {"P!A1": ("GP", ""), "P!B3:B9": ("P_B3_B9", None), "P!C3:C9": ("DeathInc", "P!C1")},
        "headers": {"P!B3:B9": {"source": "P!B2", "text": "Prem Ind"}},
        "ontology": {"calculations": {
            "total": {"output": {"sources": ["P!A1"]}, "inputs": [{"ref": "flag"}],
                      "formulas": [{"expression": "=SUM(B3:B9)"}]},
            "flag": {"output": {"sources": ["P!B3:B9"]}, "formulas": [{"expression": "=1*(D3<=Term)"}]},
            "rate": {"output": {"sources": ["P!C3:C9"]}},
            "term": {"output": {"sources": ["P!E1"]}},
            "pending": {"output": {"sources": ["P!G1"]}},
        }},
        "designDraft": {"object_model": {"objects": {"term": {"label": "Term"}}}},
        "live": {"draft": {"suggestions": [{"key": "calc:pending"}]}},
    }

    def invoke(task):
        assert "naming_examples" not in task
        assert all(obj["missing"] == ["definition"] for obj in task["objects"])
        total, flag, rate, term = task["objects"]
        assert total["fields"]["label"] == "GP" and rate["fields"]["label"] == "DeathInc"
        assert term["fields"]["label"] == "Term" and flag["fields"]["label"] == "P_B3_B9"
        assert flag["header"]["text"] == "Prem Ind" and flag["used_by"][0]["label"] == "GP"
        assert total["upstream"][0]["formula"] == "=1*(D3<=Term)"
        return {"answer": "OK", "decision": "uncertain", "suggestions": [
            {"key": o["key"], "source": o["sources"][0], "reason": "Formula", "changes": [
                {"field": "label", "value": "PremInd"}, {"field": "definition", "value": "Definition"},
                {"field": "unit", "value": "USD"}]} for o in task["objects"]]}

    monkeypatch.setattr(codex, "_invoke", invoke)
    keys = ["calc:" + k for k in data["ontology"]["calculations"]]
    result = codex.run_codex(data, "discover", "", keys, [], 3, lambda _: None)
    assert [s["changes"] for s in result["suggestions"]] == [{"definition": "Definition"}] * 4
    assert all(s["changes"]["definition"] == "Definition" and "unit" not in s["changes"]
               for s in result["suggestions"])


@pytest.mark.parametrize(
    ("stage", "report", "expected"),
    [
        (1, {"status": "ready_for_review", "quality": {"status": "partial", "ready_for_next_step": True}}, "approve"),
        (5, {"status": "ready_for_review", "case_count": 124, "mismatch_count": 0}, "approve"),
        (5, {"status": "ready_for_review", "case_count": 124, "mismatch_count": 1}, "uncertain"),
        ("boundary", {"status": "ready_for_review", "open_questions": ["Missing unit"]}, "uncertain"),
    ],
)
def test_stage_review_binds_pair_and_excludes_previous_review(
    stage, report, expected, monkeypatch, tmp_path,
):
    calls = []
    monkeypatch.setattr(codex, "_invoke", lambda task: calls.append(task) or {
        "answer": "Evidence reviewed", "decision": "approve", "suggestions": [],
    })
    view = {"stage": stage, "revision": 2, "status": "unverified", "agent": {"message": "Prior approval"}}
    for kind, content in {
        "json": json.dumps({**report, "source": {"workbook_path": "Do not send"}}).encode(),
        "md": b"# Review\n\nScope and counts\n\n## Handover and review\nPrior approval",
    }.items():
        path = tmp_path / f"report.{kind}"
        path.write_bytes(content)
        view[f"{kind}Path"] = str(path)
        view[f"{kind}Sha256"] = hashlib.sha256(content).hexdigest()
    data = {"inputBoundary": view} if stage == "boundary" else {"stages": [view]}
    result = codex.run_codex(data, "stage-review", "Prior approval", [], [
        {"role": "assistant", "content": "Prior approval"},
    ], stage, lambda _: None)
    assert result["decision"] == expected
    assert result["evidence"] == {key: view[key] for key in ("revision", "jsonSha256", "mdSha256")}
    assert calls and "Prior approval" not in repr(calls) and "Do not send" not in repr(calls)
    Path(view["mdPath"]).write_text("Edited after snapshot", encoding="utf-8")
    with pytest.raises(ValueError, match="已变化"):
        codex.run_codex(data, "stage-review", "", [], [], stage, lambda _: None)


def test_boundary_partition_checks_addresses_without_disclosing_fixed_values():
    sample = {
        "request_fields": [{"source_cells": ["Model!A1"]}], "request_raw_cell_count": 1,
        "fixed_source_literals": [{"address": "Model!A2", "source_literal": "private"}],
        "fixed_source_literal_count": 1, "matrix_cases": [{}], "request_cases": [{}], "request_case_count": 1,
    }
    report = {"sample_boundary": sample, "variables": [
        {"role": "source_raw", "source_extents": [{"sheet": "Model", "range": "A1:A2"}]},
    ]}
    result = codex._matrix_partition(report)
    assert result["matches"] and result["catalog_count"] == 2 and "private" not in str(result)
    sample["fixed_source_literals"][0]["address"] = "Model!A1"
    result = codex._matrix_partition(report)
    assert not result["matches"] and result["missing_count"] == result["duplicate_count"] == 1


def test_cli_invocation_is_read_only_and_ephemeral(monkeypatch):
    monkeypatch.setattr(codex, "_executable", lambda: "fake-codex")

    def run(command, *, input, cwd, timeout, **options):
        assert command[0] == "fake-codex"
        assert command[command.index("--sandbox") + 1] == "read-only"
        assert command[command.index("--ask-for-approval") + 1] == "never"
        assert {"--ephemeral", "--ignore-user-config", "shell_tool", "apps"} <= set(command)
        assert command[-1] == "-" and "Sample evidence" not in command
        assert b"Sample evidence" in input
        assert timeout == 180 and "shell" not in options
        output = Path(command[command.index("--output-last-message") + 1])
        assert output.parent == Path(cwd)
        output.write_text(json.dumps({"answer": "OK", "decision": "uncertain", "suggestions": []}))
        return CompletedProcess(command, 0, stderr=b"")

    monkeypatch.setattr(codex.subprocess, "run", run)
    assert codex._invoke({"message": "Sample evidence"})["answer"] == "OK"

    def timeout(*_args, **_kwargs):
        raise TimeoutExpired("fake-codex", 180)

    monkeypatch.setattr(codex.subprocess, "run", timeout)
    with pytest.raises(ValueError, match="超过 180 秒"):
        codex._invoke({"message": "Sample evidence"})
