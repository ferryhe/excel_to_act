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


def test_exact_case_stage_review_reads_all_case_mappings_without_private_inputs(monkeypatch, tmp_path):
    cases, semantics = [], []
    coverage = {
        "ordinary_formula_members": 2, "ordinary_formula_members_mapped": 2,
        "array_formula_followers": 1, "array_formula_followers_mapped": 1,
        "active_formula_members": 3, "active_formula_members_mapped": 3,
        "unmapped_active_formula_members": 0, "duplicate_active_formula_members": 0,
    }
    for i in range(32):
        case_id = f"case_{i}"
        request = json.dumps({"scenario_id": case_id, "input_overrides": [
            {"qualified_address": "PrivateInputs!B88", "value": i if i in (2, 3) else 0},
            {"qualified_address": "PrivateInputs!A77", "value": f"Private scenario value {i if i != 2 else 0}"},
        ]}).encode()
        path = tmp_path / f"private_raw_{i}.json"
        path.write_bytes(request if i != 30 else b"edited after submission")
        cases.append({"raw_request": {"path": str(path), "sha256": hashlib.sha256(request).hexdigest()},
                      "plan": {"sha256": f"plan_{i}"}})
        semantics.append({"case_id": case_id, "plan_sha256": f"plan_{i}", "coverage": dict(coverage)})
    semantics[-1]["coverage"].update(active_formula_members_mapped=2, unmapped_active_formula_members=1)
    report = {
        "status": "ready_for_review", "case_semantics": semantics,
        "design": {
            "tool_interface": {"support_domain": {"status": "exact_cases", "cases": cases}},
            "targets": [{"target_id": "output", "selector": "Total", "shape": [],
                         "start_cells": ["Model!B1"], "definition": "Gross premium per approved request."}],
            "scope": {"boundary": "Four scalar results across the listed requests."},
            "validation_plan": [{"case_id": row["case_id"], "scope": "single"} for row in semantics],
            "field_groups": [{"id": "Results", "shape": "4 scalars", "meaning": "Scalar totals",
                              "source_extents": ["Model!B1"]}],
            "shared_modules": [
                {"module_id": "Projection", "order": 1, "purpose": "Prepare yearly data",
                 "missing": ["Row axis verification", "See output/Private/mapping.json",
                             "Unit scale", "Boundary case", "Dependency", "Timing", "A late entry"]},
                {"module_id": "Premium", "missing": "Missing discount convention"},
            ],
            "open_questions": [
                {"question_id": "unit", "question": "What unit is applied?", "answer": "Basis supplied",
                 "disposition": "Awaiting confirmation", "request_value": "Private scenario value"},
                {"question_id": "branch", "question": "Which branch applies?", "status": "open",
                 "answer": r"Check C:\Private workspace\branches.json"},
                "Legacy unresolved question",
                "A" * 301, "Fourth detail", "Fifth detail", "Sixth detail", "Seventh detail", "A late question",
            ],
            "execution_design": {"ordering": "Resolve Model!A1 before Model!B1",
                                 "preserve_formulas": [
                                     "Preserve division errors", r"Attached at C:\Private workspace\model.xlsx",
                                     'Read "/home/private/data file.xlsx"', "Read output/private/case.json",
                                 ]},
            "paths": [
                {"path_id": f"route_{i}", "scenario_id": "case_0", "target_id": "output",
                 "source_formula": "=A1/(B2-C2)", "ordered_steps": ["Bind request", "Calculate premium"],
                 "request_value": "Private scenario value"}
                for i in range(11)
            ],
            "coverage": {"known_path_ids": [f"route_{i}" for i in range(11)],
                         "principal_numerical_path_ids": [f"route_{i}" for i in range(7, 11)],
                         "principal_design_coverage": {"numerator": 4, "denominator": 4}},
        },
        "ontology": {"outputs": {"output": {"unit": "USD", "axes": [], "refs": ["total"]}},
                     "calculations": {"total": {"review": ["Unsupported template"]}}},
        "object_analysis": {"objects": {"total": {"issues": ["unmapped source read"]}},
                            "methods": {"review": 1}, "unmapped_targets": []},
        "branch_catalog": {"sites": {"item": {"arms": ["left", "right"]}}},
    }
    view = {"stage": 3, "revision": 8, "status": "unverified"}
    for kind, content in {"json": json.dumps(report).encode(), "md": b"Private report content"}.items():
        path = tmp_path / f"design.{kind}"
        path.write_bytes(content)
        view[f"{kind}Path"] = str(path)
        view[f"{kind}Sha256"] = hashlib.sha256(content).hexdigest()
    tasks = []
    monkeypatch.setattr(codex, "_invoke", lambda task: tasks.append(task) or {
        "answer": "Needs review", "decision": "reject", "suggestions": [],
    })
    result = codex.run_codex({"stages": [view]}, "stage-review", "", [], [], 3, lambda _: None)
    assert result["decision"] == "reject"
    task = tasks[0]
    assert (
        "第 4 步分类与优化探索，第 5 步生成与独立运行，第 6 步对账与分支验证，第 7 步包与隔离测试"
        in task["criteria"]
    )
    assert "不能把未知、脱敏或省略的信息视为已解决" in task["criteria"]
    assert "Private" not in repr(task) and "private_raw_" not in repr(task) and not task["report_excerpt"]
    evidence = task["checks"]["design_evidence"]
    target = evidence["targets"][0]
    assert (target["shape"], target["unit"], target["start_cells"]) == ([], "USD", ["Model!B1"])
    assert target["definition"] == "Gross premium per approved request."
    formal = evidence["formal_design"]
    assert formal["scope"] == "Four scalar results across the listed requests."
    assert formal["execution_plan"] == {
        "ordering": "Resolve Model!A1 before Model!B1",
        "preserve_formulas": ["Preserve division errors", "[路径已省略]", "[路径已省略]", "[路径已省略]"],
    }
    assert formal["field_groups"][0]["source_extents"] == ["Model!B1"]
    assert formal["modules"][0]["purpose"] == "Prepare yearly data"
    assert formal["modules"][0]["missing_count"] == 7
    assert formal["modules"][0]["missing"] == [
        "Row axis verification", "[路径已省略]", "Unit scale", "Boundary case", "Dependency", "Timing",
    ]
    assert formal["modules"][1]["missing"] == "Missing discount convention"
    assert formal["recorded_question_count"] == 9 and len(formal["open_questions"]) == 8
    assert formal["open_questions"][:4] == [
        {"question_id": "unit", "question": "What unit is applied?", "answer": "Basis supplied",
         "disposition": "Awaiting confirmation"},
        {"question_id": "branch", "question": "Which branch applies?", "answer": "[路径已省略]", "status": "open"},
        {"question": "Legacy unresolved question"},
        {"question": "A" * 299 + "…"},
    ]
    assert formal["recorded_route_count"] == 11 and len(formal["routes"]) == 8
    numerical = [route for route in formal["routes"] if route["declared_numerical_route"]]
    assert [route["path_id"] for route in numerical] == [f"route_{i}" for i in range(7, 11)]
    assert numerical[0]["source_formula"] == "=A1/(B2-C2)"
    assert numerical[0]["ordered_steps"] == ["Bind request", "Calculate premium"]
    assert formal["principal_design_coverage"] == {"numerator": 4, "denominator": 4}
    assert evidence["ontology"]["calculation_review_count"] == 1
    assert evidence["object_analysis"]["issue_counts"] == {"unmapped source read": 1}
    assert evidence["branch_catalog"]["declared_arm_count"] == 2
    assert evidence["branch_catalog"]["executed_arm_coverage"] is None
    exact = evidence["exact_cases"]
    rows = [dict(zip(exact["columns"], row, strict=True)) for row in exact["rows"]]
    assert exact["reported_count"] == exact["request_reference_count"] == len(rows) == 32
    assert exact["mapping_anomalies"] == ["case_31"]
    assert exact["unknown_input_change_case_count"] == 1
    assert [rows[i]["changed_raw_cell_count_vs_baseline"] for i in (0, 29, 30, 31)] == [0, 1, None, 1]
    assert [rows[i]["changed_input_dimension_ids_vs_baseline"] for i in (0, 1, 2, 3, 29, 30, 31)] == [
        [], [1], [2], [1, 2], [1], None, [1],
    ]
    assert rows[-1]["unmapped_active_formula_members"] == 1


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
