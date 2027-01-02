import asyncio
import json
from importlib.util import find_spec
from pathlib import Path

import pytest
from typer.testing import CliRunner

from excel_to_act.interfaces.cli import app
from excel_to_act.steps import calculation_execution as execution
from excel_to_act.steps import conversion_workflow as workflow
from test_batch_order import order_workflow, save_basis  # noqa: F401
from test_studio import studio_workflow  # noqa: F401
from test_studio_matrix_native import _reconcile_scalar_matrix, _stub_matrix_excel, scalar_model  # noqa: F401


def test_read_contract_reports_the_same_current_and_stale_evidence(order_workflow):  # noqa: F811
    pytest.importorskip("mcp")
    from excel_to_act.interfaces.mcp_server import make_mcp

    root = order_workflow
    artifact = save_basis(root, ["P", "S"])
    request = {"request_set": "approved", "purpose": "explain", "engine": "gpu"}
    mcp = make_mcp(root.parent.parent, root.parent.name)
    before = set(root.rglob("*"))

    def compare(reason):
        expected = execution.recommend_execution(root, request)
        assert expected["status"] == "blocked" and expected["reason_code"] == reason
        assert expected["action"] is None
        assert "execution" not in expected
        response = CliRunner().invoke(
            app,
            [
                "workflow",
                "recommend-execution",
                "--workflow",
                str(root),
                "--request",
                json.dumps(request),
            ],
        )
        assert response.exit_code == 1, response.output
        assert json.loads(response.output) == expected
        _, observed = asyncio.run(mcp.call_tool("recommend_execution", {"request": request}))
        assert observed == expected

    compare("no_evidence")
    (root / artifact["md"]).write_text("changed", encoding="utf-8")
    compare("stale")
    assert set(root.rglob("*")) == before


@pytest.mark.parametrize(
    "invalid",
    [
        {"memory_bytes": -1},
        {"memory_bytes": True},
        {"workers": 5},
        {"code": "1+1"},
        {"engine": "cuda"},
        {"request_set": "C:/private/requests.json"},
        {"changes": ["x", "x"]},
        {"purpose": ["trial"]},
    ],
)
def test_candidate_inputs_accept_only_registered_structured_fields(order_workflow, invalid):  # noqa: F811
    result = execution.recommend_execution(order_workflow, invalid)
    assert result["reason_code"] == "invalid_request"
    assert result["request"] is None and result["action"] is None


def test_query_permission_precedes_sensitive_reads(order_workflow, monkeypatch):  # noqa: F811
    def deny(stamp):
        assert stamp == workflow.hash_file(order_workflow / workflow.MANIFEST_NAME)
        raise PermissionError("private details")

    def forbidden(*args, **kwargs):
        pytest.fail("read unauthorized project evidence")

    monkeypatch.setattr(workflow, "load_workflow", forbidden)
    result = execution.recommend_execution(order_workflow, {}, authorize=deny)
    assert result["reason_code"] == "permission_denied"
    assert result["binding"] is None and "private details" not in json.dumps(result)


def test_advice_and_guarded_python_trial_reuse_the_approved_matrix(scalar_model, monkeypatch):  # noqa: F811
    from copy import deepcopy
    import sys

    from excel_to_act.steps import calculation_batch
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION
    from excel_to_act.views.studio_live import Studio
    from test_studio_live import request_body, wait

    if sys.platform not in ("win32", "linux"):
        pytest.skip("guarded trials require Windows or Linux")
    gib = 1024**3
    snapshot = {
        "version": BUDGET_VERSION,
        "unit": "bytes",
        "accounting": "fixture",
        "available_bytes": 4 * gib,
        "accounted_bytes": 128 * 1024**2,
        "granularity_bytes": 4096,
        "background_drop_bytes": 0,
        "limits": {"environment": (0, 2 * gib)},
    }
    monkeypatch.setattr(execution, "memory_snapshot", lambda: snapshot)
    monkeypatch.setattr(execution, "process_cpu_count", lambda: 2)
    selector = "Result"
    observed = _stub_matrix_excel(monkeypatch, selector)

    def exercise(root):
        studio = Studio(root.parent.parent, root.parent.name)
        manifest = workflow.load_workflow(root)[1]
        trial = {"purpose": "trial", "workers": 2, "engine": "python"}
        files = {p: workflow.hash_file(p) for p in root.rglob("*") if p.is_file()}

        def compare(options, code):
            result = execution.recommend_execution(root, options)
            assert result["reason_code"] == code, result
            cli = CliRunner().invoke(
                app,
                [
                    "workflow",
                    "recommend-execution",
                    "--workflow",
                    str(root),
                    "--request",
                    json.dumps(options),
                ],
            )
            assert json.loads(cli.output) == result, cli.output
            assert (
                studio.post("execution-advice", {"request": options, "project": root.parent.name})
                == result
            )
            return result

        automatic = compare(trial, "estimated")
        high = compare({**trial, "memory_bytes": 10 * gib}, "estimated")
        low = compare({**trial, "memory_bytes": gib}, "estimated")
        assert high["resource"]["effective"]["basis"] == ["environment"]
        assert low["resource"]["effective"]["basis"] == ["user"]
        assert compare({**trial, "memory_bytes": None}, "estimated") == automatic
        assert low["resource"]["effective"]["effective_bytes"] == gib
        assert low["resource"]["effective"]["minimum_bytes"] > snapshot["accounted_bytes"] * 4
        assert compare({**trial, "memory_bytes": gib // 2}, "budget")["action"] is None
        assert (
            automatic["resource"]["launch_bytes"]
            == high["resource"]["launch_bytes"]
            > low["resource"]["launch_bytes"]
        )
        assert low["decision"]["selected"] == execution.PYTHON
        assert low["decision"]["task"]["output"] == {"detail": "full", "order": "original"}
        assert low["options"][2]["reason_code"] == "detail_unavailable"
        assert compare({"engine": "gpu"}, "no_device")["action"] is None
        assert compare({"purpose": "research", "workers": 12}, "research_only")["action"] is None
        assert (
            compare({**trial, "changes": ["Other!A1"]}, "unapproved_combination")["action"] is None
        )
        assert compare({**trial, "request_set": "0" * 64}, "request_set_mismatch")["action"] is None
        assert compare({**trial, "memory_bytes": 1}, "budget")["action"] is None
        assert compare({**trial, "manifest": "0" * 64}, "stale")["action"] is None
        with monkeypatch.context() as patch:
            patch.setattr(
                execution, "memory_snapshot", lambda: {**snapshot, "available_bytes": None}
            )
            assert compare(trial, "no_evidence")["action"] is None

        held = deepcopy(manifest)
        held["stages"]["4"]["revisions"][-1]["decisions"] = [
            item
            for item in held["stages"]["4"]["revisions"][-1]["decisions"]
            if item["reviewer"] != "human"
        ]
        workflow._write_manifest(root, held)
        assert compare(trial, "permission_denied")["action"] is None
        workflow._write_manifest(root, manifest)

        if find_spec("mcp"):
            from excel_to_act.interfaces.mcp_server import make_mcp
            from mcp.server.fastmcp.exceptions import ToolError

            mcp = make_mcp(root.parent.parent, root.parent.name)
            for options, expected in [(trial, automatic), ({**trial, "memory_bytes": gib}, low)]:
                _, result = asyncio.run(mcp.call_tool("recommend_execution", {"request": options}))
                assert result == expected
            with pytest.raises(ToolError, match="Unknown tool"):
                asyncio.run(mcp.call_tool("run_batch_trial", {"recommendation": low["action"]}))

        from excel_to_act.views.studio import build_studio

        assert {p: workflow.hash_file(p) for p in root.rglob("*") if p.is_file()} == files
        local_view = root.parent / "offline.html"
        build_studio(root, local_view)
        encoded = local_view.read_text(encoding="utf-8").split(
            'id="studio-data" type="application/json">'
        )[1]
        offline = json.loads(encoded.split("</script>")[0])["executionAdvice"]
        assert offline["reason_code"] == "offline" and offline["options"] == []
        assert offline["evidence_time"] == low["evidence_time"]
        assert offline["resource"] is None and offline["action"] is None
        assert offline["limits"] == low["limits"]
        with monkeypatch.context() as patch:

            def fail_launch(*args, **kwargs):
                pytest.fail("blocked trial allocated scratch or launched work")

            patch.setattr(calculation_batch, "TemporaryDirectory", fail_launch)
            action = low["action"]
            for recommendation, code in [
                ({**action, "plan": "0" * 64}, "stale"),
                (
                    {**action, "request": {**action["request"], "request_set": "0" * 64}},
                    "request_set_mismatch",
                ),
                ({**action, "request": {**action["request"], "memory_bytes": 1}}, "budget"),
                (
                    {**action, "request": {**action["request"], "purpose": "explain"}},
                    "permission_denied",
                ),
            ]:
                with pytest.raises(calculation_batch.BatchTrialBlocked) as exc:
                    calculation_batch.run_batch_trial(root, 2, recommendation=recommendation)
                assert exc.value.result["reason_code"] == code

        body = request_body(
            studio.snapshot(root.parent.name),
            action="calculation-batch",
            fields={"workers": "2"},
            recommendation=low["action"],
        )
        direct = wait(studio, studio.post("run", body))
        assert direct["status"] == "done", direct
        result = direct["result"]
        receipt = result["execution"]
        assert receipt["binding"] == low["binding"]
        assert receipt["actual_strategy"] == execution.PYTHON and receipt["count"] == 2
        assert (
            receipt["actual_resource"]["batch"]["ceiling_bytes"] <= low["resource"]["launch_bytes"]
        )
        assert receipt["revalidated_resource"]["batch"]["requested_memory_bytes"] == gib
        assert result["calculationBatch"]["matched"] == 2
        assert workflow.read_json(root / "calculation" / "batch.json")["execution"] == receipt
        path = root / "calculation" / "batch.json"
        original_read = workflow.read_json
        reads = []

        def count_receipt(candidate):
            if candidate == path:
                reads.append(candidate)
            return original_read(candidate)

        with monkeypatch.context() as patch:
            patch.setattr(workflow, "read_json", count_receipt)
            saved = studio.snapshot(root.parent.name)["calculation"]["batch"]
            assert saved["execution"] == receipt
        assert reads == [path]
        archived = original_read(path)
        moved = {**receipt, "binding": {**receipt["binding"], "plan": "0" * 64}}
        workflow._atomic_write(path, workflow.json_bytes({**archived, "execution": moved}))
        assert studio.snapshot(root.parent.name)["calculation"]["batch"] == archived["summary"]
        workflow._atomic_write(path, workflow.json_bytes(archived))

        from test_studio_action_plans import _ask_result, _binding, _job, _plan, _session

        session = _session(studio, root.parent.name)
        with monkeypatch.context() as patch:

            def no_trial(*args, **kwargs):
                pytest.fail("conversation without advice started a trial")

            patch.setattr(calculation_batch, "run_batch_trial", no_trial)
            studio.chat_mcp_port = 12345
            binding = _binding(studio, session, stage=4)
            grant = studio.post("chat-mcp", {**binding, "enabled": True})["grant"]
            for use_mcp in (None, grant):
                denied = _ask_result(
                    studio,
                    session,
                    patch,
                    {"action": "calculation-batch", "fields": [{"name": "workers", "value": "1"}]},
                    stage=4,
                    use_mcp=use_mcp,
                    message="请现在批量试算，内存严格限制为 1 GiB",
                )
                assert not denied.get("actionPlan") and not studio.active
                assert (
                    "项目查询" in denied["actionError"] and "人工批量试算" in denied["actionError"]
                )
                assert denied["answer"] == "未生成试算确认卡。请重新查询执行方式建议，再生成预览。"
                assert original_read(path) == archived
            studio.post("chat-mcp", {**binding, "enabled": False, "grant": grant})
        summary = execution.recommend_execution(
            root, {**trial, "memory_bytes": gib, "detail": "summary"}
        )["action"]
        assert summary["id"] != low["action"]["id"]

        def preview(advice):
            intent = {
                "action": "calculation-batch",
                "fields": [
                    {"name": "workers", "value": "2"},
                    {"name": "recommendation", "value": json.dumps(advice)},
                ],
            }
            turn = _ask_result(
                studio,
                session,
                monkeypatch,
                intent,
                stage=4,
                message="Preview the guarded Python trial",
            )
            assert turn["answer"] == "Please check the scope"
            return turn["actionPlan"]

        first_card, second_card = preview(low["action"]), preview(summary)
        assert first_card["after"] == second_card["after"]
        assert second_card["status"] == "pending" and original_read(path) == archived
        assert preview(summary)["id"] == second_card["id"]
        _plan(studio, session, second_card, "confirm", confirmed=True)
        action_result = _job(studio, session, second_card)
        assert action_result["status"] == "done", action_result
        assert action_result["job"]["result"]["execution"] == original_read(path)["execution"]
        assert action_result["job"]["result"]["execution"]["recommendation"] == summary["id"]
        assert first_card["id"] != second_card["id"]
        assert workflow.load_workflow(root)[1] == manifest

    _reconcile_scalar_matrix(scalar_model, monkeypatch, selector, inspect_trial=exercise)
    assert observed == [10, 15, 10, 15]


def test_changes_use_registered_names_and_qualified_cells():
    assert execution._change_key("'Insurer''s Projection'!$A$2") == "insurer's projection!a2"
    assert execution._change_key("Insurer's Projection!A2") == "insurer's projection!a2"
    assert execution._change_key("Policy.rate") == "Policy.rate"
    assert execution._change_key("=LET(x,1,x)") is None
    assert execution._change_key("[Other.xlsx]Projection!A2") is None


def test_approved_discount_and_mortality_changes_have_different_reuse_evidence(tmp_path):
    discount, mortality = "Projection!A2", "Projection!A3"
    path = tmp_path / "design.json"
    design = {
        "ontology": {
            "inputs": {
                "discount": {"boundary_id": "discount_rate", "value": {"name": "DiscountRate"}},
                "mortality": {"boundary_id": "mortality_rate", "value": {"name": "MortalityRate"}},
            }
        },
        "design": {
            "tool_interface": {
                "objects": [
                    {"variable_id": "discount_rate", "logical_name": "Discount rate"},
                    {"variable_id": "mortality_rate", "logical_name": "Mortality rate"},
                ]
            }
        },
    }
    path.write_bytes(workflow.json_bytes(design))
    revision = {"artifact": {"json": path.name, "json_sha256": workflow.hash_file(path)}}
    plan = {
        "input_axes": {
            "discount": {"axes": "S", "axis_evidence": ["approved"]},
            "mortality": {"axes": "PS", "axis_evidence": ["approved"]},
            "derived_rates": {"axes": "S", "axis_evidence": ["approved"]},
        }
    }
    order = {"suggestion": "policy_first", "evidence": {"candidate_counts": {"P": 2, "S": 1}}}
    contract = {
        "mutable": {
            discount: {"variable_id": "discount_rate"},
            mortality: {"variable_id": "mortality_rate"},
        }
    }
    requests = [
        {
            "inputs": {discount: {"values": d}, mortality: {"values": m}},
            "external_data": {"derived_rates": {"values": [v]}},
        }
        for d, m, v in [(1, 1, 10), (2, 1, 20), (2, 2, 30)]
    ]
    discount_only, exists = execution._reuse_basis(
        root=tmp_path,
        revision=revision,
        order=order,
        plan=plan,
        requests=requests,
        contract=contract,
        changes=[discount],
    )
    assert (
        exists
        and discount_only["held_inputs"] == [mortality]
        and discount_only["held_axes"] == ["P"]
    )
    both, exists = execution._reuse_basis(
        tmp_path, revision, order, plan, requests, contract, [discount, mortality]
    )
    assert exists and both["held_inputs"] == [] and both["held_axes"] == []
    assert both["changed_axes"] == {discount: "S", mortality: "PS", "derived_rates": "S"}
    for aliases, expected in [
        (["DiscountRate"], discount_only),
        (["DiscountRate", "MortalityRate"], both),
        (["Discount rate", "Mortality rate"], both),
        (["discount_rate"], discount_only),
        (["discount_rate", "mortality_rate"], both),
        (["discount", "mortality"], both),
    ]:
        reuse, exists = execution._reuse_basis(
            tmp_path, revision, order, plan, requests, contract, aliases
        )
        assert exists and reuse == expected
    for rejected in ([mortality], ["Unknown rate"], [discount, "DiscountRate"]):
        _, exists = execution._reuse_basis(
            tmp_path, revision, order, plan, requests, contract, rejected
        )
        assert not exists

    design["design"]["tool_interface"]["objects"][1]["logical_name"] = "DiscountRate"
    path.write_bytes(workflow.json_bytes(design))
    revision["artifact"]["json_sha256"] = workflow.hash_file(path)
    _, exists = execution._reuse_basis(
        tmp_path, revision, order, plan, requests, contract, ["DiscountRate"]
    )
    assert not exists


def test_mcp_advertises_registered_fields_and_keeps_business_errors(order_workflow):  # noqa: F811
    pytest.importorskip("mcp")
    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.views import studio_codex

    root = order_workflow
    mcp = make_mcp(root.parent.parent, root.parent.name)

    async def check():
        tool = next(tool for tool in await mcp.list_tools() if tool.name == "recommend_execution")
        request = tool.inputSchema["properties"]["request"]
        assert request["type"] == "object" and request["additionalProperties"] is False
        assert request["properties"]["engine"]["enum"] == ["auto", "python", "gpu", "formualizer"]
        assert request["properties"]["purpose"]["enum"] == ["explain", "trial", "research"]
        assert request["properties"]["detail"]["enum"] == ["full", "summary"]
        assert request["properties"]["request_set"]["default"] == "approved"
        assert request["properties"]["memory_bytes"]["default"] is None
        assert tool.annotations.readOnlyHint
        for invalid in (
            {"engine": "python_cpu"},
            {"request_set": "approved_matrix"},
            {"workers": True},
            [],
        ):
            _, payload = await mcp.call_tool("recommend_execution", {"request": invalid})
            assert payload == execution.unavailable("invalid_request")

    asyncio.run(check())
    prompt = studio_codex._prompt({}, studio_codex._OUTPUT, excel_tools=True)
    example = '{"request":{"request_set":"approved","purpose":"trial","detail":"full","engine":"python","workers":2,"memory_bytes":1073741824}}'
    assert example in prompt and "formualizer" in prompt and "summary" in prompt


@pytest.mark.parametrize("kind", ["32-input", "utf8-maximum", "escaped-maximum"])
def test_conversation_transports_bounded_compact_trial_advice(kind):
    from excel_to_act.views import studio_action_plans, studio_codex

    if kind == "32-input":
        names = [
            f"Projection assumption {n:02d} regional rate and annual override input"
            for n in range(32)
        ]
    else:
        names = [f"{n:03d}" + "𠮷" * 125 for n in range(128)]
    request = execution._request({"purpose": "trial", "changes": names})
    advice = {"id": "a" * 64, "plan": "b" * 64, "request": request}
    value = json.dumps(advice, ensure_ascii=kind == "escaped-maximum", separators=(",", ":"))
    assert len(value.encode("utf-8")) > 2000

    def run(action, name, text):
        data = {"stages": [{}, {}, {}, {}], "actionPlans": {"available": {action: "Fixture"}}}

        def invoke(task, **kwargs):
            return {
                "answer": "Check this trial",
                "action": action,
                "inputs": [],
                "outputs": [],
                "fields": [{"name": name, "value": text}],
            }

        return studio_codex._conversation({}, data, 4, invoke)["actionIntent"]

    intent = run("calculation-batch", "recommendation", value)
    assert studio_action_plans._fields(intent)["recommendation"] == value

    too_large = "𠮷" * (64 * 1024 + 1)
    for action, name, text in [
        ("calculation-batch", "recommendation", too_large),
        ("calculation-batch", "workers", "1" * 2001),
        ("step4-generate", "recommendation", "1" * 2001),
    ]:
        with pytest.raises(ValueError, match="请核对改动字段和取值"):
            run(action, name, text)
        with pytest.raises(ValueError, match="请核对改动字段和取值"):
            studio_action_plans._fields({"id": action, "fields": {name: text}})


@pytest.mark.parametrize("failure", ["run_failed", "stale"])
def test_guarded_result_failures_keep_the_shared_contract(scalar_model, monkeypatch, failure):  # noqa: F811
    import sys

    from excel_to_act.steps import calculation_batch
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION
    from excel_to_act.views.studio_live import Studio
    from test_studio_action_plans import _ask_result, _job, _plan, _session

    if sys.platform not in ("win32", "linux"):
        pytest.skip("guarded trials require Windows or Linux")
    gib = 1024**3
    snapshot = {
        "version": BUDGET_VERSION,
        "unit": "bytes",
        "accounting": "fixture",
        "available_bytes": 4 * gib,
        "accounted_bytes": 128 * 1024**2,
        "granularity_bytes": 4096,
        "background_drop_bytes": 0,
        "limits": {},
    }
    monkeypatch.setattr(execution, "memory_snapshot", lambda: snapshot)
    _stub_matrix_excel(monkeypatch, "Result")

    def exercise(root):
        request = {"purpose": "trial", "workers": 2, "memory_bytes": gib}
        action = execution.recommend_execution(root, request)["action"]
        assert action
        manifest = root / workflow.MANIFEST_NAME
        original_manifest = manifest.read_bytes()
        before = {file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()}
        assert root / "calculation" / "batch.json" not in before
        invoke = calculation_batch._invoke
        calls = []

        def with_failure(folder, source, workers, *, guard=None):
            result = invoke(folder, source, workers, guard=guard)
            calls.append((workers, bool(guard)))
            if workers and failure == "run_failed":
                first, *remaining = result["hashes"]
                result["hashes"] = [("0" if first[0] != "0" else "1") + first[1:], *remaining]
            if workers and failure == "stale":
                workflow.record_decision(root, 4, "human", "approve", "Concurrent fixture review")
            return result

        def check_writes():
            after = {file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()}
            if failure == "stale":
                assert after.pop(manifest) != before[manifest]
                assert after == {
                    file: digest for file, digest in before.items() if file != manifest
                }
                workflow._atomic_write(manifest, original_manifest)
            else:
                assert after == before

        with monkeypatch.context() as patch:
            patch.setattr(calculation_batch, "_invoke", with_failure)
            legacy_text = (
                "differs from serial" if failure == "run_failed" else "changed during the CPU trial"
            )
            with pytest.raises(ValueError, match=legacy_text) as legacy:
                calculation_batch.run_batch_trial(root, 2)
            assert type(legacy.value) is ValueError
            check_writes()

            with pytest.raises(ValueError) as python:
                calculation_batch.run_batch_trial(root, 2, recommendation=action)
            check_writes()

            cli = CliRunner().invoke(
                app,
                [
                    "workflow",
                    "batch",
                    "--workflow",
                    str(root),
                    "--engine",
                    "python",
                    "--workers",
                    "2",
                    "--recommendation",
                    json.dumps(action),
                ],
            )
            assert cli.exit_code == 1, cli.output
            check_writes()

            studio = Studio(root.parent.parent, root.parent.name)
            session = _session(studio, root.parent.name)
            intent = {
                "action": "calculation-batch",
                "fields": [
                    {"name": "workers", "value": "2"},
                    {"name": "recommendation", "value": json.dumps(action)},
                ],
            }
            plan = _ask_result(studio, session, patch, intent, stage=4)["actionPlan"]
            assert plan["status"] == "pending"
            with pytest.raises(ValueError):
                _plan(studio, session, plan, "confirm")
            assert calls == [(0, False), (2, False), (0, True), (2, True), (0, True), (2, True)]
            _plan(studio, session, plan, "confirm", confirmed=True)
            confirmed = _job(studio, session, plan)
            assert confirmed["status"] == "error"
            job = studio.jobs[confirmed["job"]["id"]].state
            assert calls[-2:] == [(0, True), (2, True)] and len(calls) == 8
            check_writes()

        observed = {
            "python": getattr(python.value, "result", str(python.value)),
            "cli": json.loads(cli.output),
            "studio": job.get("result", job["error"]),
        }
        expected = execution.unavailable(failure)
        assert all(isinstance(result, dict) for result in observed.values()), observed
        for result in observed.values():
            if failure == "run_failed":
                assert result["resource"]["requested_memory_bytes"] == gib
                assert result == {**expected, "resource": result["resource"]}
            else:
                assert result == expected
        assert len({json.dumps(result, sort_keys=True) for result in observed.values()}) == 1
        assert confirmed["job"]["result"] == {
            name: expected[name] for name in ("reason_code", "reason", "reason_zh")
        }

    _reconcile_scalar_matrix(scalar_model, monkeypatch, "Result", inspect_trial=exercise)


def test_chromium_shows_the_shared_trial_refusal_in_both_languages(scalar_model, monkeypatch):  # noqa: F811
    import sys
    from unittest.mock import Mock

    from excel_to_act.steps import calculation_batch
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION
    from excel_to_act.views import studio_codex
    from test_studio_action_plans import _action_browser, _browser_ask

    if sys.platform not in ("win32", "linux"):
        pytest.skip("guarded trials require Windows or Linux")
    gib = 1024**3
    snapshot = {
        "version": BUDGET_VERSION,
        "unit": "bytes",
        "accounting": "fixture",
        "available_bytes": 4 * gib,
        "accounted_bytes": 128 * 1024**2,
        "granularity_bytes": 4096,
        "background_drop_bytes": 0,
        "limits": {},
    }
    monkeypatch.setattr(execution, "memory_snapshot", lambda: snapshot)
    _stub_matrix_excel(monkeypatch, "Result")

    def exercise(root):
        request = {"purpose": "trial", "memory_bytes": gib}
        advice = execution.recommend_execution(root, request)
        refusal = execution.unavailable("budget")
        path = root / "calculation" / "batch.json"
        assert not path.exists()
        fields = {"workers": "1", "recommendation": json.dumps(advice["action"])}
        with _action_browser(root, 4) as (page, expect):
            before = {file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()}
            with monkeypatch.context() as patch:
                original = studio_codex.run_codex
                claim = "The confirmation card is ready. Please confirm."

                def contradictory_answer(*args, **kwargs):
                    reply = original(*args, **kwargs)
                    return {**reply, "answer": claim}

                launch = Mock(side_effect=AssertionError("A refused preview started a trial"))
                patch.setattr(calculation_batch, "run_batch_trial", launch)
                patch.setattr(studio_codex, "run_codex", contradictory_answer)
                missing_zh = "受控试算预览需要当前执行建议。请启用项目查询后重新获取建议。第 5 步提供使用原设置的人工批量试算。"
                missing_en = (
                    "A guarded trial preview requires current execution advice. Enable project queries "
                    "and request fresh advice. Step 5 offers a manual batch trial with its usual settings."
                )
                invalid = execution.unavailable("invalid_request")
                for preview_fields, reason, reason_zh, error in (
                    (
                        {**fields, "recommendation": json.dumps({"id": advice["action"]["id"]})},
                        invalid["reason"],
                        invalid["reason_zh"],
                        {key: invalid[key] for key in ("reason_code", "reason", "reason_zh")},
                    ),
                    ({"workers": "1"}, missing_en, missing_zh, missing_zh),
                    ({"workers": "1", "recommendation": ""}, missing_en, missing_zh, missing_zh),
                ):
                    pane = _browser_ask(
                        page,
                        expect,
                        patch,
                        "calculation-batch",
                        "Prepare a trial under 1 GiB",
                        preview_fields,
                    )
                    expect(pane).to_be_hidden()
                    turn = page.locator("[data-conversation-request]").last
                    expect(turn.get_by_role("alert")).to_have_text(reason)
                    expect(turn).not_to_contain_text(claim)
                    expect(turn).to_contain_text("Query execution advice again")
                    page.locator("#studio-language").click()
                    expect(turn.get_by_role("alert")).to_have_text(reason_zh)
                    expect(turn).to_contain_text("请重新查询执行方式建议")
                    status = page.evaluate(
                        """async project => {
                          const request = [...document.querySelectorAll("[data-conversation-request]")].at(-1).dataset.conversationRequest;
                          return api("/api/conversation?" + new URLSearchParams({project, request, summary:"true"}));
                        }""",
                        root.parent.name,
                    )["turns"][0]
                    assert status["answer"] != claim and "actionPlan" not in status
                    assert status["actionError"] == error
                    launch.assert_not_called()
                    page.locator("#studio-language").click()
            assert {
                file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()
            } == before

            snapshot["available_bytes"] = 1
            query = execution.recommend_execution(root, request)
            shared = {key: query[key] for key in ("reason_code", "reason", "reason_zh")}
            assert shared["reason_code"] == "budget"
            before = {file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()}
            with monkeypatch.context() as patch:
                launch = Mock(side_effect=AssertionError("A refused preview started a trial"))
                patch.setattr(calculation_batch, "run_batch_trial", launch)
                pane = _browser_ask(
                    page, expect, patch, "calculation-batch", "Preview a trial under 1 GiB", fields
                )
                expect(pane).to_be_hidden()
                turn = page.locator("[data-conversation-request]").last
                expect(turn.get_by_role("alert")).to_have_text(shared["reason"])
                page.locator("#studio-language").click()
                expect(turn.get_by_role("alert")).to_have_text(shared["reason_zh"])
                status = page.evaluate(
                    """async project => {
                      const request = [...document.querySelectorAll("[data-conversation-request]")].at(-1).dataset.conversationRequest;
                      return api("/api/conversation?" + new URLSearchParams({project, request, summary:"true"}));
                    }""",
                    root.parent.name,
                )["turns"][0]
                assert status["actionError"] == shared and "actionPlan" not in status
                launch.assert_not_called()
            assert {
                file: workflow.hash_file(file) for file in root.rglob("*") if file.is_file()
            } == before

            snapshot["available_bytes"] = 4 * gib
            page.locator("#studio-language").click()
            pane = _browser_ask(
                page,
                expect,
                monkeypatch,
                "calculation-batch",
                "Prepare a trial under 1 GiB",
                fields,
            )
            expect(pane.locator('[data-plan-status="pending"]')).to_be_visible()
            snapshot["available_bytes"] = 1
            pane.get_by_role("button", name="Confirm and run").click()
            expect(pane.locator('[data-plan-status="error"]')).to_be_visible()
            expect(pane.get_by_role("alert")).to_have_text(refusal["reason"])
            page.locator("#studio-language").click()
            expect(pane.get_by_role("alert")).to_have_text(refusal["reason_zh"])
            result = page.evaluate(
                """project => JSON.parse(sessionStorage.getItem("studio.action.receipt." + project)).plan.job.result""",
                root.parent.name,
            )
            assert result == {key: refusal[key] for key in ("reason_code", "reason", "reason_zh")}
            assert not path.exists()
            snapshot["available_bytes"] = 4 * gib

    _reconcile_scalar_matrix(scalar_model, monkeypatch, "Result", inspect_trial=exercise)


def test_public_success_example_matches_the_advice_contract():
    import re

    path = (
        Path(__file__).resolve().parents[1] / "tools/research/issue162/recommendation-example.json"
    )
    raw = path.read_text(encoding="utf-8")
    advice = json.loads(raw)
    assert advice.keys() == execution.unavailable("estimated").keys()
    assert advice["schema_version"] == execution.SCHEMA
    assert advice["status"] == "suggested" and advice["decision"]["selected"] == execution.PYTHON
    assert all(execution._digest(value) for value in advice["binding"].values())
    assert advice["request"] == execution._request(advice["request"])
    assert advice["decision"]["task"]["binding"] == advice["binding"]
    assert advice["decision"]["task"]["request_set_digest"] == advice["binding"]["request_set"]
    assert advice["action"] == {
        "id": execution.constraint_digest(
            {
                "policy": execution.SCHEMA,
                "binding": advice["binding"],
                "request": advice["request"],
                "strategy": execution.PYTHON,
                "scope": advice["resource"]["guard_scope"],
            }
        ),
        "plan": advice["binding"]["plan"],
        "request": advice["request"],
    }
    assert (
        advice["request"]["memory_bytes"] == advice["resource"]["requested_memory_bytes"] == 1024**3
    )
    assert advice["resource"]["effective"]["basis"] == ["user"]
    assert advice["resource"]["effective"]["effective_bytes"] == advice["request"]["memory_bytes"]
    assert advice["limits"]["resources"] == "live_revalidation_required"
    assert not re.search(r'[A-Za-z]:[\\/]|\\\\|"\/(?:Users|home|tmp)/|file://', raw)


def test_chromium_shows_shared_advice_options_for_full_evidence(scalar_model, monkeypatch):  # noqa: F811
    import sys
    from excel_to_act.steps.step4.resource_budget import BUDGET_VERSION
    from test_studio_action_plans import _action_browser

    if sys.platform not in ("win32", "linux"):
        pytest.skip("guarded trials require Windows or Linux")
    gib = 1024**3
    snapshot = {
        "version": BUDGET_VERSION,
        "unit": "bytes",
        "accounting": "fixture",
        "available_bytes": 4 * gib,
        "accounted_bytes": 128 * 1024**2,
        "granularity_bytes": 4096,
        "background_drop_bytes": 0,
        "limits": {},
    }
    monkeypatch.setattr(execution, "memory_snapshot", lambda: snapshot)
    _stub_matrix_excel(monkeypatch, "Result")

    def exercise(root):
        with _action_browser(root, 4) as (page, expect):
            requests = []
            page.on(
                "request",
                lambda request: (
                    requests.append(request)
                    if request.url.endswith("/api/execution-advice")
                    else None
                ),
            )
            for index, (button, scopes) in enumerate(
                [
                    (
                        "Execution advice",
                        ("Formal workflow trial", "Explicit comparison", "Isolated research"),
                    ),
                    ("执行方式建议", ("正式流程工程试算", "显式对照", "隔离研究")),
                ]
            ):
                page.get_by_role("button", name=button).click()
                with page.expect_response(
                    lambda reply: reply.url.endswith("/api/execution-advice")
                ) as received:
                    page.locator("#execution-advice-form button.primary").click()
                reply = received.value.json()
                assert reply["request"]["engine"] == "auto" and reply["request"]["detail"] == "full"
                assert reply["action"] is None and len(requests) == index + 1
                report = page.locator("#execution-advice-result")
                expect(report.locator("button")).to_have_count(0)
                assert [option["id"] for option in reply["options"]] == [
                    execution.PYTHON,
                    "formualizer",
                    "research_cuda",
                ]
                for option, scope in zip(reply["options"], scopes, strict=True):
                    row = report.locator(f"[data-execution-option='{option['id']}']")
                    expect(row).to_contain_text(scope)
                    if code := option.get("reason_code"):
                        assert code == "detail_unavailable"
                        expect(row).to_contain_text(execution.REASONS[code][index])
                page.locator('#execution-advice-form [data-action="close"]').click()
                if index == 0:
                    page.locator("#studio-language").click()

    _reconcile_scalar_matrix(scalar_model, monkeypatch, "Result", inspect_trial=exercise)
