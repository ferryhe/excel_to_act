"""Real MCP transport, one sealed fixture per project, no live model calls."""

import asyncio
import json
from pathlib import Path
from subprocess import CompletedProcess
import sys
import tomllib
from urllib.parse import parse_qs, urlsplit

import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.calculation_plan import recommend_batch_order
from excel_to_act.views import studio, studio_codex, studio_drafts
from excel_to_act.views.studio_live import Studio
from test_batch_order import save_basis
from test_studio import studio_workflow  # noqa: F401
from test_studio_approvals import _project
from test_studio_live import request_body, wait

pytest.importorskip("mcp")
from mcp import ClientSession, StdioServerParameters  # noqa: E402
from mcp.server.fastmcp.exceptions import ToolError  # noqa: E402
from mcp.client.stdio import stdio_client  # noqa: E402
from excel_to_act.interfaces.mcp_server import make_mcp  # noqa: E402


@pytest.fixture
def project(studio_workflow):  # noqa: F811
    root, _, report, ontology = studio_workflow
    ontology["outputs"]["premium"]["start_cells"] = ["Model!B1"]
    workflow.append_stage_artifact(root, 3, "design.json", {**report, "ontology": ontology}, "Design example")
    return root


def test_mcp_stdio_read_only_and_verified_paging(project):
    save_basis(project, ["S", "ST", "P"])
    before = (project / "workflow.json").read_bytes()

    async def exercise():
        params = StdioServerParameters(command=sys.executable,
            args=["-m", "excel_to_act.interfaces.cli", "mcp", "--projects", str(project.parent.parent),
                  "--project", project.parent.name, "--studio-port", "8811"],
            env={"PYTHONPATH": str(Path(__file__).resolve().parents[1] / "src")})
        async with stdio_client(params) as pair, ClientSession(*pair) as session:
            await session.initialize()
            tools = (await session.list_tools()).tools
            assert {t.name for t in tools} == {
                "workflow_status",
                "read_stage_report",
                "inspect_workbook",
                "search_ontology",
                "trace_dependencies",
                "read_scenarios",
                "display_artifact",
                "read_reconciliation",
                "recommend_batch_order",
                "read_formula_capabilities",
                "recommend_execution",
            }
            assert all(t.annotations.readOnlyHint for t in tools)
            assert all("project" not in t.inputSchema["properties"] for t in tools)

            async def call(tool, **args):
                reply = await session.call_tool(tool, arguments=args)
                assert not reply.isError, reply.content
                return reply.structuredContent

            status = await call("workflow_status")
            expected = recommend_batch_order(project)
            assert expected["suggestion"] == "scenario_first"
            assert await call("recommend_batch_order") == expected
            assert len(status["stages"]) == 7 and status["reportsOnly"]
            assert [r["approval_stage"] for r in status["steps"]] == [1, 2, 3, None, 4, 5, 6, 7]
            assert (await session.call_tool("read_stage_report", {"stage": "calculation"})).isError
            assert "token" not in status and "messages" not in status
            page = await call("read_stage_report", stage=3, limit=6)
            assert page["text"] == "Design"
            assert (await call("read_stage_report", stage=3, expected_sha=page["sha256"], offset=6))["text"] == " example"
            assert (await call("read_stage_report", stage="boundary"))["text"] == "Pending boundaries"
            assert (await session.call_tool("read_stage_report", {"stage": 3, "expected_sha": "wrong"})).isError
            assert (await session.call_tool("read_stage_report", {"stage": 8})).isError
            assert (await session.call_tool("search_ontology", {"limit": 1000})).isError
            assert (await session.call_tool("read_scenarios", {"source": "draft"})).isError
            found = await call("search_ontology", query="GP", kind="output")
            key = found["items"][0]["key"]
            detail = await call("trace_dependencies", key=key)
            assert detail["object"]["sources"] == ["Model!B1"]
            link = urlsplit((await call("display_artifact", view="graph", key=key))["url"])
            assert link.netloc == "127.0.0.1:8811"
            query = parse_qs(link.query)
            assert query["key"] == [key] and query["manifest"] == [found["binding"]["manifest"]]
            assert (await session.call_tool("display_artifact", {"view": "submit"})).isError
            assert (await session.call_tool("display_artifact", {"view": "overview"})).isError
            report = workflow.current_revision(workflow.load_workflow(project)[1], 3)["artifact"]
            (project / report["md"]).write_text("tampered")
            assert (await session.call_tool("read_stage_report", {"stage": 3})).isError
            assert (await call("recommend_batch_order"))["reason_code"] == "stale"

    asyncio.run(exercise())
    assert before == (project / "workflow.json").read_bytes()
    assert not (project.parent / ".studio.sqlite3").exists()


def test_existing_mcp_reads_skip_batch_order_checks(project, monkeypatch):
    save_basis(project, ["P"])
    server = make_mcp(project.parent.parent, project.parent.name)

    def unexpected(*args, **kwargs):
        pytest.fail("existing report or status request checked batch-order inputs")

    monkeypatch.setattr(studio, "batch_order_upstream_current", unexpected)

    async def exercise():
        _, status = await server.call_tool("workflow_status", {})
        assert status["steps"][3]["status"] == "pass"
        _, report = await server.call_tool("read_stage_report", {"stage": 3})
        assert report["text"] == "Design example"
        _, order = await server.call_tool("recommend_batch_order", {})
        assert order["suggestion"] == "policy_first"

    asyncio.run(exercise())


def test_opt_in_suggestion_is_pending_and_bound_to_exact_revision(project):
    client = Studio(project.parent.parent, project.parent.name)
    data = client.page()
    before = (project / "workflow.json").read_bytes()
    server = make_mcp(client.projects, client.default, allow_proposals=True)
    args = dict(key="output:premium", source="Model!B1", definition="Gross premium", reason="Named result",
                manifest=data["live"]["manifest"], version=0, fingerprint=data["fingerprint"])

    def submit(**changes):
        return asyncio.run(server.call_tool("propose_definition", {**args, **changes}))

    with pytest.raises(ToolError, match="来源"):
        submit(source="Model!B2")
    with pytest.raises(ToolError, match="冲突"):
        submit(fingerprint="previous")
    assert client.page()["live"]["version"] == 0
    _, result = submit()
    assert result["status"] == "pending" and result["binding"]["version"] == 1
    with pytest.raises(ToolError, match="冲突"):
        submit()
    with pytest.raises(ToolError, match="已有待确认"):
        submit(version=1)
    packet = client.page()["live"]["draft"]
    assert not packet["log"] and packet["suggestions"][0]["changes"] == {"definition": "Gross premium"}
    assert "definition" not in studio_drafts.edited_design(data, packet)["targets"][0]
    assert (project / "workflow.json").read_bytes() == before


def test_chat_mcp_rechecks_granted_manifest_on_each_read(tmp_path):
    root = _project(tmp_path)
    manifest = root / workflow.MANIFEST_NAME
    server = make_mcp(tmp_path, "demo", expected_manifest=workflow.hash_file(manifest))
    asyncio.run(server.call_tool("workflow_status", {}))
    asyncio.run(server.call_tool("inspect_workbook", {}))
    workflow.record_decision(root, 1, "agent", "approve", "Synthetic independent review")
    for name in ("workflow_status", "inspect_workbook", "search_ontology", "recommend_batch_order"):
        with pytest.raises(ToolError, match="重新授权"):
            asyncio.run(server.call_tool(name, {}))


def test_mcp_reads_sealed_cells_without_running_excel(tmp_path):
    root = _project(tmp_path)
    server = make_mcp(tmp_path, "demo")
    _, status = asyncio.run(server.call_tool("workflow_status", {}))
    workbook = next(row for row in status["workspace"]["artifacts"] if row["view"] == "excel")
    _, manifest = workflow.load_workflow(root)
    source = manifest["source"]
    assert workbook == {"view": "excel", "stage": 1, "step": "step-1", "category": "workbook",
                        "path": Path(source["step1_source_copy_path"]).relative_to(root.parent).as_posix(),
                        "digest": source["workbook_sha256"], "state": "current"}
    assert next(row for row in Studio(tmp_path, "demo").page()["workspace"]["artifacts"]
                if row["view"] == "excel") == workbook
    _, display = asyncio.run(server.call_tool("display_artifact", {"view": "excel"}))
    assert display["artifact"] == workbook
    _, grid = asyncio.run(server.call_tool("inspect_workbook", {"sheet": "Model", "columns": 2, "rows": 1}))
    assert not grid["recalculated"] and grid["cells"][1]["formula"] == "=A1*2"
    assert grid["cells"][1]["names"] == ["Result"]
    with pytest.raises(ValueError):
        make_mcp(tmp_path, "../demo")
    Path(manifest["source"]["step1_source_copy_path"]).write_bytes(b"changed")
    with pytest.raises(ToolError, match="工作簿已变化"):
        asyncio.run(server.call_tool("inspect_workbook", {}))


@pytest.mark.parametrize(("port", "enabled"), [(None, False), (8822, False), (8822, True)])
def test_codex_stage_chat_mcp_is_scoped_and_opt_in(project, monkeypatch, port, enabled):
    client = Studio(project.parent.parent, project.parent.name)
    client.chat_mcp_port = port
    commands = []

    def run(command, **options):
        commands.append(command)
        output = Path(command[command.index("--output-last-message") + 1])
        output.write_text(json.dumps(dict(action="answer", answer="OK", instruction="", inputs=[], outputs=[])))
        return CompletedProcess(command, 0, stderr=b"")

    monkeypatch.setattr(studio_codex, "_executable", lambda: "fake")
    monkeypatch.setattr(studio_codex.subprocess, "run", run)
    page = client.page()
    assert page["live"]["chatMcp"] == bool(port)
    assert "token" not in page["live"]
    body = request_body(page, mode="chat", message="check", stage=1, conversation=True, useMcp=enabled)
    forged = wait(client, client.post("agent", {**body, "useMcp": True}))
    assert forged["status"] == "error" and "未授权" in forged["error"] and not commands
    if enabled:
        with pytest.raises(ValueError, match="工作流"):
            client.post("chat-mcp", {**body, "enabled": True, "manifest": "outdated"})
        body["mcpGrant"] = client.post("chat-mcp", {**body, "enabled": True})["grant"]
    result = wait(client, client.post("agent", body))
    assert result["status"] == "done", result
    config = [c for c in commands[0] if c.startswith("mcp_servers.")]
    assert len(config) == int(bool(port) and enabled)
    if port and enabled:
        args = tomllib.loads(config[0])["mcp_servers"]["excel_to_act"]["args"]
        assert args[args.index("--project") + 1] == project.parent.name
        assert args[args.index("--projects") + 1] == str(project.parent.parent)
        assert args[args.index("--expected-manifest") + 1] == body["manifest"]
        assert "--allow-proposals" not in args
        client.post("chat-mcp", {**body, "enabled": False, "grant": body["mcpGrant"]})
        denied = wait(client, client.post("agent", body))
        assert denied["status"] == "error" and "未授权" in denied["error"] and len(commands) == 1
    assert "--ignore-user-config" in commands[0] and "read-only" in commands[0]


def test_proposal_during_independent_review_preserves_both_records(project, monkeypatch):
    _, manifest = workflow.load_workflow(project)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(project, manifest)
    for stage in (1, 2):
        workflow.append_stage_artifact(project, stage, "test.json", {"status": "pass"}, "Ready")
        for role in ("agent", "human"):
            workflow.record_decision(project, stage, role, "approve", "Synthetic test")
    studio = Studio(project.parent.parent, project.parent.name)
    server = make_mcp(studio.projects, studio.default, allow_proposals=True)
    data = studio.page()

    def review(context, mode, message, keys, history, stage, log):
        assert mode == "stage-review"
        args = request_body(data, key="output:premium", source="Model!B1",
                            definition="Pending", reason="Named result")
        args.pop("project")
        asyncio.run(server.call_tool("propose_definition", args))
        return {"answer": "Independent review", "decision": "approve", "suggestions": []}

    monkeypatch.setattr(studio_codex, "run_codex", review)
    result = wait(studio, studio.post("agent", request_body(data, mode="stage-review", stage=3)))
    assert result["status"] == "done", result
    after = studio.page()
    assert after["live"]["draft"]["suggestions"][0]["changes"] == {"definition": "Pending"}
    assert after["live"]["messages"][-1]["content"] == "Independent review"
    assert after["stages"][2]["agent"]["decision"] == "approve"
    assert after["stages"][2]["guide"]["approve"] and not after["stages"][2].get("human")
