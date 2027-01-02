"""CLI entrypoint for Phase 1 workflows."""

from __future__ import annotations

from pathlib import Path
import json
from importlib.resources import files
import re

import typer

from excel_to_act.orchestrator.phase1 import Phase1Orchestrator
from excel_to_act.ingest.control_artifacts import ARTIFACT_FILES, build_single_control_artifact, clear_declared_vba_sources, evaluate_control_output, vba_handoff_markdown
from excel_to_act.schemas import VbaHandoff
from excel_to_act.steps.step2.workflow import build_index, execute_tool as execute_step2_tool, validate_saved_index
from excel_to_act.steps.step2.tools import tool_catalog as step2_tool_catalog
from excel_to_act.steps.step2.prepare import prepare as prepare_step2
from excel_to_act.steps.step2.query import QueryFailure, query as query_step2, validate_evidence_packet
from excel_to_act.steps.step2.trace import trace as trace_step2
from excel_to_act.steps.step3 import build_dependencies, build_fields, build_plan, prepare_analysis, query as step3_query, trace as step3_trace, validate_analysis
from excel_to_act.steps.step3.tools import tool_catalog as step3_tool_catalog
from excel_to_act.steps.step3.semantic import (
    build_case_semantic_plan, build_semantic_plan, validate_case_semantic_plan,
    validate_semantic_plan,
)
from excel_to_act.steps.step3.profiling import (
    build_source_candidate_trace,
    profile_source_candidates,
    profile_exact_case,
    profile_source_families,
)
from excel_to_act.steps.step3.input_boundary import create_input_boundary
from excel_to_act.steps.step3.drafts import draft_input_catalog, draft_semantic_map
from excel_to_act.steps.step3.exact_cases import produce_exact_cases
from excel_to_act.steps.step3.tools.interface import export_tool_interface
from excel_to_act.steps.conversion_workflow import load_workflow, record_decision, workflow_origin, workflow_status
from excel_to_act.steps.step1.checkpoint import create_checkpoint as create_step1_checkpoint
from excel_to_act.steps.step2.checkpoint import create_checkpoint as create_step2_checkpoint
from excel_to_act.steps.step3.design import create_design_report
from excel_to_act.steps.step4 import (
    capture_external_inputs, create_implementation_plan, discover_active_trace, generate_model,
)
from excel_to_act.steps.step5 import capture_oracle, finalize_cases, reconcile, run_variations, validate_generated
from excel_to_act.steps.step5.tools import tool_catalog as step5_tool_catalog
from excel_to_act.steps.step6.tools import tool_catalog as step6_tool_catalog
from excel_to_act.steps.seven_stage import bind_native_comparison, create_attached_workflow, create_candidate, deliver, revoke_delivery
from excel_to_act.steps.step7 import create_conversion_report as create_step7_report
from excel_to_act.steps.step7.tools import tool_catalog as step7_tool_catalog
from excel_to_act.steps.step4.tools import tool_catalog as step4_tool_catalog
from excel_to_act.steps.step1.workflow import agent_definition, auto_recover, convert_directory, execute_tool, finalize_run
from excel_to_act.steps.step1.tools import tool_catalog
from excel_to_act.schemas import WorkbookView
from excel_to_act.views import compile_views, serialize_views, validate_agent_output

app = typer.Typer(help="Excel to actuarial model decomposition toolkit")
step1_app = typer.Typer(help="Human Step1 raw-directory conversion and checked handoff")
checkbox_app = typer.Typer(help="Identify, convert, and evaluate worksheet checkbox bindings")
activex_app = typer.Typer(help="Identify, convert, and evaluate ActiveX event declarations")
vba_app = typer.Typer(help="Identify, export, and evaluate VBA source handoff")
step2_app = typer.Typer(help="Index Step 1 handoffs for downstream agents")
step3_app = typer.Typer(help="Build static Step 3 analysis and design evidence")
step4_app = typer.Typer(help="Generate standalone models from an approved Step 3 design")
step5_app = typer.Typer(help="Validate generated Python and reconcile it with native Excel")
step6_app = typer.Typer(help="Prepare, review, and internally deliver a bound tool package")
step7_app = typer.Typer(help="Write the final report from accepted delivery evidence")
workflow_app = typer.Typer(help="Review and track seven conversion checkpoints")
views_app = typer.Typer(help="Compile deterministic source-addressable workbook views")
app.add_typer(step1_app, name="step1")
step1_app.add_typer(checkbox_app, name="checkbox")
step1_app.add_typer(activex_app, name="activex")
step1_app.add_typer(vba_app, name="vba")
app.add_typer(step2_app, name="step2")
app.add_typer(step3_app, name="step3")
app.add_typer(step4_app, name="step4")
app.add_typer(step5_app, name="step5")
app.add_typer(step6_app, name="step6")
app.add_typer(step7_app, name="step7")
app.add_typer(workflow_app, name="workflow")
app.add_typer(views_app, name="views")


@app.callback()
def main() -> None:
    """Excel to actuarial model decomposition toolkit."""


@app.command("capabilities")
def formula_capabilities(
    workbook: Path = typer.Argument(..., help="Local .xlsx/.xlsm workbook"),
    target: list[str] = typer.Option(None, "--target", help="Repeat for each qualified output cell"),
    selector: str | None = typer.Option(None, "--selector", help="Qualified numeric selector cell"),
    lower: str | None = typer.Option(None, "--selector-min", help="Inclusive integer lower selector bound"),
    upper: str | None = typer.Option(None, "--selector-max", help="Inclusive integer upper selector bound"),
) -> None:
    """Print a read-only JSON report of workbook formula support and gaps."""
    from excel_to_act.report.capabilities import capability_report

    try:
        if (lower is None) != (upper is None):
            raise ValueError("Provide both selector bounds together.")
        bounds = None
        if lower is not None and upper is not None:
            if not all(re.fullmatch(r"[+-]?[0-9]+", value) for value in (lower, upper)):
                raise ValueError("Selector bounds must be integer text, such as 1 or 30000.")
            bounds = (int(lower), int(upper))
        _emit_json(capability_report(workbook, targets=target, selector=selector, bounds=bounds))
    except ValueError as exc:
        raise typer.BadParameter(str(exc)) from exc


@app.command()
def inspect(
    workbook: Path = typer.Argument(..., help=".xlsx/.xlsm workbook to inspect"),
    out: Path = typer.Option(Path("artifacts"), "--out", "-o", help="Output directory for Phase 1 JSON artifacts"),
) -> None:
    """Inspect a workbook and produce Phase 1 artifacts."""

    metadata = Phase1Orchestrator().run(workbook, out)
    typer.echo(f"Wrote Phase 1 artifacts to {out}")
    typer.echo(f"Run ID: {metadata.run_id}")
    status = metadata.completeness_status or "unknown"
    handoff = next((a.path for a in metadata.artifacts if a.name == "handoff.md"), None)
    if handoff:
        typer.echo(f"Handoff: {handoff}")
    typer.echo(f"Completeness: {status}")
    if status == "fail":
        completeness = next((a.path for a in metadata.artifacts if a.name == "completeness.json"), "completeness.json")
        try:
            blockers = json.loads(Path(completeness).read_text(encoding="utf-8")).get("blocking_reasons", [])
            reason = blockers[0] if blockers else "Input could not be read or the output is incomplete."
        except (OSError, ValueError, IndexError, TypeError):
            reason = "Input could not be read or the output is incomplete."
        typer.echo(f"Reason: {reason}", err=True)
        typer.echo(f"Diagnostic: {completeness}", err=True)
        raise typer.Exit(code=1)


def _emit_json(result: dict) -> None:
    typer.echo(json.dumps(result, ensure_ascii=False, indent=2, default=str))


def _control_models(kind: str, workbook: Path):
    return build_single_control_artifact(kind, workbook)


def _control_identify(kind: str, workbook: Path) -> None:
    artifact, _sources = _control_models(kind, workbook)
    _emit_json(artifact.model_dump(mode="json"))


def _control_convert(kind: str, workbook: Path, out: Path, dry_run: bool) -> None:
    artifact, sources = _control_models(kind, workbook)
    artifact_name = ARTIFACT_FILES[kind]
    outputs = [artifact_name]
    if kind == "vba":
        outputs.extend(sorted(sources))
        outputs.append("vba_handoff.md")
    plan = {"tool": f"step1.{kind}.convert", "status": artifact.status, "dry_run": dry_run, "workbook": str(workbook.expanduser().resolve()), "output": str(out.expanduser().resolve()), "records": len(getattr(artifact, "bindings", getattr(artifact, "controls", getattr(artifact, "modules", [])))), "files": outputs, "diagnostics": artifact.diagnostics}
    if not dry_run:
        out = out.expanduser().resolve()
        out.mkdir(parents=True, exist_ok=True)
        if kind == "vba":
            previous = None
            try:
                previous = VbaHandoff.model_validate_json((out / artifact_name).read_bytes())
            except (OSError, ValueError):
                pass
            clear_declared_vba_sources(out, previous)
        (out / artifact_name).write_bytes((json.dumps(artifact.model_dump(mode="json"), ensure_ascii=False, indent=2, sort_keys=True) + "\n").encode("utf-8"))
        for relative, content in sources.items():
            path = out / relative
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(content)
        if kind == "vba":
            (out / "vba_handoff.md").write_bytes(vba_handoff_markdown(artifact).encode("utf-8"))
        plan["written"] = True
    _emit_json(plan)


def _control_evaluate(kind: str, workbook: Path, out: Path) -> None:
    result = evaluate_control_output(kind, workbook, out)
    _emit_json(result)
    if result["status"] == "fail":
        raise typer.Exit(code=1)


@step2_app.command("agent")
def step2_agent() -> None:
    """Print the packaged Step 2 host-agent contract."""

    typer.echo(files("excel_to_act.steps.step2").joinpath("agent.md").read_text(encoding="utf-8"))


@step1_app.command("report")
def step1_report(
    run: Path = typer.Option(..., "--run", exists=True, file_okay=False, readable=True,
                             help="Finalized Step 1 per-source run directory"),
    out: Path = typer.Option(..., "--out", help="New native eight-step workflow directory"),
) -> None:
    """Create the first reviewable checkpoint in a native eight-step workflow."""
    result = create_step1_checkpoint(run, out)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step2_app.command("tools")
def step2_tools() -> None:
    """Print the initial machine-readable Step 2 action catalogue."""

    _emit_json(step2_tool_catalog())


@step2_app.command("prepare")
def step2_prepare(
    index: Path = typer.Option(..., "--index", help="Validated native Step 2 index.json"),
    step1_root: Path = typer.Option(..., "--step1-root", help="Step 1 output root for resolving indexed artifacts"),
    out: Path = typer.Option(..., "--out", help="Reading package output directory"),
    scope: Path | None = typer.Option(None, "--scope", help="Source/run-bound analysis.scope.v1 JSON"),
    resume: bool = typer.Option(False, "--resume", help="Reuse a matching package after verifying every saved output hash"),
    dry_run: bool = typer.Option(False, "--dry-run", help="Report capabilities and planned files without writing"),
) -> None:
    """Prepare validated Step 1 and Step 2 artifacts for progressive reading."""
    result = prepare_step2(index, step1_root, out, scope_path=scope, resume=resume, dry_run=dry_run)
    _emit_json(result)
    if result["status"] == "blocked":
        raise typer.Exit(code=1)


@step2_app.command("query")
def step2_query(
    manifest: Path = typer.Option(..., "--manifest", exists=True, dir_okay=False, readable=True, help="#30 prepared reading manifest.json"),
    source_id: str = typer.Option(..., "--source-id", help="Exact source ID from the manifest; never inferred"),
    kind: str = typer.Option(..., "--kind", help="overview, sheet, cell, range, name, control, vba, or feature"),
    target: str | None = typer.Option(None, "--target", help="Cell, name, control, module, feature, or sheet target"),
    sheet: str | None = typer.Option(None, "--sheet", help="Worksheet context for a selector"),
    range_address: str | None = typer.Option(None, "--range", help="A1 range for a range query"),
    budget: int = typer.Option(1200, "--budget", min=1, help="Estimated token budget; records are never split"),
    cursor: str | None = typer.Option(None, "--cursor", help="Continue the same source-bound selector page"),
    out: Path | None = typer.Option(None, "--out", help="Optional evidence packet path"),
) -> None:
    """Read a bounded page from a prepared Step 2 evidence package."""
    try:
        result = query_step2(manifest, source_id, kind, target=target, sheet=sheet,
                             address=range_address, budget=budget, cursor=cursor)
    except QueryFailure as exc:
        _emit_json({"tool": "step2.query", "status": exc.status, "diagnostics": [exc.diagnostic]})
        raise typer.Exit(code=1) from exc
    if out is not None:
        out = out.expanduser().resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    _emit_json(result)
    if result.get("status") in {"integrity_failed", "unavailable", "unsupported", "not_found", "needs_selection", "out_of_scope", "needs_scope_resolution", "oversized"}:
        raise typer.Exit(code=1)


@step2_app.command("trace")
def step2_trace(
    manifest: Path = typer.Option(..., "--manifest", exists=True, dir_okay=False, readable=True),
    source_id: str = typer.Option(..., "--source-id", help="Exact manifest source ID; required"),
    kind: str = typer.Option(..., "--kind", help="cell, range, or name"),
    target: str = typer.Option(..., "--target", help="A1 cell/range or defined name"),
    direction: str = typer.Option(..., "--direction", help="upstream dependencies, downstream consumers, or both"),
    sheet: str | None = typer.Option(None, "--sheet", help="Worksheet or name scope"),
    max_depth: int = typer.Option(8, "--max-depth", help="Depth bound (0..100)"),
    max_nodes: int = typer.Option(100, "--max-nodes", help="Node bound (1..10000)"),
    max_edges: int = typer.Option(200, "--max-edges", help="Edge bound (1..20000)"),
    out: Path | None = typer.Option(None, "--out", help="Optional evidence packet path"),
) -> None:
    """Trace a bounded static dependency path using a prepared graph and source records."""
    try:
        result = trace_step2(manifest, source_id, kind, target, sheet=sheet, direction=direction,
                             max_depth=max_depth, max_nodes=max_nodes, max_edges=max_edges)
        if out is not None:
            out = out.expanduser().resolve()
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except (QueryFailure, OSError) as exc:
        diagnostic = exc.diagnostic if isinstance(exc, QueryFailure) else {"code": "trace_write_failed", "severity": "error", "message": str(exc)}
        _emit_json({"tool": "step2.trace", "status": exc.status if isinstance(exc, QueryFailure) else "unavailable", "diagnostics": [diagnostic]})
        raise typer.Exit(code=1) from exc
    _emit_json(result)
    if result["status"] == "needs_selection":
        raise typer.Exit(code=1)


@step2_app.command("index")
def step2_index(
    handoff: Path = typer.Option(..., "--handoff", help="Step 1 source or batch handoff JSON"),
    step1_root: Path = typer.Option(..., "--step1-root", help="Step 1 output root for resolving handoff and artifact paths"),
    out: Path = typer.Option(Path("output/step2_index"), "--out", "-o", help="Step 2 index output directory"),
    resume: bool = typer.Option(False, "--resume", help="Reuse validated entries with unchanged inputs and saved outputs"),
) -> None:
    """Build a deterministic index from a current Step 1 handoff."""

    result = build_index(handoff, step1_root, out, resume=resume)
    _emit_json(result)
    if result["status"] == "blocked":
        raise typer.Exit(code=1)


@step2_app.command("report")
def step2_report(
    index: Path = typer.Option(..., "--index", exists=True, dir_okay=False, readable=True,
                               help="Saved Step 2 index.json"),
    step1_root: Path = typer.Option(..., "--step1-root", exists=True, file_okay=False, readable=True,
                                    help="Step 1 output root for validating index references"),
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False,
                                  help="Workflow directory containing the approved Step 1 checkpoint"),
    source_id: str | None = typer.Option(None, "--source-id", help="Select one eligible indexed source"),
) -> None:
    """Create the approved-source Step 2 index checkpoint without rewriting it."""
    _reject_upstream_write(workflow)
    result = create_step2_checkpoint(index, step1_root, workflow, source_id=source_id)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@workflow_app.command("status")
def workflow_status_command(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
) -> None:
    """Show stage artifact freshness, decisions, and the next permitted stage."""
    try:
        _emit_json(workflow_status(workflow))
    except Exception as exc:
        _emit_json({"schema_version": "conversion.workflow_status.v1", "status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("calculate")
def workflow_calculate(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
) -> None:
    """Classify calculations and save the derived ontology and optimization candidates for Step 5."""
    from excel_to_act.steps.calculation_plan import calculate

    try:
        _emit_json(calculate(workflow))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("recommend-order")
def workflow_recommend_order(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
) -> None:
    """Recommend a batch grouping from current Step 4 evidence."""
    from excel_to_act.steps.calculation_plan import recommend_batch_order

    result = recommend_batch_order(workflow)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@workflow_app.command("recommend-execution")
def workflow_recommend_execution(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    request: str = typer.Option("{}", "--request", help="Structured Step 5 request as JSON"),
) -> None:
    """Recommend an execution method from the current approved project, without running it."""
    from excel_to_act.steps.calculation_execution import recommend_execution

    try:
        payload = json.loads(request)
    except ValueError:
        payload = None
    result = recommend_execution(workflow, payload)
    _emit_json(result)
    if result["status"] != "suggested":
        raise typer.Exit(code=1)


@workflow_app.command("batch")
def workflow_batch(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    workers: int = typer.Option(1, "--workers", min=1, max=4),
    engine: str = typer.Option(
        "python", "--engine", help="python or formualizer (opt-in numeric results)"
    ),
    recommendation: str | None = typer.Option(
        None, "--recommendation", help="Revalidate the advice action JSON"
    ),
) -> None:
    """Run an approved Python CPU trial or a verified Formualizer numerical batch."""
    from excel_to_act.steps.calculation_batch import BatchTrialBlocked

    try:
        if recommendation is not None:
            from excel_to_act.steps.calculation_execution import unavailable

            if engine != "python":
                raise BatchTrialBlocked(
                    unavailable(
                        "explicit_comparison" if engine == "formualizer" else "invalid_request"
                    )
                )
            try:
                advice = json.loads(recommendation)
            except ValueError:
                advice = None
            if not isinstance(advice, dict):
                raise BatchTrialBlocked(unavailable("invalid_request"))
        if engine == "formualizer":
            from excel_to_act.steps.formualizer_batch import run_formualizer_batch

            if workers != 1:
                raise ValueError("--workers applies only to the Python CPU trial")
            result = run_formualizer_batch(workflow)
        elif engine == "python":
            from excel_to_act.steps.calculation_batch import run_batch_trial

            result = (
                run_batch_trial(workflow, workers, recommendation=advice)
                if recommendation is not None
                else run_batch_trial(workflow, workers)
            )
        else:
            raise ValueError("Choose --engine python or --engine formualizer")
        _emit_json(result)
        if result["status"] != "pass":
            raise typer.Exit(code=1)
    except BatchTrialBlocked as exc:
        _emit_json(exc.result)
        raise typer.Exit(code=1) from exc
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("attach")
def workflow_attach(
    parent: Path = typer.Option(..., "--parent", exists=True, file_okay=False,
                                help="Production conversion.workflow.v1 parent with approved Stages 1–5"),
    out: Path = typer.Option(..., "--out", help="New separate seven-stage workflow root"),
    comparison: Path = typer.Option(..., "--comparison", exists=True, dir_okay=False,
                                    help="Approved current native comparison JSON"),
    comparison_sha256: str = typer.Option(..., "--comparison-sha256",
                                          help="Separately verified exact comparison SHA-256"),
) -> None:
    """Attach approved parent Stages 1–5 and a separately verified native comparison."""
    try:
        _emit_json(create_attached_workflow(out, parent, comparison, comparison_sha256))
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("bind-comparison")
def workflow_bind_comparison(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    comparison: Path = typer.Option(..., "--comparison", exists=True, dir_okay=False),
    comparison_sha256: str = typer.Option(..., "--comparison-sha256",
                                          help="Separately verified exact current comparison SHA-256"),
) -> None:
    """Bind a native Step 5 lineage to its independently verified comparison."""
    try:
        _emit_json(bind_native_comparison(workflow, comparison, comparison_sha256))
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


def _require_v2_write(workflow: Path) -> None:
    if load_workflow(workflow)[1]["schema_version"] != "conversion.workflow.v2":
        raise ValueError("this parent workflow is read-only; use workflow attach for a separate seven-stage root")


def _reject_upstream_write(workflow: Path) -> None:
    origin = workflow_origin(load_workflow(workflow)[1])
    if origin == "native":
        return
    raise typer.BadParameter(
        "parent Stages 1–5 are read-only in this CLI" if origin == "legacy"
        else "inherited Stages 1–5 are read-only in an attached seven-stage workflow"
    )


@workflow_app.command("delegate")
def workflow_delegate(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    authorization: Path = typer.Option(..., "--authorization", help="Human-authored workflow-bound delegation JSON"),
) -> None:
    """TypeSafe delegation is disabled; use Agent and actual-human review."""
    try:
        _require_v2_write(workflow)
        raise ValueError("TypeSafe delegation is disabled; use Agent and actual-human review")
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("typesafe")
def workflow_typesafe(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    stage: int = typer.Option(..., "--stage", min=3, max=7),
    request: Path = typer.Option(..., "--request", exists=True, dir_okay=False,
                                 help="Current-artifact-bound TypeSafe Choice request JSON"),
) -> None:
    """Live TypeSafe review is disabled; use Agent and actual-human review."""
    try:
        _require_v2_write(workflow)
        raise ValueError("live TypeSafe review is disabled; use Agent and actual-human review")
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("confirm")
def workflow_confirm(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    stage: int = typer.Option(..., "--stage", min=1, max=7),
    reviewer: str = typer.Option(..., "--reviewer", help="agent, human with an explicit response, or delegate with authorization evidence"),
    decision: str = typer.Option(..., "--decision", help="approve; use workflow reject for rejection"),
    message: str = typer.Option(..., "--message", help="Review evidence or the user's explicit response"),
    return_to: int | None = typer.Option(None, "--return-to", min=1, max=7,
                                         help="Required when rejecting; stage to revise"),
    evidence: Path | None = typer.Option(None, "--evidence", help="Authorization JSON required for delegated approval"),
) -> None:
    """Record a review receipt for the exact current stage artifact."""
    try:
        _require_v2_write(workflow)
        result = record_decision(workflow, stage, reviewer, decision, message,
                                 return_to=return_to, evidence_path=evidence)
        _emit_json({"status": "pass", "receipt": result, "workflow_status": workflow_status(workflow)})
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@workflow_app.command("reject")
def workflow_reject(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    stage: int = typer.Option(..., "--stage", min=1, max=7),
    reviewer: str = typer.Option(..., "--reviewer", help="agent or human; human requires an explicit response"),
    return_to: int = typer.Option(..., "--return-to", min=1, max=7),
    message: str = typer.Option(..., "--message", help="Evidence-backed reason or explicit user response"),
    evidence: Path | None = typer.Option(None, "--evidence", hidden=True),
) -> None:
    """Reject the current artifact and record the required revision stage."""
    try:
        _require_v2_write(workflow)
        result = record_decision(workflow, stage, reviewer, "reject", message,
                                 return_to=return_to, evidence_path=evidence)
        _emit_json({"status": "pass", "receipt": result, "workflow_status": workflow_status(workflow)})
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step2_app.command("validate")
def step2_validate(
    index: Path = typer.Option(..., "--index", help="Saved Step 2 index.json to validate"),
    step1_root: Path = typer.Option(..., "--step1-root", help="Step 1 output root for resolving referenced paths"),
) -> None:
    """Validate a saved Step 2 index and its referenced Step 1 artifacts."""

    result = validate_saved_index(index, step1_root)
    _emit_json(result)
    if result["status"] == "blocked":
        raise typer.Exit(code=1)


@step2_app.command("tool")
def step2_tool(
    name: str = typer.Argument(..., help="One name from step2 tools"),
    step1_root: Path = typer.Option(..., "--step1-root"),
    handoff: Path | None = typer.Option(None, "--handoff"),
    index: Path | None = typer.Option(None, "--index"),
    out: Path = typer.Option(Path("output/step2_index"), "--out", "-o"),
    resume: bool = typer.Option(False, "--resume"),
) -> None:
    """Dispatch exactly one selected Step 2 action."""
    result = execute_step2_tool(name, step1_root=step1_root, handoff_path=handoff,
                               index_path=index, out_dir=out, resume=resume)
    _emit_json(result)
    if result["status"] == "blocked":
        raise typer.Exit(code=1)


@step3_app.command("agent")
def step3_agent() -> None:
    """Print the packaged result-driven Step 3 host-agent contract."""

    typer.echo(files("excel_to_act.steps.step3").joinpath("agent.md").read_text(encoding="utf-8"))


@step3_app.command("tools")
def step3_tools() -> None:
    """Print the Step 3 command catalogue and static-analysis limits."""

    _emit_json(step3_tool_catalog())


@step3_app.command("recommend-inputs")
def step3_recommend_inputs(
    workbook: Path = typer.Option(..., "--workbook", exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out", "-o", help="New evidence directory"),
    target: str = typer.Option("", "--target", help="Explicit scalar formula name or Sheet!A1. Default: discover one."),
    goal: str = typer.Option("", "--goal", help="Optional business scope"),
    language: str = typer.Option("en", "--language", help="en or zh-CN"),
) -> None:
    """Independently discover, classify and test inputs with Codex and desktop Excel. No workflow writes."""
    from excel_to_act.steps.conversion_workflow import hash_file
    from excel_to_act.views.studio_inputs import recommend

    if workbook.suffix.lower() not in (".xlsx", ".xlsm") or language not in ("en", "zh-CN"):
        raise typer.BadParameter("Use .xlsx or .xlsm and --language en or zh-CN.")
    try:
        out.mkdir(parents=True, exist_ok=False)
    except FileExistsError as exc:
        raise typer.BadParameter("--out requires a new directory.") from exc
    try:
        result = recommend(workbook.resolve(), hash_file(workbook), [target] if target else [], goal,
                           language, lambda text: typer.echo(text, err=True), out=out, origin="cli")
    except (ValueError, OSError, RuntimeError) as exc:
        _emit_json({"status": "blocked", "error": str(exc), "out": out})
        raise typer.Exit(code=1) from exc
    _emit_json({"status": "pass", "targets": result["targets"], "baseline": result["baseline"],
                "recommended": [i["address"] for i in result["fields"] if i["recommended"]],
                "report": out / "report.md", "evidence": out / "recommendation.json"})


@step3_app.command("prepare")
def step3_prepare(
    index: Path = typer.Option(..., "--index", help="Pass-validated Step 2 index.json"),
    step1_root: Path = typer.Option(..., "--step1-root", help="Step 1 artifact root recorded in the index"),
    out: Path = typer.Option(..., "--out", "-o", help="Step 3 analysis directory"),
    source_id: str | None = typer.Option(None, "--source-id", help="Select one eligible source from a multi-source index"),
    scope: Path | None = typer.Option(None, "--scope", help="Optional source-bound analysis_scope.json"),
    workflow: Path | None = typer.Option(None, "--workflow", help="Bind this analysis to a reviewed workflow and require an input boundary before semantic design"),
) -> None:
    """Validate Step 2 and bind one source, optional scope, and optional workflow."""
    if workflow is not None:
        _reject_upstream_write(workflow)

    result = prepare_analysis(index, step1_root, out, source_id=source_id, scope_path=scope,
                              workflow_path=workflow)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("draft-catalog")
def step3_draft_catalog(
    analysis: Path = typer.Option(..., "--analysis", exists=True, file_okay=False),
    targets: Path = typer.Option(..., "--targets", exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out", "-o"),
) -> None:
    """Draft editable source objects for an exact target selection."""
    result = draft_input_catalog(analysis, targets, out)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("draft-semantic-map")
def step3_draft_semantic_map(
    analysis: Path = typer.Option(..., "--analysis", exists=True, file_okay=False),
    source_trace: Path = typer.Option(..., "--source-trace", exists=True, dir_okay=False, readable=True),
    profile: Path = typer.Option(..., "--profile", exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out", "-o"),
) -> None:
    """Draft editable mappings from the current confirmed-catalog trace and profile."""
    result = draft_semantic_map(analysis, source_trace, profile, out)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("input-catalog")
def step3_input_catalog(
    analysis: Path = typer.Option(..., "--analysis", exists=True, file_okay=False,
                                  help="Workflow-bound prepared Step 3 analysis directory"),
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False,
                                  help="Workflow with approved Step 2 and the input-boundary policy"),
    targets: Path = typer.Option(..., "--targets", exists=True, dir_okay=False, readable=True,
                                 help="step3.input_targets.v1 JSON with source, scenario, and ordered targets; optional result_kind, units, and axes"),
    catalog: Path = typer.Option(..., "--catalog", exists=True, dir_okay=False, readable=True,
                                 help="Agent-authored step3.input_boundary.input.v1 JSON catalog"),
) -> None:
    """Validate grouped source inputs and submit the separate Step 3 boundary checkpoint."""
    _reject_upstream_write(workflow)
    result = create_input_boundary(analysis, workflow, targets, catalog)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step3_app.command("produce-exact-cases")
def step3_produce_exact_cases(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    cases: Path = typer.Option(..., "--cases", exists=True, dir_okay=False, readable=True,
                               help="Explicit source-bound finite raw/public/native case manifest"),
    out: Path = typer.Option(..., "--out", "-o", help="New external evidence directory"),
) -> None:
    """Seal native evidence and source formula traces for the confirmed finite case set."""
    result = produce_exact_cases(workflow, cases, out)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("fields")
def step3_fields(analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory")) -> None:
    """Partition retained stored cells into conservative primary fields."""

    result = build_fields(analysis)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("dependencies")
def step3_dependencies(analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory")) -> None:
    """Resolve supported references to field dependencies and boundaries."""

    result = build_dependencies(analysis)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("profile")
def step3_profile(
    analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory"),
    trace: Path | None = typer.Option(None, "--trace", exists=True, dir_okay=False, readable=True,
                                      help="Source-bound active_trace.json from Step 4 discovery"),
    source_trace: Path | None = typer.Option(None, "--source-trace", exists=True, dir_okay=False, readable=True,
                                             help="Step 3 gp.source_candidate_trace.v1 JSON after input-catalog confirmation"),
    case_manifest: Path | None = typer.Option(None, "--case-manifest", exists=True, dir_okay=False, readable=True,
                                              help="Sealed step3.exact_cases.v1 manifest"),
    case_id: str | None = typer.Option(None, "--case-id", help="One exact case ID in --case-manifest"),
    out: Path = typer.Option(..., "--out", help="Independent output directory for the reusable syntax profile"),
) -> None:
    """Group source formulas by translated syntax without evaluating them."""
    if sum(item is not None for item in (trace, source_trace, case_manifest)) != 1 or (
            (case_manifest is None) != (case_id is None)):
        _emit_json({"tool": "step3.profile", "status": "blocked",
                    "diagnostics": [{"code": "profile_trace_choice_invalid", "severity": "error",
                                     "message": "provide one trace source; --case-manifest needs --case-id"}]})
        raise typer.Exit(code=1)
    result = (profile_exact_case(analysis, case_manifest, case_id, out) if case_manifest is not None else
              profile_source_candidates(analysis, source_trace, out) if source_trace is not None else
              profile_source_families(analysis, trace, out))
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("source-trace")
def step3_source_trace(
    analysis: Path = typer.Option(..., "--analysis", exists=True, file_okay=False,
                                  help="Prepared analysis with current fields, dependencies, and structural plan"),
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False,
                                  help="Workflow with a confirmed Step 3 input-boundary catalog"),
    model_scope: Path | None = typer.Option(None, "--model-scope", exists=True, dir_okay=False, readable=True,
                                            help="Optional Agent-proposed source-coordinate fence JSON"),
    out: Path = typer.Option(..., "--out", help="Independent output directory for candidate trace JSON and Markdown"),
) -> None:
    """Trace static formula-reference candidates without Step 4 history or formula values."""
    _reject_upstream_write(workflow)
    result = build_source_candidate_trace(analysis, workflow, out, model_scope)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step3_app.command("plan")
def step3_plan(
    analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory"),
    semantic_map: Path | None = typer.Option(None, "--semantic-map", help="Optional source-bound GP semantic map input JSON"),
    case_out: Path | None = typer.Option(None, "--case-out", help="Independent output directory for one exact-case plan"),
) -> None:
    """Build structural blocks and optionally bind a complete static semantic map."""

    if case_out is not None:
        result = (build_case_semantic_plan(analysis, semantic_map, case_out) if semantic_map is not None
                  else {"tool": "step3.plan", "status": "blocked", "reason": "--case-out needs --semantic-map"})
        _emit_json(result)
        if result["status"] != "pass":
            raise typer.Exit(code=1)
        return
    result = build_plan(analysis)
    if result["status"] == "pass" and semantic_map is not None:
        result["semantic_mapping"] = build_semantic_plan(analysis, semantic_map)
        if result["semantic_mapping"]["status"] != "pass":
            result["status"] = "blocked"
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("query")
def step3_query_command(
    analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory"),
    target: str = typer.Option(..., "--target", help="Exact name, finite address/range, field ID, or vba:MODULE"),
    sheet: str | None = typer.Option(None, "--sheet", help="Worksheet context for unqualified addresses or local names"),
    offset: int = typer.Option(0, "--offset", help="Zero-based stable page offset"),
    limit: int = typer.Option(100, "--limit", help="Page size (maximum 500 stored records)"),
    out: Path | None = typer.Option(None, "--out", help="Write paired query.json and query.md to this directory"),
) -> None:
    """Select a bounded page of checked source facts and field summaries."""
    result = step3_query(analysis, target, sheet=sheet, offset=offset, limit=limit, out_dir=out)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("trace")
def step3_trace_command(
    analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory"),
    target: str = typer.Option(..., "--target", help="Exact name, finite address/range, field ID, or formula field selector"),
    sheet: str | None = typer.Option(None, "--sheet", help="Worksheet context for unqualified addresses or local names"),
    direction: str = typer.Option("upstream", "--direction", help="Traverse prerequisites (upstream) or consumers (downstream)"),
    max_depth: int = typer.Option(4, "--max-depth", help="Maximum dependency hops (limit 50)"),
    max_fields: int = typer.Option(100, "--max-fields", help="Maximum visited fields (limit 500)"),
    out: Path | None = typer.Option(None, "--out", help="Write paired trace.json and trace.md to this directory"),
) -> None:
    """Trace checked dependencies with explicit unknown and truncation boundaries."""
    result = step3_trace(analysis, target, sheet=sheet, direction=direction, max_depth=max_depth, max_fields=max_fields, out_dir=out)
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("check")
def step3_check(
    analysis: Path = typer.Option(..., "--analysis", help="Prepared Step 3 analysis directory"),
    spec: Path | None = typer.Option(None, "--spec", help="Optional Agent-authored step3.model_spec.input.v1 JSON draft"),
    semantic_plan: Path | None = typer.Option(None, "--semantic-plan", help="Check this analysis directory's current semantic_plan.json"),
    case_plan: Path | None = typer.Option(None, "--case-plan", help="Check a separate exact-case semantic_plan.json"),
) -> None:
    """Check static source citations, cell coverage, dependencies, and draft block order."""

    if case_plan is not None:
        result = (validate_case_semantic_plan(analysis, case_plan) if semantic_plan is None and spec is None
                  else {"tool": "step3.check", "status": "blocked", "reason": "--case-plan is exclusive"})
        _emit_json(result)
        if result["status"] != "pass":
            raise typer.Exit(code=1)
        return
    semantic_result = None
    if semantic_plan is not None:
        semantic_result = validate_semantic_plan(analysis, semantic_plan)
        if semantic_result["status"] != "pass":
            _emit_json(semantic_result)
            raise typer.Exit(code=1)
    result = validate_analysis(analysis, spec_path=spec)
    if semantic_result is not None:
        result["semantic_check"] = semantic_result
    _emit_json(result)
    if result["status"] != "pass":
        raise typer.Exit(code=1)


@step3_app.command("report")
def step3_report(
    analysis: Path = typer.Option(..., "--analysis", exists=True, file_okay=False,
                                  help="Completed static Step 3 analysis directory"),
    design: Path = typer.Option(..., "--design", exists=True, dir_okay=False, readable=True,
                                help="Agent-authored step3.analysis_design.input.v1 JSON"),
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False,
                                  help="Workflow directory with approved Step 2 checkpoint"),
    preview_out: Path | None = typer.Option(None, "--preview-out", help="Check and render in a new directory without changing workflow revisions"),
) -> None:
    """Create a reviewable source-bound analysis/design report; performs no formula calculation."""
    _reject_upstream_write(workflow)
    result = create_design_report(analysis, design, workflow, preview_out=preview_out)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step3_app.command("interface")
def step3_interface(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False,
                                  help="Workflow with the currently approved Step 3 design and confirmed input boundary"),
) -> None:
    """Export a versioned tool interface from the current approved Step 3 evidence."""
    _reject_upstream_write(workflow)
    result = export_tool_interface(workflow)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step4_app.command("agent")
def step4_agent() -> None:
    """Print the packaged Step 4 generation contract."""
    typer.echo(files("excel_to_act.steps.step4").joinpath("agent.md").read_text(encoding="utf-8"))


@step4_app.command("tools")
def step4_tools() -> None:
    """Print Step 4 generation actions and limits."""
    _emit_json(step4_tool_catalog())


@step3_app.command("export-ontology")
def export_ontology(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    domain: Path = typer.Option(..., "--domain", exists=True, dir_okay=False),
    ontology: Path = typer.Option(..., "--ontology", exists=True, dir_okay=False),
    out: Path = typer.Option(..., "--out", dir_okay=False),
    extension: Path | None = typer.Option(None, "--extension", exists=True, dir_okay=False),
) -> None:
    """Export a portable exploratory definition from a checked exact-case base."""
    from excel_to_act.steps.step3.portable import export_portable

    try:
        _emit_json(export_portable(workflow, domain, ontology, out, extension))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step4_app.command("compile-ontology")
def compile_ontology(
    ontology: Path = typer.Option(..., "--ontology", exists=True, dir_okay=False),
    out: Path = typer.Option(..., "--out", file_okay=False),
) -> None:
    """Generate offline Python directly from one portable definition."""
    from excel_to_act.steps.step4.generalize import compile_portable

    try:
        _emit_json(compile_portable(ontology, out))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@app.command("generalize")
def generalize(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    domain: Path = typer.Option(..., "--domain", exists=True, dir_okay=False),
    out: Path = typer.Option(..., "--out", file_okay=False),
    ontology: Path | None = typer.Option(None, "--ontology", exists=True, dir_okay=False),
) -> None:
    """Compile a separate exploratory model without changing workflow approvals."""
    from excel_to_act.steps.step4.generalize import build_parametric_model

    try:
        _emit_json(build_parametric_model(workflow, domain, out, ontology))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step4_app.command("generate")
def step4_generate(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    trace: Path | None = typer.Option(None, "--trace", exists=True, dir_okay=False, readable=True,
                                      help="Normally omit; if supplied, must be the active Stage 4 discovery trace bound by the current implementation preflight"),
    hybrid: bool = typer.Option(False, "--hybrid", help="Enable automatic CPU/CUDA placement for one unpartitioned saved scenario."),
) -> None:
    """Generate a modular Python bundle after the current semantic and implementation preflights."""
    _reject_upstream_write(workflow)
    result = generate_model(workflow, trace, hybrid=hybrid)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step4_app.command("generate-ruby")
def step4_generate_ruby(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    output: Path = typer.Option(..., "--out", file_okay=False),
) -> None:
    """Generate a standalone Ruby program for approved scalar exact cases."""
    from excel_to_act.steps.conversion_workflow import load_workflow
    from excel_to_act.steps.step4.modular_compiler import bind_ontology
    from excel_to_act.steps.step4.ruby_project import write_model
    from excel_to_act.steps.step5.exact_case_trial import _EVIDENCE_ERRORS, bound_cases

    try:
        root, manifest = load_workflow(workflow)
        output = output.resolve()
        if output.is_relative_to(root) or output.exists():
            raise ValueError("Choose a new output directory outside the workflow.")
        plan, layout, cases, programs, model, _, _ = bound_cases(root, manifest, {}, 'Ruby', bind_ontology)
        files = write_model(output, plan, layout, cases, programs)
    except _EVIDENCE_ERRORS as exc:
        typer.echo(str(exc), err=True)
        raise typer.Exit(code=1) from exc
    _emit_json({"status": "pass", "source_sha256": model['source_sha256'], "files": files})


@step4_app.command("plan")
def step4_plan(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    implementation: Path = typer.Option(..., "--implementation", exists=True, dir_okay=False,
                                        readable=True, help="Source-bound step4.active_implementation.v1 JSON"),
) -> None:
    """Preflight the approved modular mapping and schedules without creating a code bundle."""
    _reject_upstream_write(workflow)
    result = create_implementation_plan(workflow, implementation)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step4_app.command("discover")
def step4_discover(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    formualizer_preview: bool = typer.Option(False, "--formualizer-preview",
                                           help="Compare numbers with Formualizer without saving discovery evidence."),
) -> None:
    """Discover the approved target closure from formula text and raw source values; do not call Excel."""
    _reject_upstream_write(workflow)
    result = discover_active_trace(workflow, formualizer_preview=formualizer_preview)
    _emit_json(result)
    if result.get("status") != ("match" if formualizer_preview else "pass"):
        raise typer.Exit(code=1)


@step4_app.command("capture-external")
def step4_capture_external(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    rate_file: Path | None = typer.Option(None, "--rate-file", exists=True, dir_okay=False, readable=True),
) -> None:
    """Bind formula-derived input vectors approved by the current Step 3 design.

    Supply a rate JSON file with --rate-file or capture the vectors in native Excel.
    """
    _reject_upstream_write(workflow)
    result = capture_external_inputs(workflow, rate_file)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step5_app.command("agent")
def step5_agent() -> None:
    """Print the packaged Step 5 validation and reconciliation contract."""
    typer.echo(files("excel_to_act.steps.step5").joinpath("agent.md").read_text(encoding="utf-8"))


@step5_app.command("tools")
def step5_tools() -> None:
    """Print Step 5 validation, oracle, and reconciliation actions."""
    _emit_json(step5_tool_catalog())


@step5_app.command("validate")
def step5_validate(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    inputs: Path | None = typer.Option(None, "--inputs", exists=True, dir_okay=False, readable=True),
    hybrid_mode: str | None = typer.Option(None, "--hybrid-mode", help="Hybrid bundles only. Choose cpu, auto (default) or require-device."),
) -> None:
    """Compile and run generated Python in isolation without the source workbook."""
    _reject_upstream_write(workflow)
    result = validate_generated(workflow, request_path=inputs, hybrid_mode=hybrid_mode)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step5_app.command("oracle")
def step5_oracle(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    target: list[str] = typer.Option([], "--target", help="Defined name to capture; may be repeated"),
    cell_range: list[str] = typer.Option([], "--range", help="Finite qualified range to capture; may be repeated"),
    validation: Path | None = typer.Option(None, "--validation", exists=True, dir_okay=False, readable=True),
) -> None:
    """Capture native Excel results on a private macro-disabled copy; does not advance Step 5."""
    _reject_upstream_write(workflow)
    result = capture_oracle(workflow, targets=target or None, ranges=cell_range or None,
                            validation_path=validation)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step5_app.command("reconcile")
def step5_reconcile(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    validation: Path = typer.Option(..., "--validation", exists=True, dir_okay=False, readable=True),
    oracle: Path = typer.Option(..., "--oracle", exists=True, dir_okay=False, readable=True),
    abs_tol: float = typer.Option(1e-12, "--abs-tol", min=0),
    rel_tol: float = typer.Option(1e-12, "--rel-tol", min=0),
) -> None:
    """Compare the standalone model with a current native Excel oracle and write the Stage 5 report."""
    _reject_upstream_write(workflow)
    result = reconcile(workflow, validation, oracle, abs_tol=abs_tol, rel_tol=rel_tol)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step5_app.command("run-variations")
def step5_run_variations(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    output_scope: bool = typer.Option(False, "--output-scope",
                                     help="Verify the approved scalar outputs and probe new combinations. "
                                          "Runs missing declared fault tests in Excel when no reports are supplied."),
    exception_report: list[Path] | None = typer.Option(
        None, "--exception-report", exists=True, dir_okay=False, readable=True,
        help="Repeat for each reviewed error-injection test. With --output-scope, supplying reports disables automatic fault tests.",
    ),
) -> None:
    """Run every approved case in Excel and Python and prepare formal Step 5 review."""
    _reject_upstream_write(workflow)
    result = run_variations(workflow, exception_reports=exception_report, output_scope=output_scope)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step5_app.command("finalize-cases")
def step5_finalize_cases(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    case_report: list[Path] = typer.Option(..., "--case-report", exists=True, dir_okay=False, readable=True),
    output_scope: bool = typer.Option(False, "--output-scope",
                                     help="Verify the approved scalar outputs and probe new combinations. "
                                          "Runs missing declared fault tests in Excel when no reports are supplied."),
    exception_report: list[Path] | None = typer.Option(
        None, "--exception-report", exists=True, dir_okay=False, readable=True,
        help="Repeat for each reviewed error-injection test. With --output-scope, supplying reports disables automatic fault tests.",
    ),
) -> None:
    """Create one formal Stage 5 pair from every current approved exact-case receipt."""
    _reject_upstream_write(workflow)
    result = finalize_cases(workflow, case_report, exception_reports=exception_report, output_scope=output_scope)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@step6_app.command("agent")
def step6_agent() -> None:
    """Print the packaged Step 6 delivery contract."""
    typer.echo(files("excel_to_act.steps.step6").joinpath("agent.md").read_text(encoding="utf-8"))


@step6_app.command("tools")
def step6_tools() -> None:
    """Print Step 6 packaging and internal delivery actions."""
    _emit_json(step6_tool_catalog())


@step6_app.command("candidate")
def step6_candidate(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    version: str = typer.Option(..., "--version"),
    request: Path = typer.Option(..., "--request", exists=True, dir_okay=False),
    comparison: Path = typer.Option(..., "--comparison", exists=True, dir_okay=False),
) -> None:
    """Stage the exact Step 4 bundle and create a reviewed candidate pair."""
    try:
        _emit_json(create_candidate(workflow, version, request, comparison))
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step6_app.command("deliver")
def step6_deliver(workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False)) -> None:
    """Deliver only the current accepted candidate and verify its actual entry."""
    try:
        _emit_json(deliver(workflow))
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step6_app.command("revoke")
def step6_revoke(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    reason: str = typer.Option(..., "--reason"),
) -> None:
    """Remove the current effective registration while preserving delivered history."""
    try:
        _emit_json(revoke_delivery(workflow, reason))
    except Exception as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1) from exc


@step6_app.command("report")
def step6_report(workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False)) -> None:
    """Direct final-report requests to Step 7 after accepted internal delivery."""
    _, manifest = load_workflow(workflow)
    reason = ("this saved report is read-only; inspect its recorded artifacts"
              if manifest["schema_version"] == "conversion.workflow.v1"
              else "Step 6 packages tools; use step7 report after accepted delivery")
    _emit_json({"status": "blocked", "reason": reason})
    raise typer.Exit(code=1)


@step7_app.command("agent")
def step7_agent() -> None:
    typer.echo(files("excel_to_act.steps.step7").joinpath("agent.md").read_text(encoding="utf-8"))


@step7_app.command("skill")
def step7_skill() -> None:
    skill = files("excel_to_act.steps.step7").joinpath("excel-to-act-step7", "SKILL.md")
    typer.echo(skill.read_text(encoding="utf-8"))


@step7_app.command("template")
def step7_template() -> None:
    template = files("excel_to_act.steps.step7").joinpath(
        "excel-to-act-step7", "assets", "conversion_report.md"
    )
    typer.echo(template.read_text(encoding="utf-8"))


@step7_app.command("tools")
def step7_tools() -> None:
    _emit_json(step7_tool_catalog())


@step7_app.command("report")
def step7_report(workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False)) -> None:
    result = create_step7_report(workflow)
    _emit_json(result)
    if result.get("status") != "pass":
        raise typer.Exit(code=1)


@app.command("mcp")
def mcp_serve(
    project: str = typer.Option(..., "--project", help="Bind this server to one existing Studio project"),
    projects: Path = typer.Option(Path("output"), "--projects", exists=True, file_okay=False),
    studio_port: int = typer.Option(8765, "--studio-port", min=1, max=65535, help="Local Studio link port"),
    expected_manifest: str | None = typer.Option(None, "--expected-manifest", help="Require this workflow hash on each read"),
    allow_proposals: bool = typer.Option(False, "--allow-proposals", help="Allow pending definition suggestions"),
    studio_grant_file: Path | None = typer.Option(None, "--studio-grant-file", hidden=True),
    studio_capture_file: Path | None = typer.Option(None, "--studio-capture-file", hidden=True),
) -> None:
    """Serve project tools over MCP stdio. Read-only by default."""
    try:
        from excel_to_act.interfaces.mcp_server import make_mcp
    except ModuleNotFoundError as exc:
        if exc.name != "mcp":
            raise
        raise typer.BadParameter("Install the optional MCP extra: pip install 'excel-to-act[mcp]'") from exc
    try:
        grant = studio_grant_file.read_text(encoding="utf-8") if studio_grant_file else None
        capture = studio_capture_file.read_text(encoding="utf-8") if studio_capture_file else None
        server = make_mcp(projects, project, port=studio_port, allow_proposals=allow_proposals,
                          expected_manifest=expected_manifest, studio_grant=grant, capture=capture)
    except (ValueError, OSError) as exc:
        raise typer.BadParameter(str(exc)) from exc
    server.run(transport="stdio")


@views_app.command("serve")
def views_serve(
    projects: Path = typer.Option(Path("output"), "--projects", help="Directory containing Studio projects"),
    project: str = typer.Option("", "--project", help="Initially selected project"),
    port: int = typer.Option(8765, "--port", min=0, max=65535),
    chat_mcp: bool = typer.Option(False, "--chat-mcp", help="Offer read-only project access in Codex chat options"),
    mcp_registry: Path | None = typer.Option(None, "--mcp-registry", exists=True, dir_okay=False,
                                            resolve_path=True, help="Local registry of read-only MCP connections"),
    password_stdin: bool = typer.Option(False, "--password-stdin", help="Read the Studio password from standard input"),
) -> None:
    """Run the interactive local workflow and ontology editor."""
    import sys

    from excel_to_act.views.studio_server import make_server

    try:
        if not password_stdin and not sys.stderr.isatty():
            raise ValueError("Start Studio in a terminal or supply a password with --password-stdin.")
        password = sys.stdin.readline().rstrip("\r\n") if password_stdin else None
        with make_server(projects, project, port, chat_mcp=chat_mcp, password=password,
                         mcp_registry=mcp_registry) as server:
            if not password_stdin:
                typer.echo(f"Studio login / 本次登录   studio   {server.password}", err=True)
            typer.echo(f"Excel-to-Act Studio  http://127.0.0.1:{server.server_port}/")
            server.serve_forever()
    except (OSError, ValueError) as exc:
        typer.echo(str(exc), err=True)
        raise typer.Exit(code=1)


@views_app.command("studio")
def views_studio(
    workflow: Path = typer.Option(..., "--workflow", exists=True, file_okay=False),
    out: Path = typer.Option(..., "--out", "-o", help="New offline HTML file"),
    ontology: Path | None = typer.Option(None, "--ontology", exists=True, dir_okay=False,
                                        help="Matching Step 3 preview report or v2 ontology"),
    suggestions: Path | None = typer.Option(None, "--suggestions", exists=True, dir_okay=False,
                                           help="Agent suggestions bound to this snapshot"),
    reports_only: bool = typer.Option(False, "--reports-only",
                                     help="Verify report pairs only. Leave approval and delivery unverified."),
) -> None:
    """Browse workflow reports and edit ontology drafts without changing approvals."""
    from excel_to_act.views.studio import build_studio

    try:
        _emit_json(build_studio(workflow, out, ontology, suggestions, reports_only=reports_only))
    except (OSError, ValueError, KeyError, TypeError) as exc:
        _emit_json({"status": "blocked", "reason": str(exc)})
        raise typer.Exit(code=1)


@views_app.command("compile")
def views_compile(
    handoff: Path = typer.Option(..., "--handoff", help="Step 1 source or batch handoff JSON"),
    step1_root: Path = typer.Option(..., "--step1-root", help="Step 1 output root"),
    out: Path = typer.Option(Path("views.json"), "--out", "-o", help="Deterministic JSON output"),
    budget: int = typer.Option(1200, "--budget", min=1, help="Estimated token budget per chunk"),
) -> None:
    """Compile validated Step 1 artifacts into deterministic sheet views."""
    data = serialize_views(compile_views(handoff, step1_root, budget=budget))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    typer.echo(f"Wrote views to {out}")


@views_app.command("validate")
def views_validate(
    views_file: Path = typer.Option(..., "--views", exists=True, dir_okay=False),
    output: Path = typer.Option(..., "--output", exists=True, dir_okay=False),
) -> None:
    """Validate claims against a saved view list or a source-bound evidence packet."""
    try:
        view_data = json.loads(views_file.read_text(encoding="utf-8"))
        agent_output = json.loads(output.read_text(encoding="utf-8"))
        if isinstance(view_data, list):
            views = [WorkbookView.model_validate(item) for item in view_data]
            result = validate_agent_output(agent_output, views)
        else:
            result = validate_evidence_packet(view_data, agent_output)
    except (OSError, ValueError, TypeError) as exc:
        result = {"valid": False, "diagnostics": [{"code": "validation_input_invalid", "severity": "error", "message": str(exc)}]}
    _emit_json(result)
    if result.get("valid") is not True:
        raise typer.Exit(code=1)


@step1_app.command("tools")
def step1_tools() -> None:
    """Print the machine-readable Step1 tool catalogue."""

    _emit_json(tool_catalog())


@checkbox_app.command("identify")
def checkbox_identify(workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True)) -> None:
    _control_identify("checkbox", workbook)


@checkbox_app.command("convert")
def checkbox_convert(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
    dry_run: bool = typer.Option(False, "--dry-run"),
) -> None:
    _control_convert("checkbox", workbook, out, dry_run)


@checkbox_app.command("evaluate")
def checkbox_evaluate(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
) -> None:
    _control_evaluate("checkbox", workbook, out)


@activex_app.command("identify")
def activex_identify(workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True)) -> None:
    _control_identify("activex", workbook)


@activex_app.command("convert")
def activex_convert(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
    dry_run: bool = typer.Option(False, "--dry-run"),
) -> None:
    _control_convert("activex", workbook, out, dry_run)


@activex_app.command("evaluate")
def activex_evaluate(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
) -> None:
    _control_evaluate("activex", workbook, out)


@vba_app.command("identify")
def vba_identify(workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True)) -> None:
    _control_identify("vba", workbook)


@vba_app.command("convert")
def vba_convert(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
    dry_run: bool = typer.Option(False, "--dry-run"),
) -> None:
    _control_convert("vba", workbook, out, dry_run)


@vba_app.command("evaluate")
def vba_evaluate(
    workbook: Path = typer.Argument(..., exists=True, dir_okay=False, readable=True),
    out: Path = typer.Option(..., "--out"),
) -> None:
    _control_evaluate("vba", workbook, out)


@step1_app.command("agent")
def step1_agent() -> None:
    """Print the packaged reusable host-agent definition."""

    typer.echo(agent_definition())


@step1_app.command("convert")
def step1_convert(
    input_dir: Path = typer.Argument(..., exists=True, file_okay=False, readable=True),
    out: Path = typer.Option(Path("step1-output"), "--out", "-o", help="Candidate/final output root"),
    traceability_min: float = typer.Option(1.0, "--traceability-min", help="Minimum logical-object accounting ratio [0,1]"),
    fidelity_min: float = typer.Option(1.0, "--fidelity-min", help="Minimum exact supported-fact fidelity ratio [0,1]"),
    parsed_package_min: float = typer.Option(0.0, "--parsed-package-min", help="Minimum parsed OOXML package-part ratio [0,1]"),
    opaque_max: float = typer.Option(1.0, "--opaque-max", help="Maximum opaque OOXML package-part ratio [0,1]"),
    allow_opaque: bool = typer.Option(True, "--allow-opaque/--no-allow-opaque", help="Keep preserved opaque parts as a partial handoff"),
) -> None:
    """Convert all workbook candidates in a directory and report one batch envelope."""

    result = convert_directory(
        input_dir,
        out,
        traceability_min=traceability_min,
        fidelity_min=fidelity_min,
        parsed_package_min=parsed_package_min,
        opaque_max=opaque_max,
        allow_opaque=allow_opaque,
    )
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("check")
def step1_check(run: Path = typer.Option(..., "--run", help="Per-source run directory")) -> None:
    """Recompute coverage, fidelity, package preservation, and the handoff."""

    result = execute_tool("step1.check", run)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("coverage")
def step1_coverage(run: Path = typer.Option(..., "--run", help="Per-source run directory")) -> None:
    """Check independent logical-object and package-part ledgers."""

    result = execute_tool("step1.coverage", run)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("fidelity")
def step1_fidelity(run: Path = typer.Option(..., "--run", help="Per-source run directory")) -> None:
    """Check raw OOXML fields and normalized supported facts."""

    result = execute_tool("step1.fidelity", run)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("tool")
def step1_tool(
    name: str = typer.Argument(..., help="Tool name from `step1 tools`"),
    run: Path = typer.Option(..., "--run", help="Per-source run directory"),
) -> None:
    """Invoke one persisted extraction, analysis, storage, or report tool."""

    result = execute_tool(name, run)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("auto-recover")
def step1_auto_recover(
    run: Path = typer.Option(..., "--run", help="Per-source run directory"),
    max_attempts: int = typer.Option(3, "--max-attempts", min=1, max=3),
) -> None:
    """Run only suggested deterministic recovery tools, stopping on no progress."""

    result = auto_recover(run, max_attempts=max_attempts)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


@step1_app.command("finalize")
def step1_finalize(run: Path = typer.Option(..., "--run", help="Per-source run directory")) -> None:
    """Fresh-check a candidate and promote it only when its gate is ready."""

    result = finalize_run(run)
    _emit_json(result)
    if result["status"] in {"fail", "error", "blocked"}:
        raise typer.Exit(code=1)


if __name__ == "__main__":
    app()
