"""Run the conversion tools from Studio using workflow-bound inputs."""

from __future__ import annotations

import shutil
from collections.abc import Callable
from pathlib import Path
from tempfile import mkdtemp
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries

from excel_to_act.steps import calculation_plan, conversion_workflow as conversion, seven_stage
from excel_to_act.steps.step1 import checkpoint as step1_checkpoint, workflow as step1
from excel_to_act.steps.step2 import checkpoint as step2_checkpoint, workflow as step2
from excel_to_act.steps.step3 import (
    design as step3_design, drafts, input_boundary, profiling, semantic, workflow as step3,
)
from excel_to_act.steps.step3.tools.interface import export_tool_interface
from excel_to_act.steps.step4 import external_inputs, generator, implementation
from excel_to_act.steps.step4.discovery import _exact_matrix_baseline, discover_active_trace
from excel_to_act.steps.step5 import workflow as step5
from excel_to_act.workbench.evidence import checked_path
from excel_to_act.steps.step7 import workflow as step7

Log = Callable[[str | dict], None]


def _field(name: str, label: str, value: str = "", *, kind: str = "text", required: bool = False) -> dict:
    return {"name": name, "label": label, "type": kind, "value": value, "required": required}


def action_fields(spec: dict, fields: dict) -> dict:
    if not isinstance(fields, dict) or fields.keys() - {f["name"] for f in spec["fields"]}:
        raise ValueError("表单字段无效")
    values = {}
    for field in spec["fields"]:
        value = fields.get(field["name"], field["value"])
        if (not isinstance(value, str) or (field.get("required") and not value.strip())
                or (field["type"] == "select" and value not in field["options"])):
            raise ValueError("请核对 " + field["label"])
        values[field["name"]] = value
    return values


def batch_action() -> dict:
    return {"id": "calculation-batch", "stage": 4, "label": "运行 CPU 批量试算",
            "description": "用当前模型批量计算已确认的请求，逐项对比串行结果。不会写入审批或替代 Excel 对账。",
            "fields": [{**_field("workers", "CPU 工作进程数", "1", kind="select", required=True),
                        "options": ["1", "2", "3", "4"]}]}


def action_catalog(root: Path, data: dict) -> list[dict]:
    version = f"studio-{len(conversion.load_workflow(root)[1]['stages'].get('6', {}).get('revisions', [])) + 1}"
    actions = [
        ("step1-rerun", 1, "从原工作簿新建转换", "在独立目录重新提取工作簿并生成第 1 步报告。", [], None),
        ("step2-index", 2, "建立并验证索引", "读取已确认的第 1 步交接文件，生成索引和第 2 步报告。", [], "生成新的第 2 步报告会使下游审批失效。"),
        ("step3-prepare", 3, "准备源分析", "建立字段、依赖和执行计划并检查已索引的工作簿。", [], None),
        ("step3-input", 3, "提交输入边界", "按指定的标量输出建立源输入目录。已有输入边界时可留空，重新提交同一范围。", [
            _field("outputs", "输出的 Excel 定义名称或单元格，每行一个", kind="textarea"),
        ], "新的输入边界需要单独审核，并会使下游审批失效。"),
        ("step3-semantics", 3, "建立本体", "按已确认的边界追踪公式、检查语义映射并生成可编辑的本体草稿。", [], None),
        ("step3-preview", 3, "预览设计报告", "验证当前设计草稿和已确认输入边界，生成报告预览。", [], None),
        ("step3-submit", 3, "提交设计报告", "用当前设计草稿生成待审核的第 3 步报告。", [], "提交新设计会使下游审批及已生效的交付失效。"),
        ("calculation-plan", 0, "运行计算分类", "按已批准的设计对本体中的计算对象分类，列出优化建议和未解风险。", [], None),
        ("step4-generate", 4, "生成 Python 模型", "按已确认的设计检查接口、执行计划和独立模型。", [], "新模型需要重新审核和验证。"),
        ("step4-numeric-preview", 4, "Formualizer 数值试算", "对比已批准目标的数值，仅供预览。审批和生成继续使用 Python 追踪。", [], None),
        ("step5-baseline", 5, "用 Excel 对比保存情景", "仅核对工作簿保存情景。正式审核和交付还需要经确认的完整变化场景矩阵。", [], "将打开本机 Microsoft Excel 重新计算私有副本。"),
        ("step5-variations", 5, "用 Excel 验证场景矩阵", "逐一运行已确认的完整场景矩阵，对比 Python 和原生 Excel 的结果。", [], "需要本机 Microsoft Excel。场景较多时可能耗时较长。"),
        ("step6-candidate", 6, "准备交付候选包", "使用已确认的场景对比报告运行独立包，并送交审核。", [
            _field("version", "包版本", version, required=True),
        ], None),
        ("step6-deliver", 6, "执行内部交付", "交付当前已审核的候选包并核对实际运行结果。", [], "确认执行当前候选包的内部交付。"),
        ("step7-report", 7, "生成最终转换报告", "根据有效的交付、模型和验证记录生成最终报告。", [], None),
    ]
    catalog = [
        {"id": action, "stage": stage, "label": label, "description": detail, "fields": fields,
         **({"confirm": confirmation} if confirmation else {})}
        for action, stage, label, detail, fields, confirmation in actions
        if data["origin"] == "native" or stage == 1 or (data["origin"] == "attached" and stage >= 6)
    ]
    if data["origin"] == "native" and (data.get("calculation") or {}).get("batchEnabled"):
        catalog.append(batch_action())
    return catalog


def _checked(result: dict, log: Log, *, allow_partial: bool = False) -> dict:
    tool = result.get("tool", "转换工具")
    status = result.get("status")
    log(f"{tool} · {status}")
    if status != "pass" and (status != "partial" or not allow_partial):
        reason = result.get("reason") or result.get("message")
        if not reason:
            reason = next((item["message"] for item in result.get("diagnostics", [])
                           if item.get("message")), None)
        raise ValueError(f"{tool} · {reason or status}")
    return result


def create_project(workbook: Path, folder: Path, log: Log) -> dict:
    workbook, folder = workbook.resolve(), folder.resolve()
    root = folder / "workflow"
    if root.exists() or root.is_symlink():
        raise ValueError("转换目录已经存在。")
    if not workbook.is_file() or workbook.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("请选择 .xlsx 或 .xlsm 工作簿。")
    input_dir = folder / "input"
    input_dir.mkdir(parents=True, exist_ok=True)
    staged = input_dir / workbook.name
    if staged != workbook:
        with workbook.open("rb") as source, staged.open("xb") as target:
            shutil.copyfileobj(source, target)
    if set(input_dir.iterdir()) != {staged}:
        raise ValueError("新转换的输入目录只能包含所选工作簿。")
    output = folder / "step1"
    log("正在提取工作簿。")
    batch = _checked(step1.convert_directory(input_dir, output), log, allow_partial=True)
    candidate = output / batch["entries"][0]["run_path"]
    log("正在检查提取结果。")
    _checked(step1.execute_tool("step1.check", candidate), log, allow_partial=True)
    log("正在封存源证据。")
    promoted = _checked(step1.finalize_run(candidate), log, allow_partial=True)
    log("正在生成第 1 步报告。")
    return _checked(step1_checkpoint.create_checkpoint(output / promoted["final_output"], root), log)


def _work_dir(root: Path) -> Path:
    work = root / "studio-work"
    work.mkdir(exist_ok=True)
    if work.resolve() != work:
        raise ValueError("Studio 的工作目录必须位于当前转换内。")
    return work


def _new_dir(root: Path, prefix: str) -> Path:
    return Path(mkdtemp(prefix=prefix, dir=_work_dir(root)))


def _evidence_dir(root: Path, prefix: str) -> Path:
    parent = root.parent / f".{root.name}-studio-evidence"
    parent.mkdir(exist_ok=True)
    if parent.resolve() != parent:
        raise ValueError("Studio 的分析证据目录必须位于当前项目内。")
    return Path(mkdtemp(prefix=prefix, dir=parent))


def _step1_handoff(manifest: dict) -> tuple[Path, Path]:
    run = Path(manifest["source"]["step1_run_path"]).resolve()
    handoff = run / "handoff.json"
    relative = Path(conversion.read_json(handoff)["run_path"])
    if relative.is_absolute() or not relative.parts or len(relative.parts) > len(run.parents):
        raise ValueError("第 1 步交接文件中的目录无效。")
    base = run.parents[len(relative.parts) - 1]
    if (base / relative).resolve() != run:
        raise ValueError("第 1 步交接文件与已确认的源目录不匹配。")
    return handoff, base


def _index(root: Path, manifest: dict, log: Log) -> dict:
    conversion.require_stage_approved(root, 1)
    handoff, base = _step1_handoff(manifest)
    current = conversion.current_revision(manifest, 2)
    if current:
        report = conversion.read_json(root / current["artifact"]["json"])
        ref = report.get("index", {})
        if ref.get("path") and Path(ref["path"]).is_file() and conversion.hash_file(Path(ref["path"])) == ref.get("sha256"):
            old = conversion.read_json(Path(ref["path"]))
            if Path(old["step1_root"]).resolve() == base:
                handoff = (base / old["input_handoff_path"]).resolve()
    out = _new_dir(root, "index-")
    log("正在建立源索引。")
    _checked(step2.build_index(handoff, base, out), log, allow_partial=True)
    index = out / "index.json"
    log("正在验证索引及引用文件。")
    _checked(step2.validate_saved_index(index, base), log)
    return step2_checkpoint.create_checkpoint(index, base, root)


def _prepare(root: Path, log: Log, *, scope: Path | None = None, initialize_policy: bool = True,
             out: Path | None = None) -> dict:
    manifest, rev = conversion.require_stage_approved(root, 2)
    report = conversion.read_json(root / rev["artifact"]["json"])
    index = checked_path(report["index"], "第 2 步索引")
    base = Path(conversion.read_json(index)["step1_root"])
    out = out if out is not None else _new_dir(root, "analysis-")
    log("正在绑定源分析与已确认的索引。")
    _checked(step3.prepare_analysis(index, base, out, source_id=manifest["source"]["source_id"],
                                    scope_path=scope, workflow_path=root, initialize_policy=initialize_policy), log)
    for tool in (step3.build_fields, step3.build_dependencies, step3.build_plan, step3.validate_analysis):
        log(f"正在运行 {tool.__name__}。")
        _checked(tool(out), log)
    return {"status": "pass", "analysis": str(out)}


def _latest_analysis(root: Path, log: Log, *, scratch: Path | None = None) -> Path:
    manifest, revision = conversion.require_stage_approved(root, 2)
    index = conversion.read_json(root / revision["artifact"]["json"])["index"]
    work = root / "studio-work"
    if scratch is None or work.exists():
        work = _work_dir(root)
    results = sorted(work.glob("analysis-*/validation.json"),
                     key=lambda path: path.stat().st_mtime_ns, reverse=True)
    for result in results:
        try:
            _, analysis, binding, _, _ = step3._load_context(result.parent)
            input_boundary._require_bound_workflow(analysis, binding, root, manifest, require_policy=False)
        except (OSError, ValueError, KeyError):
            continue
        if (binding["index_path"] == index["path"] and binding["index_sha256"] == index["sha256"]
                and conversion.read_json(result).get("status") == "pass"):
            return result.parent
    return Path(_prepare(root, log, initialize_policy=False, out=scratch / "analysis" if scratch else None)["analysis"])


def _selector_target(workbook: Any, selector: str) -> tuple[str, str]:
    """Use the workbook's name spelling so later Excel traces share the same target key."""
    target = selector
    if "!" in selector:
        sheet, local = selector.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
    else:
        defined = workbook.defined_names.get(selector)
        if defined is None:
            key = selector.casefold()
            defined = next((item for name, item in workbook.defined_names.items() if name.casefold() == key), None)
        locations = list(defined.destinations) if defined is not None and defined.type == "RANGE" else []
        if len(locations) != 1:
            raise ValueError(f"请选择单个公式单元格或全局定义名称 · {selector}")
        target = defined.name
        sheet, local = locations[0]
        sheet = sheet.replace("''", "'")
    col, row, last_col, last_row = range_boundaries(local)
    if col is None or row is None or (col, row) != (last_col, last_row):
        raise ValueError(f"请选择单个公式单元格 · {selector}")
    actual = next((name for name in workbook.sheetnames if name.casefold() == sheet.casefold()), None)
    if actual is None:
        raise ValueError(f"找不到工作表 · {sheet}")
    return target, f"{actual}!{get_column_letter(col)}{row}"


def _selector_address(workbook: Any, selector: str) -> str:
    return _selector_target(workbook, selector)[1]


def _submit_inputs(root: Path, manifest: dict, selectors: str, log: Log, *, baseline=False) -> dict:
    _, stage2_revision = conversion.require_stage_approved(root, 2)
    current = conversion._input_boundary_revision(manifest)
    if not baseline and not selectors.strip() and current is not None:
        refs = current["input_files"]
        analysis = checked_path(refs["analysis_json"], "输入边界的源分析").parent
        _, _, binding, _, _ = step3._load_context(analysis)
        index = conversion.read_json(root / stage2_revision["artifact"]["json"])["index"]
        if binding["index_path"] != index["path"] or binding["index_sha256"] != index["sha256"]:
            raise ValueError("索引已更新，请填写当前要转换的输出单元格。")
        targets = checked_path(refs["targets_input"], "已提交的输出范围")
        catalog = checked_path(refs["catalog_input"], "已提交的输入目录")
        return input_boundary.create_input_boundary(analysis, root, targets, catalog)
    analysis, targets, catalog = _draft_inputs(root, manifest, selectors, log)
    if baseline:
        fixed = conversion.read_json(catalog)
        for group in fixed["groups"]:
            group["classification"] = "fixed_source"
        for variable in fixed["variables"]:
            variable["logical_role"] = "fixed_source"
        # Only the role choice is resolved. Ignored sheets and missing reads still block review.
        question = "Confirm each object's business role and consumers. Split or combine extents using source evidence."
        fixed["open_questions"] = [q for q in fixed["open_questions"] if q != question]
        catalog = catalog.with_name("baseline_catalog.json")
        catalog.write_bytes(conversion.json_bytes(fixed))
    log("正在验证输入边界。")
    return input_boundary.create_input_boundary(analysis, root, targets, catalog)


def _draft_inputs(root: Path, manifest: dict, selectors: str, log: Log,
                  *, scratch: Path | None = None) -> tuple[Path, Path, Path]:
    names = [line.strip() for line in selectors.splitlines() if line.strip()]
    if not names or len(names) != len(set(names)):
        raise ValueError("请为每个输出填写一个不同的公式单元格或定义名称。")
    analysis = _latest_analysis(root, log, scratch=scratch)
    state = conversion.read_json(analysis / "analysis.json")
    source = manifest["source"]
    workbook = load_workbook(source["step1_source_copy_path"], read_only=True)
    try:
        selections = [_selector_target(workbook, name) for name in names]
    finally:
        workbook.close()
    if len(selections) != len({address for _, address in selections}):
        raise ValueError("多个输出指向同一单元格。")
    scenario = {"scenario_id": "saved", "selectors": {"mode": "saved_workbook"}, "overrides": {}}
    scenario["scenario_sha256"] = conversion.hash_bytes(conversion.json_bytes(scenario))
    out = scratch if scratch is not None else _new_dir(root, "boundary-")
    targets = out / "targets.json"
    targets.write_bytes(conversion.json_bytes({
        "schema_version": "step3.input_targets.v1",
        "source": {**{key: source[key] for key in ("source_id", "run_id", "workbook_sha256")},
                   "analysis_binding_sha256": state["binding_sha256"]},
        "scenario": scenario,
        "targets": [{"target_id": f"output_{i + 1}", "selector": name if "!" not in name else address,
                     "result_order": i,
                     "shape": [], "start_cells": [address]}
                    for i, (name, address) in enumerate(selections)],
    }))
    draft_dir = scratch / "catalog" if scratch is not None else _evidence_dir(root, "input-draft-")
    log("正在从输出反查输入并起草目录。")
    draft = _checked(drafts.draft_input_catalog(analysis, targets, draft_dir), log)
    return analysis, targets, Path(draft["catalog"])


def _prepare_semantics(root: Path, manifest: dict, log: Log) -> dict:
    log({"phase": "boundary"})
    _, boundary, _ = input_boundary.confirmed_boundary_reference(root, manifest)
    cases = (conversion.read_json(boundary).get("sample_boundary") or {}).get("matrix_cases") or []
    log({"phase": "analysis", "total": len(cases)})
    revision = conversion._input_boundary_revision(manifest)
    pinned_analysis = checked_path(revision["input_files"]["analysis_json"], "输入边界的源分析")
    scope = conversion.read_json(pinned_analysis)["binding"]["scope"].get("path")
    analysis = Path(_prepare(root, log, scope=Path(scope) if scope else None)["analysis"])
    output = _evidence_dir(root, "semantics-")
    log("正在追踪已确认范围内的公式和源值。")
    trace = Path(_checked(profiling.build_source_candidate_trace(analysis, root, output / "trace"), log)["trace"])
    log("正在分析公式族。")
    profile = Path(_checked(profiling.profile_source_candidates(analysis, trace, output / "profile"), log)["profile"])
    log("正在起草语义映射。")
    draft = _checked(drafts.draft_semantic_map(analysis, trace, profile, output / "map"), log)
    log("正在检查草稿能否覆盖已确认的范围。")
    plan = semantic.build_semantic_plan(analysis, Path(draft["semantic_map"]))
    check = semantic.validate_semantic_plan(analysis) if plan["status"] == "pass" else plan
    if check["status"] == "blocked":
        _checked(check, log)
    design_path = None
    if check["status"] == "pass":
        from excel_to_act.views.studio_design import prepare_design

        if cases:
            from excel_to_act.views.studio_matrix_native import prepare_semantics

            initial = prepare_design(root, analysis, output / "initial-design.json")
            design_path = prepare_semantics(root, analysis, log, initial=initial)
        else:
            log({"phase": "design", "total": 0})
            log("正在准备设计草稿。")
            design_path = prepare_design(root, analysis)
    return {**check, "analysis": str(analysis), "boundary": str(boundary), "trace": str(trace),
            "profile": str(profile), "map": draft["semantic_map"], "draftReview": draft["review"],
            "design": str(design_path) if design_path else None}


def _design_report(root: Path, data: dict, design: dict | None, *, preview: bool) -> dict:
    from excel_to_act.views.studio_design import design_path

    _, manifest = conversion.load_workflow(root)
    managed = design_path(root, manifest)
    if design is None:
        design = conversion.read_json(managed) if managed.is_file() else data.get("designDraft")
    if not design:
        raise ValueError("输入边界通过审核后，请先准备语义映射。")
    analysis_path = design.get("analysis", {}).get("path")
    expected = data.get("analysisPath")
    if not analysis_path:
        raise ValueError("设计缺少源分析目录。")
    analysis = Path(analysis_path).resolve()
    boundary = conversion._input_boundary_revision(manifest)
    boundary_analysis = (boundary or {}).get("input_files", {}).get("analysis_json", {}).get("path")
    allowed = {Path(expected).resolve()} if expected else set()
    if boundary_analysis:
        allowed.add(Path(boundary_analysis).resolve().parent)
    if analysis not in allowed and not analysis.is_relative_to(_work_dir(root)):
        raise ValueError("设计必须引用当前工作流的源分析。")
    out = _new_dir(root, "design-")
    path = out / "design.json"
    path.write_bytes(conversion.json_bytes(design))
    result = step3_design.create_design_report(analysis, path, root,
                                                preview_out=out / "preview" if preview else None)
    if preview and result["status"] == "pass":
        folder = Path(result["preview"])
        # Keep a stable base for edits. Subsequent previews must not rebind saved drafts.
        if not data.get("ontology") and managed.is_file() and design == conversion.read_json(managed):
            report = folder / "analysis_design.json"
            if not conversion.read_json(report).get("ontology"):
                raise ValueError("设计预览缺少本体，请检查语义映射。")
            ref = {"path": str(report), "sha256": conversion.hash_file(report),
                   "design": conversion.hash_file(managed)}
            conversion._atomic_write(managed.with_suffix(".preview.json"), conversion.json_bytes(ref))
            result["ontologyReady"] = True
        result["markdown"] = (folder / "analysis_design.md").read_text(encoding="utf-8")
    return result


def _implementation_input(context: dict, trace: Path, capture_sha: str | None,
                          previous: dict | None) -> dict:
    revision = context["stage3_revision"]
    evidence = context["evidence_paths"]
    binding = {
        "active_trace_sha256": conversion.hash_file(trace),
        "candidate_trace_sha256": evidence["candidate_trace"][1],
        "external_capture_sha256": capture_sha,
        "semantic_check_sha256": context["semantic_check_artifact"]["sha256"],
        "semantic_plan_sha256": context["semantic_plan_artifact"]["sha256"],
        "source_profile_sha256": evidence["candidate_profile"][1],
        "source_sha256": context["source_sha256"],
        "stage3_artifact_sha256": revision["artifact"]["json_sha256"],
        "stage3_revision": revision["revision"],
    }
    tracked = {"candidate_trace_sha256", "semantic_plan_sha256", "semantic_check_sha256",
               "source_profile_sha256", "source_sha256"}
    prior = (previous or {}).get("binding", {})
    active_trace = conversion.read_json(trace)
    exact_baseline = _exact_matrix_baseline(context, active_trace)
    if exact_baseline is None and previous and all(prior.get(key) == binding[key] for key in tracked):
        return {**previous, "binding": binding}

    plan = exact_baseline["plan"] if exact_baseline is not None else context["semantic_plan"]
    variables = plan["variables"]
    ranges = [{"variable_id": variable_id, "source_ref": extent["ref"], "role": extent["role"],
               "coordinate_mapping": extent["coordinate_mapping"]}
              for variable_id, variable in variables.items() for extent in variable["source_extents"]]
    source_index = implementation.build_source_cell_index(plan)
    names = []
    for item in active_trace["names"]:
        name = item["name"]
        source_ref = item.get("destination", item.get("definition"))
        reference = implementation._canonical_reference(source_ref)
        if reference is None:
            raise ValueError(f"名称需要明确的源坐标 · {name}")
        sheet, row, col, end_row, end_col = reference
        record = {"name": name, "scope": item.get("scope", "workbook"), "source_ref": source_ref}
        if (row, col) == (end_row, end_col):
            matches = source_index.get((sheet, row, col), [])
            if len(matches) != 1:
                raise ValueError(f"名称需要唯一的逻辑变量 · {name}")
            cell = matches[0]
            record.update(kind="scalar", variable_id=cell.variable_id)
            if cell.indices:
                record.update(kind="variable_coordinate", indices=list(cell.indices))
        else:
            record.update(kind="range", table_binding={"kind": "header_vector" if row == end_row else "table"})
        names.append(record)
    passes = []
    for order, module in enumerate(plan["modules"]):
        module_id = module["module_id"]
        mappings = [item for item in plan["source_mappings"] if item["module_id"] == module_id]
        passes.append({"pass_id": f"calculate_{module_id}", "module_id": module_id, "order": order,
                       "source_family_ids": [item["source_family_id"] for item in mappings],
                       "variable_ids": sorted({item["variable_id"] for item in mappings})})
    return {"schema_version": "step4.active_implementation.v1", "binding": binding,
            "reference_resolution": {"cell_ranges": ranges, "named_references": names},
            "execution_plan": {"passes": passes}}


def _generate(root: Path, log: Log) -> dict:
    manifest, revision = conversion.require_stage_approved(root, 3)
    report = conversion.read_json(root / revision["artifact"]["json"])
    domain = report["design"].get("tool_interface", {}).get("support_domain", {})
    if domain.get("status") == "exact_cases":
        log("正在导出已确认的工具接口。")
        _checked(export_tool_interface(root), log)
    log("正在检查已有的生成计划。")
    try:
        implementation.load_current_implementation_plan(root)
    except (OSError, ValueError, KeyError):
        context = external_inputs._step3_context(root)
        old = conversion.current_revision(manifest, 4)
        files = (old or {}).get("input_files", {})
        try:
            _, _, _, capture_sha = external_inputs.load_current_external_bundle(root, allow_no_capture=True)
        except (OSError, ValueError, KeyError):
            managed_rate = _work_dir(root) / "rates.json"
            rate = managed_rate if managed_rate.is_file() else None
            if rate is None and files.get("external_rate_file"):
                try:
                    external_inputs._require_capture_origin(context, "user_rate_file")
                except ValueError:
                    pass
                else:
                    rate = checked_path(files["external_rate_file"], "费率证据")
            log("正在采集已确认的外部输入。")
            result = _checked(external_inputs.capture_external_inputs(root, rate), log)
            capture_sha = result["artifact_sha256"]
        try:
            trace = generator._latest_discovery_trace(root, revision, manifest["source"]["workbook_sha256"])
            if conversion.read_json(trace).get("external_capture_sha256") != capture_sha:
                raise ValueError("需要与当前外部输入对应的追踪。")
        except (OSError, ValueError, KeyError):
            log("正在追踪将要生成的公式。")
            trace = Path(_checked(discover_active_trace(root), log)["active_trace"])
        custom = _work_dir(root) / "implementation.json"
        if not custom.is_file():
            ref = files.get("implementation_input")
            prior = conversion.read_json(checked_path(ref, "已有实现映射")) if ref else None
            custom = _new_dir(root, "implementation-") / "implementation.json"
            custom.write_bytes(conversion.json_bytes(_implementation_input(context, trace, capture_sha, prior)))
        log("正在验证逻辑映射和执行计划。")
        _checked(implementation.create_implementation_plan(root, custom), log)
    log("正在生成并试运行独立 Python 模型。")
    result = generator.generate_model(root)
    if result.get("reason") == "approved design does not identify a target name present in the active trace":
        result["reason"] = "当前模型生成器需要至少一个指向结果单元格的 Excel 定义名称。请在第 3 步选择该名称。"
    return result


def _variations(root: Path, log: Log) -> dict:
    manifest, revision = conversion.require_stage_approved(root, 4)
    stage4 = conversion.read_json(root / revision["artifact"]["json"])
    if not stage4.get("verified_request_variant_count"):
        raise ValueError("第 5 步尚未包含已确认的变化场景矩阵。可以先核对保存情景，再回到第 3 步补齐场景。")
    from excel_to_act.views.studio_probes import prepare_exception_reports

    exceptions = prepare_exception_reports(root, manifest, stage4, log)
    log("正在运行完整 Excel 对照矩阵，所有场景通过后才生成报告。")
    # A finite scalar-output ontology can reconstruct each required decision independently.
    scoped = conversion.read_json(root / conversion.current_revision(manifest, 3)["artifact"]["json"])
    use_scope = ((scoped.get("ontology") or {}).get("schema_version") == "step3.ontology.v2"
                 and all(not target.get("shape") for target in scoped.get("design", {}).get("targets", [])))
    result = step5.run_variations(root, exception_reports=exceptions, output_scope=use_scope,
                                  progress=lambda line: log(line.replace("Step 5 ·", "Step 6 ·", 1)))
    if (result.get("reason") or "").startswith("Uncovered Step 5 branches"):
        result["reason"] = "数值对账通过，分支验证未通过。请在第 6 步查看缺口。"
    return result


def _baseline(root: Path, log: Log) -> dict:
    _, revision = conversion.require_stage_approved(root, 4)
    report = conversion.read_json(root / revision["artifact"]["json"])
    if report.get("verified_request_variant_count"):
        raise ValueError("当前模型已包含确认的场景矩阵，请运行场景矩阵验证。")
    from excel_to_act.views.studio_reconciliation import ExecutionError

    stage = "validate"
    try:
        log("正在运行已保存情景的独立模型。")
        validation = _checked(step5.validate_generated(root), log)
        stage = "oracle"
        log("正在用 Excel 重新计算工作簿私有副本。")
        oracle = _checked(step5.capture_oracle(root), log)
    except Exception as exc:
        raise ExecutionError(stage, str(exc)) from exc
    log("正在核对保存情景并生成基线报告。")
    return step5.reconcile(root, Path(validation["validation"]), Path(oracle["artifact"]))


def _candidate(root: Path, version: str, log: Log) -> dict:
    manifest, rev = conversion.require_stage_approved(root, 5)
    origin = conversion.workflow_origin(manifest)
    report_path = root / rev["artifact"]["json"]
    if origin == "native" and conversion.read_json(report_path).get("execution_mode") == "exact_cases":
        comparison = report_path
        reference = rev["input_files"].get("exact_case_01_public_request")
        if reference is None:
            raise ValueError("第 6 步报告缺少已确认的基线请求。")
        request = checked_path(reference, "基线请求")
    else:
        comparison, _ = seven_stage._pinned_comparison(manifest)
        report = conversion.read_json(comparison)
        axis_ref = {"path": str(comparison.parent.parent / "current-request-axis-rebind-manifest.json"),
                    "sha256": report.get("request_axis_manifest_sha256")}
        axis = conversion.read_json(checked_path(axis_ref, "对照请求清单"))
        first = report["cases"][0]
        case = next((row for row in axis["cases"] if row["case"] == first["case"]), None)
        if case is None or case["request_sha256"] != first["request_sha256"]:
            raise ValueError("当前对比报告需要已绑定的基线请求。")
        request = checked_path({"path": case["request_path"], "sha256": case["request_sha256"]}, "基线请求")
    log("正在打包，并用已确认的基线请求试运行。")
    return seven_stage.create_candidate(root, version, request, comparison)


def run_action(root: Path, data: dict, action: str, fields: dict, design: dict | None, log: Log) -> dict:
    root, manifest = conversion.load_workflow(root)
    options = next((item for item in action_catalog(root, data) if item["id"] == action), None)
    if options is None or data["origin"] != conversion.workflow_origin(manifest):
        raise ValueError("当前转换不支持该操作。")
    values = {}
    for field in options["fields"]:
        name = field["name"]
        value = fields.get(name, field["value"])
        if not isinstance(value, str) or (field["required"] and not value.strip()):
            raise ValueError(f"请填写{name}。")
        values[name] = value.strip()
    log(options["label"])
    if action == "step1-rerun":
        source = manifest["source"]["workbook_path"]
        folder = Path(mkdtemp(prefix="studio-conversion-", dir=root.parent.parent))
        return {**create_project(Path(source), folder, log), "project": folder.name}
    if action == "step2-index":
        return _index(root, manifest, log)
    if action == "step3-prepare":
        return _prepare(root, log)
    if action == "step3-input":
        return _submit_inputs(root, manifest, values["outputs"], log)
    if action == "step3-semantics":
        prepared = _prepare_semantics(root, manifest, log)
        if prepared.get("design"):
            log("正在生成本体草稿。")
            _checked(_design_report(root, data, None, preview=True), log)
        return prepared
    if action in ("step3-preview", "step3-submit"):
        return _design_report(root, data, design, preview=action == "step3-preview")
    if action == "calculation-plan":
        return calculation_plan.calculate(root)
    if action == "calculation-batch":
        from excel_to_act.steps.calculation_batch import BatchTrialBlocked, run_batch_trial

        if "recommendation" not in fields:
            return run_batch_trial(root, int(values["workers"]), log)
        from excel_to_act.steps.calculation_execution import unavailable

        recommendation = fields["recommendation"]
        if not isinstance(recommendation, dict):
            return unavailable("invalid_request")
        try:
            return run_batch_trial(root, int(values["workers"]), log, recommendation=recommendation)
        except BatchTrialBlocked as exc:
            return exc.result
    if action == "step4-generate":
        return _generate(root, log)
    if action == "step4-numeric-preview":
        return discover_active_trace(root, formualizer_preview=True)
    if action == "step5-baseline":
        return _baseline(root, log)
    if action == "step5-variations":
        return _variations(root, log)
    if action == "step6-candidate":
        return _candidate(root, values["version"], log)
    if action == "step6-deliver":
        return seven_stage.deliver(root)
    if action == "step7-report":
        return step7.create_conversion_report(root)
    raise ValueError("未知转换操作。")
