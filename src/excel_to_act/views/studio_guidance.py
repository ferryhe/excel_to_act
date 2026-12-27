"""Suggest the next Studio operation. Native commands still validate all evidence."""

from pathlib import Path

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.steps.calculation_plan import is_legacy
from excel_to_act.views.studio_design import design_path


def _annotate(root, state, manifest, revision):
    if not revision:
        return
    if state["status"] == "unverified":
        changed = workflow.upstream_revision_changes(manifest, revision)
        changed.extend(workflow.routed_rejections(manifest, state["stage"], revision))
        if changed:
            state.update(status="stale", reasons=changed)
    # Full status deliberately omits decisions on rejected revisions. Keep the reason visible.
    if state["status"] in ("unverified", "rejected"):
        delegation_error = None
        for receipt in revision.get("decisions", []):
            if (receipt.get("revision") == state["revision"]
                    and receipt.get("artifact_sha256") == state["jsonSha256"]
                    and receipt.get("artifact_md_sha256") == state["mdSha256"]):
                if receipt.get("reviewer") == "delegate":
                    try:
                        workflow._validate_delegated_receipt(root, manifest, state["stage"], revision, receipt)
                    except (OSError, ValueError, TypeError, KeyError) as exc:
                        delegation_error = str(exc)
                        continue
                state[receipt["reviewer"]] = workflow._receipt_summary(receipt)
        if delegation_error and state["status"] == "unverified" and not state.get("human"):
            state.update(status="stale", reasons=[delegation_error])


def _decision(state, role):
    return (state.get(role) or {}).get("decision")


def _recorded(state):
    if not state or state["status"] in ("stale", "blocked", "rejected", "variation_required"):
        return False
    if state["status"] != "unverified":
        return state["status"] in ("approved", "simulated_approved", "input_boundary_confirmed",
                                    "simulated_input_boundary_confirmed")
    return (_decision(state, "agent") == "approve"
            and (_decision(state, "human") == "approve" or
                 (not state.get("boundaryOnly") and any(_decision(state, role) == "approve"
                                                       for role in ("typesafe", "delegate"))))
            and not any(_decision(state, role) == "reject" for role in ("agent", "human", "typesafe", "delegate")))


def _guide(status, title, detail, **extra):
    return {"status": status, "title": title, "detail": detail, "review": False,
            "approve": False, "reject": False, **extra}


def _branch_gaps(root, source_hash, model_hash):
    """Last blocked matrix for this model, for display only."""
    try:
        row = workflow.read_json(root / "stage5" / "branch-gaps.json")
        if (isinstance(row, dict) and row.get("schema_version") == "step5.branch_gaps.v1"
                and source_hash and row.get("source_sha256") == source_hash
                and model_hash and row.get("stage4_artifact_sha256") == model_hash
                and all(type(row.get(k)) is int and row[k] >= 0
                        for k in ("cases", "outputs", "formulas", "differences", "covered", "outcomes", "exceptions"))
                and row["differences"] == 0 and row["cases"] and row["covered"] < row["outcomes"]
                and isinstance(row.get("gaps"), list) and row["gaps"]
                and all(isinstance(gap, dict) and isinstance(gap.get("arm"), str)
                        and isinstance(gap.get("cell"), str) for gap in row["gaps"])):
            return row
    except (OSError, ValueError):
        pass


def guide_workflow(root: Path, manifest: dict, data: dict):
    stages, boundary = data["stages"], data["inputBoundary"]
    if boundary and boundary["revision"]:
        boundary["boundaryOnly"] = True
        _annotate(root, boundary, manifest, workflow._input_boundary_revision(manifest))
    for state in stages:
        if state["revision"]:
            _annotate(root, state, manifest, workflow.current_revision(manifest, state["stage"]))
    validation = stages[4]
    if (data.get("design") or {}).get("execution_plan") and stages[3]["status"] == "stale" and validation["revision"]:
        if validation["status"] != "stale":
            validation.update(status="stale", reasons=["Model generation evidence is stale."])
        validation.pop("reconciliation", None)

    actions = data["live"]["actions"]
    matrix = bool(stages[3].get("caseCount"))
    prepared = design_path(root, manifest).is_file()
    delivered = data["activeDelivery"] if not data["reportsOnly"] else bool(manifest.get("delivery"))
    first_block = None
    calculation = data.get("calculation")
    legacy_plan = (calculation and calculation["status"] == "pass"
                   and is_legacy(calculation.get("summary") or {}))
    for state in stages:
        n = state["stage"]
        if n == 4 and calculation:
            if first_block:
                detail = "请先批准第 3 步设计报告。" if first_block == 3 else f"请先完成第 {first_block} 步的审批。"
                plan_guide = _guide("blocked", "等待上游完成", detail, next=first_block)
                for action in actions:
                    if action["stage"] == 0:
                        action["disabledReason"] = plan_guide["detail"]
            elif legacy_plan:
                plan_guide = _guide("complete", "旧版分类计划",
                                    "生成新模型前，请在第 4 步重新分类。已有模型仍可继续验证。",
                                    action="calculation-plan")
            elif calculation["status"] == "pass":
                detail = ("分类已写入本体。第 5 步将使用此版本生成代码。"
                          if calculation["summary"].get("classified_ontology") else "生成模型时将使用当前优化计划。")
                plan_guide = _guide("complete", "计算分类已完成", detail, next=4)
            elif calculation["status"] == "stale":
                plan_guide = _guide("stale", "优化计划已失效", "请按当前设计重新生成优化计划。", action="calculation-plan")
            else:
                plan_guide = _guide("pending", "待生成优化计划", "自动分析计算结构，无需再次审批。", action="calculation-plan")
            calculation["guide"] = plan_guide
            if not first_block:
                stages[2]["guide"]["next"] = 0
                if calculation["status"] != "pass" and not (state["revision"] and not manifest.get("calculation_plan")):
                    first_block = 0
        only_inputs = state.get("boundaryOnly")
        prior = first_block
        if n == 7 and not delivered and prior is None:
            prior = 6
        shown = prior + 1 if calculation and prior and prior >= 4 else prior
        blocked = (f"请先完成第 {shown} 步" + ("的内部交付。" if prior == 6 else "的审批。")) if prior else ""
        if prior == 0:
            blocked = "请先完成第 4 步计算分类。"
        if n == 4 and prior == 3 and stages[2].get("boundaryOnly"):
            blocked = "确认输入边界后，还需单独提交并批准第 3 步设计报告。"
        for action in actions:
            if action["stage"] != n:
                continue
            key = action["id"]
            reason = blocked
            if not reason and key in ("step3-semantics", "step3-preview", "step3-submit"):
                if not _recorded(boundary):
                    reason = "请先提交输入边界，完成 Codex 复核和人工确认。"
                elif key == "step3-semantics" and (not only_inputs or data["ontology"]):
                    reason = "已有设计可直接修改定义并预览。如需重新构建语义映射，请先重新提交并确认输入边界。"
                elif only_inputs and prepared and not data["ontology"] and key == "step3-preview":
                    action.update(label="建立本体", description="从已检查的语义映射生成可编辑的本体草稿。")
                elif only_inputs and prepared and not data["ontology"] and key == "step3-semantics":
                    action["label"] = "重新准备语义映射"
                elif (key == "step3-submit" and only_inputs and not data["ontology"]
                      or key != "step3-semantics" and not data["designDraft"] and not prepared):
                    reason = "请先建立本体，再审阅模型设计。"
            elif not reason and key == "step4-generate" and legacy_plan:
                reason = calculation["guide"]["detail"]
            elif not reason and key == "step5-baseline" and matrix:
                reason = "当前模型已包含完整场景，请运行场景矩阵。"
            elif not reason and key == "step5-variations" and not matrix:
                reason = "仅有保存情景。正式验收需要第 3 步已确认的变化场景和重新生成的模型。"
            elif not reason and key == "step6-deliver":
                if not _recorded(state):
                    reason = "交付前须对当前候选包完成独立复核与人工确认。"
                elif delivered:
                    reason = "已记录当前版本的交付，请核验交付状态。"
            if reason:
                action["disabledReason"] = reason

        preferred = {1: "step1-rerun", 2: "step2-index", 3: "step3-input", 4: "step4-generate",
                     5: "step5-variations" if matrix else "step5-baseline",
                     6: "step6-candidate", 7: "step7-report"}[n]
        if n == 3 and state["revision"]:
            preferred = "step3-input" if only_inputs else "step3-preview"
        if data["origin"] == "legacy" or (data["origin"] == "attached" and n < 6):
            guide = _guide("readonly", "只读报告", "此步骤沿用原工作流的记录。")
        elif prior is not None:
            guide = _guide("blocked", "等待上游完成", blocked, next=prior)
        elif n == 3 and not state["revision"]:
            guide = _guide("pending", "选择要验证的业务情景",
                           "完整对账请在下方生成矩阵草稿。仅核对保存值时，可直接提交输入边界。",
                           action="step3-input")
        elif (n == 5 and data["origin"] == "native"
              and (not state["revision"] or state.get("baselineOnly") or state["status"] in ("stale", "variation_required"))
              and (gaps := _branch_gaps(root, manifest["source"].get("workbook_sha256"), stages[3].get("jsonSha256")))):
            state["branchGaps"] = gaps
            guide = _guide("blocked", "数值对账通过，分支验证未通过",
                           "查看未覆盖的单元格，回到第 3 步补充情景或验证依据。", next=3)
        elif not state["revision"]:
            guide = _guide("pending", "待生成报告", "运行本步后可在这里查看报告和复核记录。", action=preferred)
        elif state["status"] == "stale" or not state["jsonSha256"] or not state["mdSha256"]:
            guide = _guide("stale", "报告已失效", "请检查来源或上游版本，重新生成当前报告。", action=preferred)
        elif state["status"] == "rejected" or any(_decision(state, r) == "reject" for r in ("agent", "human", "typesafe", "delegate")):
            if n == 3 and not only_inputs:
                preferred = "step3-submit"
            guide = _guide("rejected", "已退回", "请按复核意见修订后重新提交。原版本不能再次批准。", action=preferred)
        elif state.get("baselineOnly") or state["status"] == "variation_required":
            guide = _guide("baseline", "仅完成基线对账", "正式验收还需要已确认的完整变化场景矩阵。", next=3)
        elif state.get("reportStatus") in ("blocked", "fail", "failed", "not_ready"):
            guide = _guide("blocked", "报告未通过检查", "解决报告中的问题后重新运行。", action=preferred)
        elif _recorded(state):
            if only_inputs:
                detail = "追踪公式依赖，检查语义映射，生成可编辑的本体草稿。"
                if data["ontology"]:
                    detail = "预览并提交设计报告。通过 Codex 复核和人工审批后进入第 4 步。"
                elif prepared:
                    detail = "从已检查的语义映射生成可编辑的本体草稿。"
                guide = _guide("confirmed", "本体草稿已生成" if data["ontology"] else "输入边界已确认", detail,
                               action="step3-preview" if prepared else "step3-semantics")
            elif n == 6 and not delivered:
                guide = _guide("deliver", "待执行内部交付", "交付时会再次核验当前版本、审批和上游证据。",
                               action="step6-deliver", reject=True)
            elif data["reportsOnly"]:
                guide = _guide("recorded", "已记录复核结果", "尚未核验全部依赖。运行下一步时会重新检查审批。",
                               reject=True, **({"next": n + 1} if n < 7 else {}))
            else:
                guide = _guide("delivered" if n == 6 else "approved",
                               "交付已核验" if n == 6 else "审批已核验",
                               "可以进入下一步。" if n < 7 else "最终报告已完成审核。",
                               reject=True, **({"next": n + 1} if n < 7 else {}))
        elif _decision(state, "agent") == "approve":
            guide = _guide("human", "待人工确认", "请核对当前版本和复核依据，再决定通过或退回。",
                           approve=True, reject=True)
        else:
            guide = _guide("agent", "待 Codex 独立复核", "独立复核通过后才能人工批准。发现问题也可直接退回。",
                           review=True, reject=True)
        state["guide"] = guide
        if first_block is None and (only_inputs or state.get("baselineOnly") or not _recorded(state)):
            first_block = n

    if boundary:
        boundary["guide"] = (stages[2]["guide"] if boundary["revision"] == stages[2]["revision"] else
                             _guide("readonly", "输入边界记录", "此处仅供查阅。请在当前设计版本上进行审批。"))
