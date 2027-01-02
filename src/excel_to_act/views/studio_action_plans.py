"""Preview existing Studio operations, then queue only a confirmed, current plan."""

from contextlib import closing
from datetime import datetime, timezone
import json
from pathlib import Path
import secrets
from tempfile import TemporaryDirectory
from uuid import UUID

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from excel_to_act.ingest.shared_formulas import load_formula_workbook
from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_actions as actions, studio_drafts as drafts, studio_matrix as matrix
from excel_to_act.workbench.evidence import _step_id, stage_report


_MATRIX_ACTIONS = {
    "matrix-generate": ("生成情景草稿", "generate", "scenario-selection"),
    "matrix-case": ("修改情景草稿", "save", "scenario-case"),
    "matrix-review": ("复核情景矩阵", "review", "scenario-review"),
    "matrix-submit": ("提交情景输入边界", "confirm", "input-boundary"),
}
_REVIEW_ACTIONS = {"agent-review": "Codex 独立复核", "human-approve": "人工批准", "human-reject": "人工退回"}
_REPORT_VIEWS = {"report": "mdSha256", "json": "jsonSha256", "submitted": "jsonSha256",
                 "approvals": "jsonSha256", "evidence": "jsonSha256"}
_REVIEW_VIEW_CHANGED = "正在查看的报告仅供查阅。请打开当前报告后再复核或审批。"
_FORMAL_RUNS = {"step3-input", "step3-submit", "step5-baseline", "step5-variations", "step6-deliver",
                "step1-rerun", "step2-index", "step4-generate", "step6-candidate", "step7-report", "verify-inputs"}
_REPLACEMENTS = {"step2-index", "step3-input", "matrix-submit", "step3-submit", "calculation-plan", "step4-generate",
                 "step5-baseline", "step5-variations", "step6-candidate", "step7-report", "human-reject"}
_STEPS = (1, 2, 3, 0, 4, 5, 6, 7)


def _stage(data, stage):
    return data["calculation"] if stage == 0 else data["stages"][stage - 1]


def _report_kind(stage, state):
    if stage == 3:
        return "input-boundary" if state.get("boundaryOnly") else "design-report"
    return "completed-step" if stage else "calculation"


def _catalog(data, stage):
    live, state = data["live"], _stage(data, stage)
    specs = {item["id"]: item for item in live["actions"]
             if item["stage"] == stage and not item.get("disabledReason")}
    result = {key: item["label"] for key, item in specs.items()}
    if data["origin"] == "native" and stage == 3:
        draft = live.get("matrix") or {}
        if data["source"].get("workbook_sha256"):
            result["verify-inputs"] = "识别并实算验证输入"
        if "step3-input" in specs:
            result["matrix-generate"] = _MATRIX_ACTIONS["matrix-generate"][0]
            if draft and not draft.get("published"):
                result.update({key: _MATRIX_ACTIONS[key][0] for key in ("matrix-case", "matrix-review")})
                if not draft.get("submitted") and (draft.get("review") or {}).get("decision") == "approve":
                    result["matrix-submit"] = _MATRIX_ACTIONS["matrix-submit"][0]
        if data.get("ontology") and data.get("designDraft") and state["status"] != "stale":
            result["ontology-edit"] = "修改本体草稿"
    guide = state.get("guide") or {}
    if stage and state.get("jsonSha256") and state.get("mdSha256"):
        result.update({key: _REVIEW_ACTIONS[key] for key, status in (
            ("agent-review", "review"), ("human-approve", "approve"), ("human-reject", "reject"))
                       if guide.get(status)})
    return result


def review_view_changed(data, stage, displayed):
    if displayed is None:
        return False
    state = _stage(data, stage)
    if not isinstance(displayed, dict) or not isinstance(displayed.get("view"), str):
        return True
    digest = state.get(_REPORT_VIEWS.get(displayed["view"]))
    return not (displayed.get("stage") == stage and type(displayed.get("revision")) is int
                and displayed["revision"] == state.get("revision") and state["status"] != "stale"
                and digest and displayed.get("digest") == digest)


def conversation_actions(data, stage, displayed=None):
    state = _stage(data, stage)
    available = _catalog(data, stage)
    result = {"available": available, "report": _report_kind(stage, state) if stage else None}
    if review_view_changed(data, stage, displayed):
        result.update(reviewBlocked=_REVIEW_VIEW_CHANGED,
                      available={key: label for key, label in available.items() if key not in _REVIEW_ACTIONS})
    return result


def _versions(data, stage):
    live, report = data["live"], _stage(data, stage)
    return {"manifest": live["manifest"], "source": data["source"].get("workbook_sha256"),
            "fingerprint": data["fingerprint"], "version": live["version"],
            "matrixRevision": (live.get("matrix") or {}).get("revision"),
            "reportRevision": report.get("revision"), "reportStatus": report["status"],
            "reportJson": report.get("jsonSha256"), "reportMarkdown": report.get("mdSha256")}


def action_field_value_fits(action, name, value):
    if not isinstance(value, str):
        return False
    if action != "calculation-batch" or name != "recommendation":
        return len(value) <= 2000
    # The compact action can escape 128 × 128 input-name characters at 12 bytes each.
    limit = 256 * 1024
    try:
        return len(value) <= limit and len(value.encode("utf-8")) <= limit
    except UnicodeError:
        return False


def _fields(intent):
    if not isinstance(intent, dict) or not isinstance(intent.get("id"), str):
        raise ValueError("请选择工作流操作。")
    fields = intent.get("fields", {})
    if (
        not isinstance(fields, dict)
        or len(fields) > 64
        or any(
            not isinstance(k, str)
            or len(k) > 250
            or not action_field_value_fits(intent["id"], k, v)
            for k, v in fields.items()
        )
    ):
        raise ValueError("请核对改动字段和取值。")
    return fields


def _checked_source(manifest, data):
    source = Path(manifest["source"]["step1_source_copy_path"])
    if workflow.hash_file(source) != data["source"]["workbook_sha256"]:
        raise ValueError("工作簿已变化，请重新提取。")
    return source


def _formula_outputs(workbook, selections):
    targets = {}
    for canonical, address in selections:
        sheet, cell = address.rsplit("!", 1)
        if address in targets or workbook[sheet][cell].data_type != "f":
            raise ValueError(f"请选择不同的公式输出 · {address}")
        targets[address] = canonical if "!" not in canonical else address
    return list(targets.values())


def _source_formula_outputs(source, names):
    with closing(load_workbook(source, read_only=True)) as workbook:
        selections = [actions._selector_target(workbook, name) for name in names]
    last_row = max(coordinate_to_tuple(address.rsplit("!", 1)[1])[0] for _, address in selections)
    with closing(load_formula_workbook(source, read_only=True, row_limit=last_row)) as workbook:
        return _formula_outputs(workbook, selections)


def _selections(root, data, fields, intent):
    _, manifest = workflow.load_workflow(root)
    source = _checked_source(manifest, data)
    inputs, outputs = intent.get("inputs"), intent.get("outputs")
    if (not inputs or not outputs or not all(isinstance(items, list) and len(items) <= 64
            and all(isinstance(value, str) and 0 < len(value) <= 250 for value in items)
            for items in (inputs, outputs)) or fields.keys() - set(inputs)):
        raise ValueError("请选择明确的 Excel 输入地址和输出名称或地址。")
    workbook = load_formula_workbook(source)
    try:
        selected = {}
        for name in inputs:
            _, address = actions._selector_target(workbook, name)
            sheet, cell = address.rsplit("!", 1)
            item = workbook[sheet][cell]
            if address in selected or item.data_type in ("f", "e") or not matrix._compatible(item.value, item.value):
                raise ValueError(f"请选择不同的源标量 · {address}")
            limits = matrix._limits(item)
            options, _ = matrix._options(item, limits)
            if name in fields:
                options = [matrix._parse_option({"base": item.value}, value) for value in fields[name].splitlines()]
            if (not 1 <= len(options) <= 6
                    or not all(matrix._valid_option({"base": item.value, **limits}, value) for value in options)):
                raise ValueError(f"请提供 1 至 6 个符合 Excel 源类型和校验规则的变化值 · {address}")
            selected[address] = list(dict.fromkeys(options))
        outputs = _formula_outputs(workbook, [actions._selector_target(workbook, name) for name in outputs])
    finally:
        workbook.close()
    with TemporaryDirectory(prefix="studio-selection-") as scratch:
        _, _, catalog = actions._draft_inputs(root, manifest, "\n".join(outputs), lambda _: None, scratch=Path(scratch))
        missing = set(selected) - set(matrix._raw_input_addresses(workflow.read_json(catalog)))
        if missing:
            raise ValueError("所选单元格不是这些输出依赖的源输入 · " + ", ".join(sorted(missing)))
    return selected, outputs


def _preview(root, data, stage, intent, *, message=""):
    fields, live = _fields(intent).copy(), data["live"]
    key, state = intent["id"], _stage(data, stage)
    label = _catalog(data, stage).get(key)
    if not label:
        raise ValueError("当前步骤或状态不支持该操作。")
    scope = {"object": key}
    kind = _report_kind(stage, state)
    effects = []
    before = {"status": state["status"], "revision": state.get("revision")}
    after = {"action": label}
    formal = key in _FORMAL_RUNS or key in _REPLACEMENTS or key == "human-approve"
    if key in _MATRIX_ACTIONS:
        matrix_label, op, kind = _MATRIX_ACTIONS[key]
        draft = live.get("matrix") or {}
        body = {"op": op, "revision": draft.get("revision", ""), "confirmed": True}
        operation = "matrix"
        scope["object"] = matrix_label
        if key == "matrix-generate":
            selected, outputs = _selections(root, data, fields, intent)
            before = {"outputs": draft.get("outputs", []),
                      "inputs": {row["address"]: row["options"] for row in draft.get("inputs", []) if row["enabled"]},
                      "cases": len(draft.get("cases", [])), "review": (draft.get("review") or {}).get("decision")}
            after = {"outputs": outputs, "inputs": selected}
            body.update(outputs="\n".join(outputs), inputs=list(selected), options=selected)
            effects.extend(["replace-draft", "clear-matrix-review"] if draft else ["new-draft"])
        elif key == "matrix-case":
            if fields.keys() != {"case", "address", "value"} or fields["case"] == "saved":
                raise ValueError("请选择一个可编辑的情景值。")
            address, case_id = fields["address"], fields["case"]
            item = next((row for row in draft["inputs"] if row["address"] == address and row["enabled"]), None)
            cases = [{**row, "values": row["values"].copy()} for row in draft["cases"]]
            case = next((row for row in cases if row["id"] == case_id), None)
            if item is None or case is None:
                raise ValueError("情景或输入已变化，请重新选择。")
            value = matrix._parse_option(item, fields["value"])
            previous = case["values"].get(address, item["base"])
            if value == previous:
                raise ValueError("草稿已经使用该取值。")
            if value == item["base"]:
                case["values"].pop(address, None)
            else:
                case["values"][address] = value
            matrix._validate_cases(draft, cases, complete=False)
            scope.update(object=address, case=case_id)
            before, after = {"value": previous}, {"value": value}
            body["cases"] = cases
            effects.append("clear-matrix-review")
        else:
            if fields and (key != "matrix-review" or fields != {"excel": "true"}):
                raise ValueError("此操作没有可编辑的字段。")
            if fields:
                body["excel"] = True
                effects.append("native-excel")
            matrix._validate_cases(draft, draft["cases"], complete=True)
            before = {"outputs": draft["outputs"], "cases": len(draft["cases"]),
                      "review": (draft.get("review") or {}).get("decision")}
            after = {"review": "Codex", "excel": bool(fields)} if key == "matrix-review" else {"report": "input-boundary"}
            formal = formal or bool(fields)
    elif key == "verify-inputs":
        outputs = intent.get("outputs", [])
        if fields or len(outputs) > 1 or any(value not in message for value in outputs):
            raise ValueError("请提供一个明确的公式输出名称或地址。")
        _, manifest = workflow.load_workflow(root)
        if not manifest["source"].get("step1_source_copy_path"):
            raise ValueError("当前项目没有可用于实算验证的封存工作簿。")
        source = _checked_source(manifest, data)
        if outputs:
            outputs = _source_formula_outputs(source, outputs)
        scope.update(object=outputs[0] if outputs else label)
        after = {"outputs": outputs, "excel": True}
        effects.extend(["native-excel", "input-verification-evidence"])
        if not outputs:
            effects.append("choose-verification-output")
        operation, body = "verify-inputs", {"selectors": outputs, "message": message}
    elif key == "ontology-edit":
        if fields.keys() != {"object", "field", "value"} or not fields["value"].strip():
            raise ValueError("请核对本体对象、字段和取值。")
        obj, field, value = fields["object"], fields["field"], fields["value"]
        packet = live["draft"] or drafts.empty_packet(data)
        current = drafts.edited_design(data, packet)
        previous = drafts.metadata_value(data, current, obj, field)
        if previous == value:
            raise ValueError("草稿已经使用该取值。")
        packet = {**packet, "log": [*packet["log"], {"key": obj, "changes": {field: value},
                    "time": datetime.now(timezone.utc).isoformat(), "reason": "Studio conversation"}]}
        drafts.edited_design(data, packet)
        kind = "ontology-draft"
        scope.update(object=obj, field=field)
        before, after = {"value": previous}, {"value": value}
        operation, body = "save", {"packet": packet}
    elif key in _REVIEW_ACTIONS:
        target = "boundary" if kind == "input-boundary" else stage
        report = stage_report(data, target)
        if report["revision"] != state["revision"]:
            raise ValueError("请选择当前报告。")
        scope.update(object=kind)
        before = {**before, **{role: report[role]["decision"] for role in ("agent", "human", "delegate", "typesafe")
                              if report.get(role)}}
        if key == "agent-review" and not fields:
            operation, body = "agent", {"mode": "stage-review", "stage": target}
            after = {"review": "Codex"}
        elif key in ("human-approve", "human-reject") and not fields.keys() - {"reason"}:
            decision = key.removeprefix("human-")
            reason = fields.get("reason", "").strip()
            operation, body = "decision", {"stage": target, "decision": decision, "reason": reason}
            after = {"human": decision, "reason": reason}
        else:
            raise ValueError("请核对复核依据。")
    else:
        spec = next(item for item in live["actions"] if item["id"] == key)
        if key == "step3-input" and not fields and intent.get("outputs"):
            fields = {"outputs": "\n".join(intent["outputs"])}
        raw_recommendation = (
            fields.pop("recommendation", None) if key == "calculation-batch" else None
        )
        if key == "calculation-batch" and not (raw_recommendation or "").strip():
            raise ValueError(
                "受控试算预览需要当前执行建议。请启用项目查询后重新获取建议。第 5 步提供使用原设置的人工批量试算。"
            )
        values = actions.action_fields(spec, fields)
        operation, body = "run", {"action": key, "fields": values}
        if raw_recommendation is not None:
            from excel_to_act.steps.calculation_execution import prepare_trial

            try:
                recommendation = json.loads(raw_recommendation)
            except ValueError:
                recommendation = None
            _, advice, _ = prepare_trial(root, recommendation, int(values["workers"]))
            body["recommendation"] = recommendation
            after.update(
                workers=values["workers"],
                strategy=advice["decision"]["selected"],
                memoryBytes=advice["request"]["memory_bytes"],
                requestCount=advice["request_count"],
            )
        elif key == "step3-input":
            kind = "input-boundary"
            boundary = data.get("inputBoundary") or {}
            before = {"outputs": boundary.get("boundaryOutputs", []), "revision": boundary.get("revision")}
            outputs = [name.strip() for name in values["outputs"].splitlines() if name.strip()]
            if outputs:
                _, manifest = workflow.load_workflow(root)
                source = _checked_source(manifest, data)
                outputs = _source_formula_outputs(source, outputs)
                values["outputs"] = "\n".join(outputs)
            after = {"outputs": outputs or before["outputs"], "report": kind}
            if not after["outputs"]:
                raise ValueError("请选择输出名称或地址。")
        elif key in ("step3-preview", "step3-submit"):
            kind = "design-report"
            after = {**after, "draftVersion": live["version"]}
        elif values:
            after = {**after, **values}
        if key in ("step5-baseline", "step5-variations"):
            effects.append("native-excel")
            before = {**before, "modelRevision": _stage(data, 4)["revision"],
                      "designRevision": _stage(data, 3)["revision"],
                      "cases": 1 if key == "step5-baseline" else _stage(data, 3).get("caseCount")}
        elif key == "step3-semantics" and (count := state.get("caseCount")):
            before = {**before, "cases": count}
            effects.append("native-excel")
            formal = True
        elif key == "step4-generate":
            effects.append("external-excel")
    if key in ("step3-input", "matrix-submit") and state.get("revision") and not state.get("boundaryOnly"):
        decisions = {role: state[role]["decision"] for role in ("agent", "human", "delegate", "typesafe") if state.get(role)}
        before.update(designRevision=f"R{state['revision']}", designApprovals=decisions)
        effects.append("replace-current-design")
        if "approve" in decisions.values():
            effects.append("retire-design-approvals")
    downstream = [number for number in _STEPS[_STEPS.index(stage) + 1:] if _stage(data, number).get("revision")]
    if key in _REPLACEMENTS:
        if downstream:
            effects.append("invalidate-downstream")
        if stage != 7 and workflow.load_workflow(root)[1].get("delivery"):
            effects.append("invalidate-delivery")
    if key in ("matrix-generate", "matrix-case", "matrix-review", "ontology-edit", "step3-preview"):
        effects.append("draft-only")
    preview = {"project": live["project"], "step": _step_id(stage), "stage": stage, "action": key, "label": label,
               "scope": {**scope, "report": kind}, "formal": formal, "versions": _versions(data, stage),
               "before": before, "after": after, "effects": effects,
               "downstream": downstream if key in _REPLACEMENTS else [],
               "recovery": {"stage": stage, "report": kind, "detail": (state.get("guide") or {}).get("detail")}}
    return preview, operation, body


class ActionPlans:
    def __init__(self, studio):
        self.studio = studio
        self.sessions = {}
        self.receipts = {}

    def _session(self, project, session):
        current = self.sessions.get(session)
        if current and current[0] == project:
            return current[1]
        raise PermissionError("操作会话已变更，请在当前项目重新预览。")

    def _register(self, plans, prepared, grant, request, locale):
        preview, operation, body = prepared
        for plan in reversed(list(plans.values())):
            card = plan["card"]
            if (
                card["status"] == "pending"
                and plan["grant"] == grant
                and plan["body"].get("recommendation") == body.get("recommendation")
                and all(card[key] == val for key, val in preview.items())
            ):
                if request and not card["request"]:
                    card["request"] = request
                return card.copy()
        id = secrets.token_hex(16)
        card = {**preview, "id": id, "status": "pending", "request": request}
        plans[id] = {"card": card, "operation": operation, "body": {**body, "language": locale, "locale": locale},
                     "grant": grant}
        return card.copy()

    def from_turn(self, root, data, stage, intent, context):
        project = data["live"]["project"]
        session, request, body, plans = context
        if intent["id"] in _REVIEW_ACTIONS and review_view_changed(data, stage, body.get("displayedReport")):
            raise ValueError(_REVIEW_VIEW_CHANGED)
        prepared = _preview(root, data, stage, intent, message=body["message"])
        with self.studio.lock:
            if self._session(project, session) is not plans:
                raise PermissionError("操作会话已变更，请在当前项目重新预览。")
            grant = body.get("mcpGrant") if body.get("useMcp") is True else None
            if body.get("useMcp") is True:
                self.studio._check_excel_grant(grant, project, data["live"]["manifest"])
            return self._register(plans, prepared, grant, request,
                                  "en" if body.get("locale") == "en" else "zh-CN")

    def _current(self, project, plan):
        card = plan["card"]
        if plan["grant"] is not None:
            self.studio._check_excel_grant(plan["grant"], project, card["versions"]["manifest"])
        current = self.studio.snapshot(project, include_batch_order=False)
        stage = card["stage"]
        if (_versions(current, stage) != card["versions"] or _step_id(stage) != card["step"]
                or card["action"] not in _catalog(current, stage)):
            raise ValueError("工作流、报告或草稿版本已更新，请重新生成预览。")
        return current

    def _public(self, plan):
        card = plan["card"]
        job = plan.get("job")
        if not job:
            return card.copy()
        status = job.state["status"]
        result = job.state.get("result", {})
        shown = {}
        if status == "done" and card["action"] == "step3-preview" and result.get("markdown"):
            shown = {"markdown": result["markdown"], "ontologyReady": bool(result.get("ontologyReady"))}
        if status == "done" and card["action"] == "step1-rerun" and result.get("project"):
            shown = {"project": result["project"]}
        if status == "done" and card["action"] == "verify-inputs":
            shown = {"recommendation": result["answer"]}
        if card["action"] == "calculation-batch":
            if status == "done" and result.get("execution"):
                shown = {
                    "execution": result["execution"],
                    "calculationBatch": result["calculationBatch"],
                }
            elif status == "error" and result.get("reason_code"):
                shown = {
                    key: result[key]
                    for key in ("reason_code", "reason", "reason_zh")
                    if key in result
                }
        if status == "done" and card["action"] in ("matrix-review", "agent-review"):
            review = result.get("review", {}) if card["action"] == "matrix-review" else result
            if review.get("decision") in ("approve", "reject", "uncertain"):
                shown["review"] = {key: review[key] for key in ("decision", "answer", "checks") if key in review}
        return {**card, "status": status if status in ("done", "error") else "running",
                "job": {"id": job.id, "status": status, "error": job.state.get("error"),
                        "logs": job.state["logs"][-8:], **({"result": shown} if shown else {})}}

    def post(self, body):
        project, session, action = body["project"], body.get("session"), body.get("action")
        if not isinstance(session, str) or str(UUID(session)) != session:
            raise ValueError("无效的操作会话。")
        with self.studio.lock:
            if action == "open":
                if project not in self.studio.list_projects():
                    raise ValueError("未找到工作流项目。")
                if self.sessions.get(session, (None,))[0] != project:
                    self.sessions[session] = (project, {})
                return {}
            if action == "close":
                if self.sessions.get(session, (None,))[0] == project:
                    del self.sessions[session]
                return {}
            plans = self._session(project, session)
            if action == "preview":
                if body.get("step") != _step_id(3) or not isinstance(body.get("intent"), dict) or (
                        body["intent"].get("id") != "matrix-case"):
                    raise ValueError("当前视图没有可预览的操作。")
                root = self.studio.root(project)
                data = self.studio.snapshot(project, include_batch_order=False)
                versions = _versions(data, 3)
                if any(body.get(k) != versions[k] for k in ("manifest", "fingerprint", "version", "matrixRevision")):
                    raise ValueError("工作流或草稿版本已更新，请刷新后重新预览。")
                grant = body.get("mcpGrant")
                if grant is not None:
                    self.studio._check_excel_grant(grant, project, versions["manifest"])
                prepared = _preview(root, data, 3, body["intent"])
                return {"plan": self._register(plans, prepared, grant, None, "zh-CN")}
            if action not in ("state", "confirm", "cancel") or not isinstance(body.get("id"), str):
                raise ValueError("无效的预览请求。")
            receipt_key = project, session, body["id"]
            plan = plans.get(body["id"]) or self.receipts.get(receipt_key)
            if plan is None:
                return {"plan": {"id": body["id"], "status": "unavailable"}}
            card = plan["card"]
            if card["status"] != "pending":
                return {"plan": self._public(plan)}
            if plan["grant"] is not None:
                try:
                    self.studio._check_excel_grant(plan["grant"], project, card["versions"]["manifest"])
                except PermissionError as exc:
                    card.update(status="invalidated", reason=str(exc))
                    return {"plan": card.copy()}
            if action == "state":
                return {"plan": card.copy()}
            if action == "cancel":
                card["status"] = "cancelled"
                return {"plan": card.copy()}
            if body.get("confirmed") is not True or (card["formal"] and body.get("acknowledged") is not True):
                raise ValueError("请明确确认当前预览后执行。")
            if plan["operation"] == "decision" and not plan["body"]["reason"]:
                raise ValueError("请在对话中提供复核依据，再预览并确认。")
            root = self.studio.root(project)
            try:
                current = self._current(project, plan)
            except (OSError, ValueError) as exc:
                card.update(status="invalidated" if isinstance(exc, PermissionError) else "stale", reason=str(exc))
                return {"plan": card.copy()}
            if root in self.studio.active:
                raise ValueError("当前项目有任务正在执行")

            def execute(log):
                with self.studio.lock:
                    if self._session(project, session) is not plans:
                        raise PermissionError("操作会话已变更，请在当前项目重新预览。")
                    data = self._current(project, plan)
                if plan["operation"] == "save":
                    live = data["live"]
                    return {"version": drafts.persist(root, data, live["version"], plan["body"]["packet"])}
                if plan["operation"] == "verify-inputs":
                    body = plan["body"]
                    return self.studio._recommend_inputs(root, body["selectors"], body["message"], body["locale"],
                                                         log, origin="chat")
                return self.studio._execute(root, data, plan["operation"], plan["body"].copy(), log)

            receipt = self.studio._start_operation(root, current, plan["operation"], plan["body"], execute=execute)
            plan["job"] = self.studio.jobs[receipt["id"]]
            card["status"] = "running"
            self.receipts[receipt_key] = {"card": card, "job": plan["job"]}
            return {"plan": self._public(plan)}
