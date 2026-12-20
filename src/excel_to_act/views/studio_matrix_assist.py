"""Stage 3 evidence and validated draft-only corrections for the Studio drawer."""

from pathlib import Path
from tempfile import TemporaryDirectory
from math import isfinite

from openpyxl import load_workbook

from excel_to_act.steps import conversion_workflow as wf
from excel_to_act.views import studio_actions as actions, studio_codex as codex


def context(data):
    matrix = data["live"].get("matrix") or {}
    fields = ("address", "name", "base", "options", "bounds", "allowed", "whole", "dynamic", "literalChoices")
    inputs = [{k: i[k] for k in fields if k in i} for i in matrix.get("inputs", []) if i["enabled"]]
    result = {"outputs": matrix.get("outputs", []), "inputs": inputs, "cases": matrix.get("cases", []),
              "matrix_review": matrix.get("review"), "submitted_as_revision": matrix.get("submitted")}
    view = data.get("inputBoundary")
    if view:
        boundary = {"revision": view["revision"], "report_status": view["status"],
                    "workflow_state": (view.get("guide") or {}).get("status"),
                    "agent_decision": (view.get("agent") or {}).get("decision"),
                    "human_decision": (view.get("human") or {}).get("decision"),
                    "review": (view.get("agent") or {}).get("message")}
        if view.get("jsonPath") and view.get("jsonSha256"):
            path = Path(view["jsonPath"])
            if wf.hash_file(path) != view["jsonSha256"]:
                raise ValueError("步骤报告已变化，请刷新后重新复核。")
            report = wf.read_json(path)
            boundary.update(partition=codex._matrix_partition(report), coverage=report.get("input_coverage"),
                            open_questions=report.get("open_questions", [])[:10])
        result["submitted_boundary"] = boundary
    return result


def excel_checks(manifest, matrix, log):
    from excel_to_act.steps.step5.scenario_excel import capture_scenarios

    source = manifest["source"]
    path = Path(source["step1_source_copy_path"])
    if wf.hash_file(path) != source["workbook_sha256"] or matrix["binding"][0] != source["workbook_sha256"]:
        raise ValueError("工作簿已变化，请重新提取。")
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        targets = {name: actions._selector_address(book, name) for name in matrix["outputs"]}
    finally:
        book.close()
    base = {i["address"]: i["base"] for i in matrix["inputs"] if i["enabled"]}
    cases = [{"case_id": row["id"], "inputs": {**base, **row["values"]}, "targets": targets, "rates": {}}
             for row in matrix["cases"]]
    log(f"Excel · {len(cases)} × {len(targets)}")
    checks = {"case_count": len(cases), "numeric_output_count": 0, "invalid_outputs": {},
              "validation_pass_count": dict.fromkeys(base, 0), "invalid_inputs": {}, "same_as_baseline": []}
    with TemporaryDirectory(prefix="studio-matrix-check-") as tmp:
        folder = Path(tmp)
        capture_scenarios(path, cases, [], output=folder, check_validation=True)
        for scenario in cases:
            name = scenario["case_id"]
            row = wf.read_json(folder / f"{name}.json")
            if row["source_sha256"] != source["workbook_sha256"]:
                raise ValueError("工作簿已变化，请重新提取。")
            for key, valid in row["validation"].items():
                if valid is True:
                    checks["validation_pass_count"][key] += 1
                elif valid is False:
                    checks["invalid_inputs"].setdefault(name, []).append(key)
            for key, value in row["targets"].items():
                if type(value) in (int, float) and isfinite(value):
                    checks["numeric_output_count"] += 1
                else:
                    checks["invalid_outputs"].setdefault(name, []).append(key)
            if name == "saved":
                baseline = row["targets"]
            elif row["targets"] == baseline:
                checks["same_as_baseline"].append(name)
    return checks


_TEXT = codex._TEXT
_STRINGS = {"type": "array", "items": _TEXT}
_FIX = codex._schema(
    answer=_TEXT, disable=_STRINGS, remove=_STRINGS,
    upsert={"type": "array", "items": codex._schema(
        id=_TEXT, kind={"type": "string", "enum": ["single", "combined", "boundary", "random"]},
        values={"type": "array", "items": codex._schema(address=_TEXT, value=_TEXT)})},
)


def repaired(matrix, changes):
    from excel_to_act.views.studio_matrix import _validate_cases

    active = {i["address"]: i for i in matrix["inputs"] if i["enabled"]}
    disabled = set(changes["disable"])
    rows = {row["id"]: row for row in matrix["cases"]}
    removed = set(changes["remove"])
    if disabled - active.keys() or removed - rows.keys() or "saved" in removed:
        raise ValueError("请核对修订涉及的输入和情景。")
    for name in removed:
        del rows[name]
    edited = set()
    for row in changes["upsert"]:
        name = row["id"]
        if name == "saved" or name in removed or name in edited:
            raise ValueError("请核对修订涉及的输入和情景。")
        edited.add(name)
        values = {}
        for change in row["values"]:
            key, value = change["address"], change["value"]
            if key not in active or key in disabled or key in values or not isinstance(value, str):
                raise ValueError("请核对修订涉及的输入和情景。")
            base = active[key]["base"]
            if type(base) is bool:
                value = {"true": True, "false": False}.get(value.lower())
            elif type(base) is not str:
                value = float(value)
            values[key] = value
        rows[name] = {"id": name, "kind": row["kind"], "values": values}
    inputs = [{**i, "enabled": False} if i["address"] in disabled else i for i in matrix["inputs"]]
    proposal = {**matrix, "inputs": inputs, "cases": list(rows.values())}
    _validate_cases(proposal, proposal["cases"], complete=True)
    return proposal


def diagnose(data, matrix, message, language, checks):
    if not isinstance(message, str) or len(message) > 4000:
        raise ValueError("Codex 消息长度不能超过 4000 字符。")
    result = codex._invoke({
        "task": "诊断第三步工作台。区分情景草稿和已提交的输入边界版本，结合实际检查和复核意见解释原因及下一步。"
                "输入边界只确认候选目录，确认后才能 source-trace，不等于完成全覆盖。"
                "unverified 表示尚未重新核验依赖，不表示未审批。按 agent_decision、human_decision 说明已有记录，"
                "旧版本审批不适用于新草稿。不要替用户选择覆盖旧版还是沿用已确认版本。"
                "仅针对证据明确或用户指定的情景问题返回最小修订。无须修改或需澄清时各数组为空。"
                "disable 是停用字段地址，remove 是删除情景 ID，upsert 是新增或替换的整行变化值，"
                "未列字段取基线。禁止改 saved 行或输出，保留未涉及的手工情景。停用字段须同步移除所有相关变化。"
                "每个启用字段必须有单独变化，多个字段须有联合变化。绝不提交或审批。"
                "Excel 检查为副本实算。validation_pass_count 仅统计有规则且通过的次数，缺失不等于失败。"
                "同基线不一定是错误，不要臆造业务限制或声称完成 Python 对账。",
        "language": language, "message": message, "current": context(data), "excel_checks": checks,
    }, response_schema=_FIX)
    if not isinstance(result, dict) or not codex._short_text(result.get("answer"), 10000):
        raise ValueError("Codex 的回复缺少有效结论。")
    response = {"answer": result["answer"], "checks": checks, "revision": matrix["revision"]}
    if any(result.get(k) for k in ("disable", "remove", "upsert")):
        try:
            changes = {k: result[k] for k in ("disable", "remove", "upsert")}
            proposal = repaired(matrix, changes)
            if changes["disable"] or proposal["cases"] != matrix["cases"]:
                response.update(changes=changes, cases=proposal["cases"])
        except (KeyError, TypeError, ValueError) as exc:
            response["error"] = str(exc)
    return {"diagnosis": response}
