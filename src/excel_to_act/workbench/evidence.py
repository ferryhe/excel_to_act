"""Read the workflow's saved, hash-bound reports and scenario requests."""

from pathlib import Path

from excel_to_act.steps import conversion_workflow as conversion


def checked_path(ref: dict, label: str) -> Path:
    path = Path(ref["path"]).resolve()
    if not path.is_file() or conversion.hash_file(path) != ref["sha256"]:
        raise ValueError(f"{label}已丢失或发生变化。")
    return path


def stage_report(data, stage):
    if stage == "boundary":
        state = data["inputBoundary"]
    elif type(stage) is int and stage in conversion.V2_STAGES:
        state = data["stages"][stage - 1]
    else:
        raise ValueError("请选择步骤")
    if not state or not state["jsonSha256"] or not state["mdSha256"] or state["status"] == "stale":
        raise ValueError("尚无可复核的有效报告")
    return state


def report_text(report: dict, kind: str, expected_sha: str | None = None) -> str:
    if kind not in ("json", "md"):
        raise ValueError("请选择 JSON 或 Markdown 报告")
    digest = report[kind + "Sha256"]
    if expected_sha is not None and digest != expected_sha:
        raise ValueError("工作流已发生变化，请刷新")
    if kind == "md":
        return report["markdown"]
    raw = Path(report["jsonPath"]).read_bytes()
    if conversion.hash_bytes(raw) != digest:
        raise ValueError("报告已变化，请刷新")
    return raw.decode("utf-8")


def submitted_cases(data, log=None):
    design = data["designDraft"] or {}
    domain = design.get("tool_interface", {}).get("support_domain", {})
    if domain.get("status") != "exact_cases" or not data["inputBoundary"]:
        raise ValueError("当前设计没有可读取的情景。")
    boundary = data["inputBoundary"]
    path = checked_path({"path": boundary["jsonPath"], "sha256": boundary["jsonSha256"]}, "输入边界")
    sample = conversion.read_json(path)["sample_boundary"]
    names = {i["name"]: i["source_cells"][0] for i in sample["request_fields"] if len(i["source_cells"]) == 1}
    vectors = {i["name"]: i["source_extent"] for i in sample["external_vectors"]}
    groups = domain.get("variation_groups", {})
    inputs, cases = [], []
    if log:
        log("正在核对已提交的情景及费率证据。")
    for item, expected in zip(domain["cases"], sample["request_cases"], strict=True):
        if item["public_request"] != expected:
            raise ValueError("情景请求与输入边界不一致。")
        request = conversion.read_json(checked_path(expected, "情景请求"))
        raw = conversion.read_json(checked_path(item["raw_request"], "情景输入"))
        name = raw["scenario_id"]
        if names.keys() != request["inputs"].keys() or vectors.keys() != request["external_data"].keys():
            raise ValueError("当前矩阵只支持标量及绑定的外部向量。")
        values = {names[k]: v["values"] for k, v in request["inputs"].items()}
        rates = {vectors[k]: v["values"] for k, v in request["external_data"].items()}
        if not cases:
            base, baseline_rates = values, rates
            inputs = [{"address": address, "name": key, "base": base[address], "enabled": True, "options": []}
                      for key, address in names.items()]
        delta = {k: v for k, v in values.items() if base[k] != v}
        changed = {k: sum(a != b for a, b in zip(v, baseline_rates[k], strict=True))
                   for k, v in rates.items() if baseline_rates[k] != v}
        kind = "baseline" if not cases else "single" if len(delta) + len(changed) == 1 else "combined"
        kind = next((k for k in ("boundary", "random") if name in groups.get(k, [])), kind)
        cases.append({"id": name, "kind": kind, "values": delta, "changedVectors": changed})
    return {"inputs": inputs, "cases": cases, "outputs": [i["selector"] for i in design["targets"]],
            "seed": groups.get("seed"), "vectors": vectors, "published": data["stages"][2]["jsonSha256"]}
