"""Read the workflow's saved, hash-bound reports and scenario requests."""

import json
from pathlib import Path

from excel_to_act.steps import conversion_workflow as conversion
from excel_to_act.steps.step3.tools.interface import _artifact_path


_CATEGORIES = (
    ("workbook", "工作簿与提取", "Workbook and extraction"),
    ("sources", "索引与来源", "Index and sources"),
    ("inputs", "输入与情景", "Inputs and scenarios"),
    ("design", "本体与设计", "Ontology and design"),
    ("model", "计算模型", "Calculation model"),
    ("validation", "验证证据", "Validation evidence"),
    ("delivery", "交付与报告", "Delivery and reports"),
)
_STEP_CATEGORIES = {1: "workbook", 2: "sources", 3: "design", 0: "model", 4: "model",
                    5: "validation", 6: "delivery", 7: "delivery"}


class NoSavedScenarios(ValueError):
    """The verified report contains no submitted scenarios."""


def _step_id(stage):
    return f"step-{stage}" if stage else "calculation"


def _boundary(record):
    return Path(record["artifact"]["json"]).name == "input_boundary.json"


def _artifact(stage, record, view, current):
    category = "inputs" if stage == 3 and (_boundary(record) or view == "submitted") else _STEP_CATEGORIES[stage]
    kind = "md" if view == "report" else "json"
    return {"step": _step_id(stage), "category": category, "stage": stage, "view": view,
            "revision": record["revision"], "digest": record["artifact"][f"{kind}_sha256"],
            "path": (Path("workflow") / record["artifact"][kind]).as_posix(),
            "state": "current" if record["revision"] == current else "history"}


def _records(manifest, stage):
    if stage == 0:
        plan = manifest.get("calculation_plan")
        history = manifest.get("calculation_plan_history", [])
        return ([*history, plan], plan["revision"]) if plan else (history, None)
    entries = manifest.get("stages", {}).get(str(stage), {})
    return entries.get("revisions", []), entries.get("current_revision")


def _current_number(manifest, stage, record, current):
    if stage == 3 and _boundary(record):
        stored = conversion._input_boundary_revision(manifest)
        return stored["revision"] if stored else None
    return current


def workflow_workspace(root, manifest, data):
    """Read stable directory and step identifiers without opening artifact bodies."""
    stages = [row["stage"] for row in data["stages"]]
    if conversion.workflow_origin(manifest) == "native":
        stages.insert(3, 0)
    inherited = None
    if conversion.workflow_origin(manifest) == "attached" and data["stages"][0].get("revision"):
        inherited = conversion.load_workflow(Path(manifest["parent"]["root"]))[1]
    artifacts = []
    for stage in stages:
        source = inherited if inherited and 1 <= stage <= 5 else manifest
        records, current = _records(source, stage)
        for record in reversed(records):
            current_number = _current_number(source, stage, record, current)
            state = data.get("calculation") if stage == 0 else (
                data.get("inputBoundary") if _boundary(record) else data["stages"][stage - 1])
            views = ("report", "json", "submitted") if stage == 3 else ("report", "json")
            for view in views:
                item = _artifact(stage, record, view, current_number)
                if source is inherited:
                    item["workflow"] = Path(manifest["parent"]["root"]).parent.name
                if state and state["status"] == "stale" and item["state"] == "current":
                    item["state"] = "stale"
                if view == "submitted":
                    availability = "unknown"
                    if (state and state.get("revision") == item["revision"]
                            and state.get("jsonSha256") == item["digest"]):
                        availability = state.get("scenarioAvailability", "unknown")
                    item["scenarioAvailability"] = availability
                    if availability == "absent":
                        item["state"] = "missing"
                artifacts.append(item)

    def add(stage, category, view, digest, state, **location):
        artifacts.append({"step": _step_id(stage), "stage": stage, "category": category,
                          "view": view, "digest": digest, "state": state, **location})

    live = data.get("live") or {}
    source = manifest.get("source") or {}
    if live and data["origin"] == "native" and source.get("step1_source_copy_path") and source.get("workbook_sha256"):
        copy = Path(source["step1_source_copy_path"])
        location = ({"path": copy.relative_to(root.parent).as_posix()} if copy.is_relative_to(root.parent)
                    else {"record": "workflow/workflow.json#source.step1_source_copy_path"})
        add(1, "workbook", "excel", source["workbook_sha256"], "current", **location)
    matrix = live.get("matrix") or {}
    if matrix.get("revision") and not (matrix.get("submitted") or matrix.get("published")):
        add(3, "inputs", "matrix", matrix["revision"], "draft", path="workflow/studio-work/matrix.json")
    model = data.get("ontology") or {}
    if any(model.get(kind) for kind in ("inputs", "calculations", "outputs")):
        provenance = data.get("ontologyProvenance") or {}
        digest = provenance.get("classificationSha256") or provenance.get("sha256") or data["fingerprint"]
        state = "current" if provenance.get("kind") == "embedded" else "draft"
        location = {}
        if provenance.get("classificationSha256") and (manifest.get("calculation_plan") or {}).get("artifact"):
            location = {"path": (Path("workflow") / manifest["calculation_plan"]["artifact"]["ontology"]).as_posix()}
        elif provenance.get("path") and Path(provenance["path"]).is_relative_to(root.parent):
            location = {"path": Path(provenance["path"]).relative_to(root.parent).as_posix()}
        for view in ("graph", "overview"):
            add(3, "design", view, digest, state, **location)
    if live:
        for row in data["stages"]:
            if row.get("revision") and row.get("jsonSha256"):
                stage = row["stage"]
                category = "inputs" if row.get("boundaryOnly") else _STEP_CATEGORIES[stage]
                state = "stale" if row["status"] == "stale" else "current"
                for view in ("approvals", "evidence"):
                    add(stage, category, view, row["jsonSha256"], state, revision=row["revision"])
    return {"categories": [{"id": key, "title": title, "english": english}
                           for key, title, english in _CATEGORIES],
            "steps": [{"id": _step_id(stage), "stage": stage, "category": _STEP_CATEGORIES[stage]}
                      for stage in stages], "artifacts": artifacts}


def _saved_pair(root, record):
    pair = {}
    for kind in ("json", "md"):
        artifact = record["artifact"]
        try:
            raw = _artifact_path(root, artifact[kind]).read_bytes()
        except FileNotFoundError as exc:
            raise ValueError(f"已保存证据缺失 · {artifact[kind]}") from exc
        if conversion.hash_bytes(raw) != artifact[f"{kind}_sha256"]:
            raise ValueError(f"已保存证据摘要校验失败 · {artifact[kind]}")
        pair[kind] = raw.decode("utf-8")
    if not isinstance(json.loads(pair["json"]), dict):
        raise ValueError("已保存报告不是 JSON 对象。")
    return pair


def saved_report(root, stage, kind, revision, expected_sha, *, view=None, authorize=None, require_current=False):
    """Read an exact manifest record and verified pair without loading other reports."""
    boundary_view = stage == "boundary"
    if boundary_view:
        stage = 3
    if (stage not in (0, *conversion.V2_STAGES) or kind not in ("md", "json") or revision < 1
            or (view == "submitted" and (stage != 3 or kind != "json"))):
        raise ValueError("请选择已保存的报告版本。")
    stamp = conversion.hash_file(root / conversion.MANIFEST_NAME)
    if authorize:
        authorize(stamp)
    _, manifest = conversion.load_workflow(root)
    evidence_root, records_manifest = root, manifest
    if conversion.workflow_origin(manifest) == "attached":
        from excel_to_act.steps.seven_stage import require_parent

        parent = require_parent(root, manifest)
        if 1 <= stage <= 5:
            evidence_root, records_manifest = parent
    records, current = _records(records_manifest, stage)
    record = next((row for row in records if row["revision"] == revision), None)
    if not record:
        raise ValueError("工作流中没有此已保存版本记录。")
    if boundary_view and not _boundary(record):
        raise ValueError("请求版本不是输入边界。")
    if not expected_sha or record["artifact"][f"{kind}_sha256"] != expected_sha:
        raise ValueError("请求的摘要与已保存版本记录不符。")
    if require_current and (_current_number(records_manifest, stage, record, current) != revision
                            or conversion.stage_status(evidence_root, records_manifest, stage,
                                                       revision_override=record)["status"] == "stale"):
        raise ValueError("当前提交版本或其上游证据已失效。")
    pair = _saved_pair(evidence_root, record)
    result = pair[kind]
    if view == "submitted":
        design = json.loads(pair["json"])
        if _boundary(record):
            result = _scenario_cases(None, design, expected_sha)
        else:
            boundary = design.get("input_boundary_reference") or {}
            boundary_record = next((row for row in records if row["revision"] == boundary.get("revision")), None)
            if not boundary_record or not _boundary(boundary_record) or boundary.get("artifact") != boundary_record["artifact"]:
                raise ValueError("此设计版本没有可核验的已提交情景与输入边界。")
            # The formal Step 3 status already verifies its bound input boundary when that policy is active.
            if (require_current and not (records_manifest.get("input_boundary_required")
                                        and design.get("schema_version") == "step3.analysis_design.v1")
                    and conversion.stage_status(evidence_root, records_manifest, 3,
                                                revision_override=boundary_record)["status"] == "stale"):
                raise ValueError("设计绑定的已提交输入边界已失效。")
            checkpoint = _saved_pair(evidence_root, boundary_record)
            result = _scenario_cases(design.get("design") or {}, json.loads(checkpoint["json"]), expected_sha)
    if conversion.hash_file(root / conversion.MANIFEST_NAME) != stamp:
        raise ValueError("工作流已发生变化，请刷新")
    if authorize:
        authorize(stamp)
    artifact = _artifact(stage, record, view or ("report" if kind == "md" else "json"),
                         _current_number(records_manifest, stage, record, current))
    if view == "submitted":
        artifact["scenarioAvailability"] = "available"
    if evidence_root != root:
        artifact["workflow"] = evidence_root.parent.name
    return result, artifact, stamp


def checked_path(ref: dict, label: str) -> Path:
    path = Path(ref["path"]).resolve()
    if not path.is_file() or conversion.hash_file(path) != ref["sha256"]:
        raise ValueError(f"{label}已丢失或发生变化。")
    return path


def _checked_json(ref: dict, label: str):
    try:
        raw = Path(ref["path"]).read_bytes()
    except FileNotFoundError as exc:
        raise ValueError(f"{label}缺失 · {ref['path']}") from exc
    if conversion.hash_bytes(raw) != ref["sha256"]:
        raise ValueError(f"{label}摘要校验失败 · {ref['path']}")
    return json.loads(raw)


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
    if not data["inputBoundary"]:
        raise ValueError("当前设计没有可读取的情景。")
    boundary = data["inputBoundary"]
    checkpoint = _checked_json({"path": boundary["jsonPath"], "sha256": boundary["jsonSha256"]}, "输入边界")
    return _scenario_cases(design, checkpoint, data["stages"][2]["jsonSha256"], log)


def _scenario_cases(design, boundary, digest, log=None):
    sample = boundary.get("sample_boundary") or {}
    if design is None:
        rows = sample.get("matrix_cases") or []
        groups = {}
        seed = sample.get("matrix_seed")
        targets = boundary["target_selection"]["targets"]
    else:
        domain = design.get("tool_interface", {}).get("support_domain", {})
        rows = domain["cases"] if domain.get("status") == "exact_cases" else []
        groups = domain.get("variation_groups", {})
        seed = groups.get("seed")
        targets = design.get("targets", [])
    if not rows or not sample:
        raise NoSavedScenarios("此版本没有可读取的已提交情景。")
    names = {i["name"]: i["source_cells"][0] for i in sample["request_fields"] if len(i["source_cells"]) == 1}
    vectors = {i["name"]: i["source_extent"] for i in sample["external_vectors"]}
    inputs, cases = [], []
    if log:
        log("正在核对已提交的情景及费率证据。")
    for item, expected in zip(rows, sample["request_cases"], strict=True):
        if design is not None and item["public_request"] != expected:
            raise ValueError("情景请求与输入边界不一致。")
        request = _checked_json(expected, "情景请求")
        name = (item["id"] if design is None
                else _checked_json(item["raw_request"], "情景输入")["scenario_id"])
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
        kind = item["kind"] if design is None else next((k for k in ("boundary", "random") if name in groups.get(k, [])), kind)
        cases.append({"id": name, "kind": kind, "values": delta, "changedVectors": changed})
    return {"inputs": inputs, "cases": cases, "outputs": [i["selector"] for i in targets],
            "seed": seed, "vectors": vectors, "published": digest}
