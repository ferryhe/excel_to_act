"""Session state and fixed workflow operations for the local Studio."""

from __future__ import annotations

import asyncio
from datetime import datetime
from functools import partial
from hashlib import sha256
import json
from pathlib import Path
import secrets
from threading import Event, Lock, Thread
from time import monotonic, sleep
from urllib.parse import parse_qs, urlencode, urlsplit
from zipfile import ZipFile

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_drafts as drafts
from excel_to_act.views.studio import _snapshot, _step3_snapshot
from excel_to_act.views.studio_action_plans import ActionPlans, conversation_actions
from excel_to_act.views.studio_changes import EXCEL_CHANGES, change_link_parameters, read_project_changes
from excel_to_act.views.studio_conversation import Conversations
from excel_to_act.views.studio_guidance import guide_workflow
from excel_to_act.views.studio_project import MANIFEST, ProjectSessions
from excel_to_act.workbench.evidence import _step_id, stage_report, submitted_cases, workflow_workspace
from excel_to_act.workbench.ontology import BATCH_SIZE, remaining_objects


def excel_names(root, data, headers=None, *, cache=None):
    if not data["ontology"] or data["origin"] != "native":
        return {}
    from excel_to_act.views.studio_excel import display_names

    source = workflow.load_workflow(root)[1]["source"]
    if not source.get("step1_source_copy_path"):
        return {}
    path = Path(source["step1_source_copy_path"])
    digest = source["workbook_sha256"]
    if headers is not None:
        cache = None
    provenance = data.get("ontologyProvenance") or {}
    key = (root, path, digest, data.get("fingerprint"), provenance.get("classificationSha256"))
    cached = cache.get(key) if cache is not None else None
    names = cached if cached is not None else display_names(
        path, digest, data["ontology"]["calculations"], inputs=data["ontology"]["inputs"], headers=headers)
    if cache is None or not names:
        return names
    try:
        if workflow.hash_file(path) != digest:
            return {}
    except OSError:
        return {}
    if cached is None:
        cache.clear()
        cache[key] = names
    return names.copy()


def _saved_discovery(root, data):
    try:
        previous = workflow.read_json(root.parent / "studio-discovery.json")
        progress = previous["progress"]
        if (progress["fingerprint"] == data["fingerprint"]
                and progress["version"] == data["live"]["version"]
                and previous["manifest"] == data["live"]["manifest"]):
            return previous
    except (OSError, ValueError, KeyError, TypeError):
        pass
    return None


def _discover_all(root, data, log):
    from excel_to_act.views import studio_codex as codex

    live = data["live"]
    packet = live["draft"] or drafts.empty_packet(data)
    version = live["version"]
    records = remaining_objects(data)
    size = BATCH_SIZE
    offset = added = incomplete = 0
    previous = _saved_discovery(root, data)
    if previous and previous["status"] in ("paused", "error"):
        prior = previous["progress"]
        if prior["total"] == prior["completed"] + len(records) and prior["completed"] % size == 0:
            offset, added, incomplete = prior["completed"], prior["added"], prior["incomplete"]
    total = offset + len(records)
    batches = (total + size - 1) // size

    def progress(completed, batch):
        log({"phase": "discovery", "total": total, "completed": offset + completed, "batch": batch,
             "batches": batches, "added": added, "incomplete": incomplete, "pending": len(packet["suggestions"]),
             "version": version, "fingerprint": data["fingerprint"]})

    def check_source():
        if workflow.hash_file(root / workflow.MANIFEST_NAME) != live["manifest"]:
            raise ValueError("工作流已变化，请刷新后重新选择剩余对象。")

    progress(0, offset // size)
    for start in range(0, len(records), size):
        batch = records[start:start + size]
        index = (offset + start) // size + 1
        progress(start, index)
        for attempt in range(3):
            check_source()
            try:
                result = codex.discover_batch(data, batch)
                break
            except ValueError as error:
                if attempt == 2 or not any(s in str(error) for s in ("无法连接", "等待超过", "未能完成请求", "未返回可读取")):
                    raise
                log(f"第 {index} 批暂时失败，稍后自动重试。{error}")
                sleep(5 * (attempt + 1))
        check_source()
        suggestions = result["suggestions"]
        if suggestions:
            packet["suggestions"].extend(suggestions)
            version = drafts.persist(root, data, version, packet)
        added += len(suggestions)
        changes = {s["key"]: s["changes"] for s in suggestions}
        incomplete += sum(not set(obj["missing"]).issubset(changes.get(obj["key"], {})) for obj in batch)
        progress(start + len(batch), index)
        log(f"第 {index}/{batches} 批已处理，新增 {len(suggestions)} 条待确认建议。")
    answer = (f"已处理 {total} 个对象，新增 {added} 条建议，共 {len(packet['suggestions'])} 条待确认。"
              f"其中 {incomplete} 个对象仍有字段缺少依据。未确认或提交任何修改。")
    drafts.persist(root, data, version, None, [("user", "后台补充业务定义"), ("assistant", answer)])
    return {"answer": answer, "added": added, "incomplete": incomplete, "version": version}


def _component(name: str) -> str:
    if (not isinstance(name, str) or not name or name in {".", ".."} or name.rstrip(". ") != name
            or any(c in name for c in '/\\:*?"<>|') or Path(name).is_reserved()):
        raise ValueError("请输入有效的名称，不含路径")
    return name


def _input_stamps(manifest):
    paths = {(manifest.get("source") or {}).get("workbook_path")}
    revisions = [workflow.current_revision(manifest, stage) for stage in workflow.V2_STAGES]
    revisions.append(workflow._input_boundary_revision(manifest))
    for revision in revisions:
        if revision:
            paths.update(ref["path"] for ref in revision.get("input_files", {}).values())
            paths.update(item["delegated_authorization"]["path"] for item in revision.get("decisions", [])
                         if (item.get("delegated_authorization") or {}).get("path"))
    delivery = manifest.get("delivery")
    if delivery:
        package = Path(delivery["path"])
        readback = delivery["readback"]
        paths.update(str(package / name) for name in readback["files"])
        paths.update((str(package), readback["result_path"]))
    stamps = {}
    for name in paths:
        if name:
            try:
                stat = Path(name).stat()
                stamps[name] = (stat.st_mtime_ns, stat.st_size)
            except OSError:
                stamps[name] = None
    return stamps


def _review(root, data, stage, reviewer, decision, reason):
    if data["origin"] == "legacy" or (data["origin"] == "attached" and stage not in (6, 7)):
        raise ValueError("继承的报告只读")
    state = stage_report(data, stage)
    number = state["stage"]
    _, manifest = workflow.load_workflow(root)
    current = workflow.current_revision(manifest, number)
    if (not current or current["revision"] != state["revision"]
            or current["artifact"]["json_sha256"] != state["jsonSha256"]
            or current["artifact"]["md_sha256"] != state["mdSha256"]
            or workflow.hash_file(root / workflow.MANIFEST_NAME) != data["live"]["manifest"]):
        raise ValueError("复核期间报告发生变化，请重新打开当前版本")
    return workflow.record_decision(root, number, reviewer, decision, reason,
                                    return_to=number if decision == "reject" else None,
                                    expected_manifest=data["live"]["manifest"])


class Job:
    def __init__(self, project="", *, operation=None):
        self.id = secrets.token_hex(12)
        self.project = project
        self.operation = operation
        self.started = monotonic()
        self.resume = Event()
        self.resume.set()
        self.state = {"status": "running", "logs": []}

    def snapshot(self):
        return {"elapsed": int(monotonic() - self.started), **self.state}

    def control(self, pause):
        if self.state["status"] in ("running", "pausing", "paused"):
            if pause and self.resume.is_set():
                self.state["status"] = "pausing"
                self.resume.clear()
            elif not pause:
                self.state["status"] = "running"
                self.resume.set()
        return self.snapshot()

    def log(self, message):
        if isinstance(message, dict) and "phase" in message:
            self.state["progress"] = message
        else:
            self.state["logs"].append(str(message))
        if not self.resume.is_set():
            self.state["status"] = "paused"
            self.resume.wait()
            self.state["status"] = "running"


class Studio:
    def __init__(self, projects: Path, project: str = "", *, mcp_registry: Path | None = None):
        self.projects = projects.resolve()
        self.projects.mkdir(parents=True, exist_ok=True)
        self.default = project
        self.chat_mcp_port: int | None = None
        self._chat_grants: dict[str, tuple[str, str]] = {}
        self.lock = Lock()
        self.jobs = {}
        self.active = {}
        self._latest_reconciliation = {}
        self._reconciliation_cache = {}
        self.verified = {}
        self._validated_preview = set()
        self._execution_plan_key = secrets.token_bytes(32)
        self._cell_names = {}
        self.project_sessions = ProjectSessions(mcp_registry)
        self.conversations = Conversations(self.projects)
        self.action_plans = ActionPlans(self)
        if project and not self._has_config(self.projects / _component(project)):
            self.root(project)

    def list_projects(self):
        return sorted(p.name for p in self.projects.iterdir()
                      if self._has_workflow(p) or self._has_config(p))

    def _has_workflow(self, folder):
        path = folder / "workflow"
        return (path / workflow.MANIFEST_NAME).is_file() and path.resolve() == path

    def _has_config(self, folder):
        return (folder / MANIFEST).is_file() and folder.resolve() == folder

    def root(self, project):
        folder = self.projects / _component(project)
        if not self._has_workflow(folder):
            raise ValueError("未找到工作流项目")
        return folder / "workflow"

    def snapshot(self, project, *, verify=False, include_workspace=False, include_batch_order=True):
        from excel_to_act.steps.calculation_plan import batch_order_from_plan
        from excel_to_act.views.studio_actions import action_catalog, batch_action

        root = self.root(project)
        manifest = workflow.hash_file(root / workflow.MANIFEST_NAME)
        _, content = workflow.load_workflow(root)
        origin = workflow.workflow_origin(content)
        quick = not verify and origin != "attached"
        verified_at = ""
        if verify:
            stamps = _input_stamps(content)
        data = _snapshot(root, None, reports_only=quick, live=True, include_batch_order=include_batch_order)
        stage = data["stages"][2]
        if origin == "native" and stage.get("boundaryOnly") and stage["status"] != "stale":
            from excel_to_act.views.studio_design import load_ontology_preview

            try:
                draft = load_ontology_preview(root, content, stage)
                if draft:
                    report, ref = draft
                    view = _step3_snapshot(report, {"jsonPath": ref["path"], "jsonSha256": ref["sha256"]},
                                           data["source"], None, validated=self._validated_preview)
                    view["ontologyProvenance"]["kind"] = "draft"
                    data.update(view)
            except (KeyError, ValueError, OSError, TypeError):
                stage["reasons"].append("本体草稿与当前边界或设计不符，请重新生成。")
        preview = root.parent / "operators" / "report" / "analysis_design.json"
        if not stage.get("boundaryOnly") and not data["ontology"] and data["designDraft"] and preview.is_file():
            try:
                data = _snapshot(root, preview, reports_only=quick, live=True, include_batch_order=include_batch_order)
            except ValueError as exc:
                data["stages"][2]["reasons"].append(str(exc))
        if workflow.hash_file(root / workflow.MANIFEST_NAME) != manifest:
            raise ValueError("工作流已发生变化，请刷新")
        if verify:
            if stamps != _input_stamps(content):
                raise ValueError("核验期间输入发生变化，请重新核验")
            verified_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self.verified[root] = (manifest, data.copy(), stamps, verified_at)
        if quick:
            cached = self.verified.get(root)
            if (cached and cached[0] == manifest and all(s["status"] != "stale" for s in data["stages"])
                    and (data.get("calculation") or {}).get("status") != "stale"
                    and (data["inputBoundary"] or {}).get("status") != "stale"
                    and cached[2] == _input_stamps(content)
                    and cached[1]["ontologyProvenance"] == data["ontologyProvenance"]):
                order = (data.get("calculation") or {}).get("batchOrder")
                data = dict(cached[1])
                calculation = data.get("calculation") or {}
                if order and (order["reason_code"] == "stale" or "batchOrder" not in calculation):
                    # Honor fresh checks even when a restore retained the old size and timestamp.
                    if order["reason_code"] != "stale" and calculation["status"] != "pass":
                        order = batch_order_from_plan(calculation, None, {})
                    data["calculation"] = {**calculation, "batchOrder": order}
                elif not include_batch_order and "batchOrder" in calculation:
                    data["calculation"] = {k: v for k, v in calculation.items() if k != "batchOrder"}
                verified_at = cached[3]
            else:
                self.verified.pop(root, None)
        data["fingerprint"] = drafts.identity(data)
        version, packet, messages = drafts.read_state(root, data["fingerprint"])
        actions = action_catalog(root, data) if origin != "legacy" else []
        if origin == "attached":
            actions = [a for a in actions if a["stage"] >= 6]
        data["live"] = {"project": project, "version": version, "manifest": manifest,
                        "draft": packet, "messages": messages, "actions": actions,
                        "verifiedAt": verified_at, "job": self.active.get(root)}
        if origin == "native":
            from excel_to_act.views.studio_matrix import snapshot

            data["live"]["matrix"] = snapshot(root, content)
            failed = self.jobs.get(self._latest_reconciliation.get(root))
            if failed and failed.reconciliation_manifest == manifest:
                if failed.state["status"] == "error":
                    data["live"]["failedReconciliationJob"] = failed.id
                elif failed.id == data["live"]["job"]:
                    data["live"]["reconciliationJob"] = failed.id
            replay = root.parent / "studio-replay.json"
            if replay.is_file():
                try:
                    check = workflow.read_json(replay)
                    if (check["schema"] == "studio.replay.v1"
                            and check["source"] == content["source"]["workbook_sha256"]
                            and isinstance(check["rows"], list) and check["rows"]
                            and isinstance(check["outputs"], list) and all(
                                isinstance(row, list) and len(row) == 2 + 3 * len(check["outputs"])
                                for row in check["rows"])):
                        data["live"]["replay"] = check
                except (OSError, ValueError, KeyError, TypeError):
                    pass  # An optional engineering comparison never determines approval.
        guide_workflow(root, content, data)
        if (origin == "native" and data["calculation"]["status"] == "pass"
                and data["calculation"]["guide"]["status"] == "complete"
                and data["stages"][3].get("batchModel")
                and data["stages"][3]["guide"]["status"] in ("approved", "recorded")):
            from excel_to_act.steps.calculation_batch import saved_trial

            plan = data["calculation"]
            trial = saved_trial(root, data["stages"][3]["jsonSha256"], plan["jsonSha256"])
            data["calculation"] = {**plan, "batchEnabled": True, **({"batch": trial} if trial else {})}
            actions.append(batch_action())
        if include_workspace:
            data["workspace"] = workflow_workspace(root, content, data)
        return data

    def page(self, project=None, previous=None):
        if previous:
            self.project_sessions.close(previous)
        choices = self.list_projects()
        project = project or self.default or next(iter(choices), "")
        if project:
            folder = self.projects / _component(project)
            if self._has_config(folder) and not self._has_workflow(folder):
                context = self.project_sessions.open(folder, project)
                return {"title": context["title"], "origin": "project", "stages": [], "projectContext": context,
                        "fingerprint": "", "source": {}, "live": {"project": project, "projects": choices}}
        if project:
            data = self.snapshot(project, include_workspace=True)
            root = self.root(project)
            data["live"]["cellNames"] = excel_names(root, data, cache=self._cell_names)
            if not data["live"]["job"]:
                data["live"]["discovery"] = _saved_discovery(root, data)
            progress_path = root.parent / "studio-progress.json"
            if not data["live"]["job"] and progress_path.is_file():
                try:
                    previous = workflow.read_json(progress_path)
                    if isinstance(previous, dict) and previous.get("manifest") == data["live"]["manifest"]:
                        data["live"]["lastProgress"] = previous
                except (OSError, ValueError):
                    pass  # Progress is optional display data, never approval evidence.
            # Only slim the browser payload. Reviews and workflow checks use the complete snapshot.
            def summary(report):
                if report and report.get("mdSha256") and report["status"] != "stale" and len(report["markdown"]) > 100_000:
                    return {**report, "markdown": "", "deferred": True}
                return report

            data["stages"] = [summary(r) for r in data["stages"]]
            data["inputBoundary"] = summary(data["inputBoundary"])
            matrix = data["live"].get("matrix")
            if matrix and matrix.get("submitted"):
                from excel_to_act.views.studio_matrix_native import mapping_trace

                matrix["hasMappingTrace"] = bool(mapping_trace(root, matrix["submitted"]))
            if matrix and len(matrix["inputs"]) > 500:
                data["live"]["matrix"] = {**matrix, "moreInputs": True,
                                          "inputs": [i for i in matrix["inputs"] if i["enabled"]]}
        else:
            data = {"title": "新建项目", "origin": "native", "source": {}, "mode": "production",
                    "fingerprint": "", "workflow": "", "reportsOnly": True, "inputBoundary": None,
                    "ontology": None, "designDraft": None, "activeDelivery": None, "nextPermittedStage": None,
                    "calculation": {"stage": 0, "status": "missing", "revision": None, "markdown": ""},
                    "stages": [{"stage": n, "status": "pending", "revision": None, "markdown": ""}
                               for n in workflow.V2_STAGES],
                    "live": {"project": "", "version": 0, "manifest": "", "draft": None,
                             "messages": [], "actions": [], "job": None}}
        data["live"].update(projects=choices, chatMcp=self.chat_mcp_port is not None)
        return data

    def _start(self, root, execute, *, manifest=None, reconciliation_model=None, operation=None):
        job = Job(root.parent.name, operation=operation)
        self.jobs[job.id] = job
        self.active[root] = job.id
        if reconciliation_model is not None:
            job.reconciliation_manifest = manifest
            job.reconciliation_model = reconciliation_model
            self._latest_reconciliation[root] = job.id

        def worker():
            failure = None
            try:
                job.log("任务开始")
                with workflow.report_verification_to(job.log):
                    result = execute(job.log)
                if (
                    result.get("schema_version") == "step5.recommend_execution.v1"
                    and result.get("status") == "blocked"
                ):
                    final = {"status": "error", "error": result["reason"], "result": result}
                elif (
                    result.get("status") in ("blocked", "fail", "failed", "not_ready", "error")
                    and result.get("schema_version") != "step4.numeric_preview.v1"
                ):
                    reason = result.get("reason") or result.get("message")
                    if reconciliation_model is not None:
                        from excel_to_act.views.studio_reconciliation import failure_evidence

                        failure = failure_evidence(result)
                        if failure and failure.get("baseline_artifact"):
                            reason = reason or f"Step 5 reconcile reported {result.get('mismatch_count', 0)} mismatches"
                            try:
                                updated = workflow.hash_file(root / workflow.MANIFEST_NAME)
                                current = workflow.current_revision(workflow.load_workflow(root)[1], 5)
                                if (current and current["revision"] == failure["baseline_revision"]
                                        and current["artifact"] == failure["baseline_artifact"]):
                                    job.reconciliation_manifest = updated
                            except (OSError, ValueError):
                                pass
                    raise ValueError(reason or str(result)[:2000])
                else:
                    final = {"status": "done", "result": result}
            except Exception as exc:
                if reconciliation_model is not None and failure is None:
                    failure = {
                        "stage": getattr(exc, "stage", "preflight"),
                        "case_id": None,
                        "completed_case_count": 0,
                    }
                final = {"status": "error", "error": str(exc) or type(exc).__name__}
            if manifest and "progress" in job.state:
                summary = {"manifest": manifest, "status": final["status"], "error": final.get("error"),
                           "elapsed": int(monotonic() - job.started), "progress": job.state["progress"],
                           "logs": job.state["logs"][-12:]}
                try:
                    filename = ("studio-discovery.json" if summary["progress"]["phase"] == "discovery"
                                else "studio-progress.json")
                    workflow._atomic_write(root.parent / filename, workflow.json_bytes(summary))
                except OSError:
                    job.log("未能保存进度摘要。")
            with self.lock:
                self.active.pop(root)
                if reconciliation_model is not None and final["status"] == "error":
                    job.reconciliation_failure = {**failure, "reason": final["error"]}
                job.state.update(final, elapsed=int(monotonic() - job.started))
                finished = [k for k, v in self.jobs.items() if v.state["status"] in ("done", "error")]
                for key in finished[:-30]:
                    del self.jobs[key]

        Thread(target=worker, daemon=True).start()
        return {"id": job.id}

    def reconciliation_detail(self, project, *, revision=None, report_sha=None, job_id=None, case_id=None,
                              target=None, manifest=None, grant=None):
        from excel_to_act.views.studio_reconciliation import detail, unchanged

        if bool(job_id) == bool(revision is not None or report_sha is not None) or (
                not job_id and (revision is None or not report_sha)):
            raise ValueError("请选择一个正式对账报告或当前失败任务。")
        root = self.root(project)
        key = (root, revision, report_sha, job_id, case_id, manifest)

        def current_failure():
            job = self.jobs.get(job_id)
            if (not job or job.project != project or job.id != self._latest_reconciliation.get(root)
                    or job.state["status"] != "error"):
                raise ValueError("对账任务已失效，请重新执行或选择已保存的报告。")
            return job

        with self.lock:
            job = current_failure() if job_id else None
            if grant is not None and (not self.chat_mcp_port or self._chat_grants.get(grant, (None,))[0] != project):
                raise PermissionError("项目查询未授权或已失效，请重新勾选。")
            cached = self._reconciliation_cache.get(key)
        if cached is None or not unchanged(cached[0]):
            cached = detail(root, revision, report_sha, case_id, manifest, job)
        stamps, payload, etag = cached
        with self.lock:
            if job_id:
                current_failure()
            if grant is not None and (not self.chat_mcp_port or self._chat_grants.get(grant) != (
                    project, payload["manifest"])):
                raise PermissionError("项目查询未授权或已失效，请重新勾选。")
            if not unchanged(stamps):
                raise ValueError("对账证据已发生变化，请刷新。")
            self._reconciliation_cache.pop(key, None)
            if len(self._reconciliation_cache) >= 8:
                del self._reconciliation_cache[next(iter(self._reconciliation_cache))]
            self._reconciliation_cache[key] = cached
        if target is not None and payload["targets"]:
            if target not in {item["selector"] for item in payload["targets"]}:
                raise ValueError("当前对账证据未绑定此业务输出。")
            payload = {**payload, "rows": [row for row in payload["rows"] if row["target"] == target],
                       "dependencies": {target: payload["dependencies"][target]},
                       "mismatch_examples": [item for item in payload["mismatch_examples"]
                                             if item.get("target") == target or not item.get("target")]}
            etag = workflow.hash_bytes(workflow.json_bytes([etag, target]))
        return payload, etag

    def create(self, project, filename, stream):
        from excel_to_act.views.studio_actions import create_project

        folder = self.projects / _component(project)
        path = folder / "input" / _component(filename)
        if path.suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("请上传 .xlsx 或 .xlsm 工作簿")
        with ZipFile(stream) as book:
            if "xl/workbook.xml" not in book.namelist():
                raise ValueError("Excel 文件无效")
        stream.seek(0)
        with self.lock:
            if folder.exists():
                raise ValueError("项目目录已存在。请换一个新名称，原有工作簿和提取记录已保留。")
            folder.mkdir(exist_ok=False)
            path.parent.mkdir()
            with path.open("xb") as f:
                f.write(stream.read())
            return self._start(folder / "workflow", lambda log: {**create_project(path, folder, log),
                                                                  "project": project})

    def require_excel_grant(self, grant, project, manifest):
        with self.lock:
            self._check_excel_grant(grant, project, manifest)

    def excel_project_changes(self, project, arguments, *, authorize=None):
        root = self.root(project)
        if authorize:
            authorize(workflow.hash_file(root / workflow.MANIFEST_NAME))
        result = read_project_changes(root.parent, project, arguments, excel_root=root)
        if authorize:
            authorize(workflow.hash_file(root / workflow.MANIFEST_NAME))
        return result

    def _check_excel_grant(self, grant, project, manifest):
        if not isinstance(grant, str) or not self.chat_mcp_port or self._chat_grants.get(grant) != (project, manifest):
            raise PermissionError("项目查询未授权或已失效，请重新勾选。")

    def project_query(self, body, grant):
        context_id, ref, args = body["context"], body["tool"], body["arguments"]
        if not body.get("capture"):
            return self.project_sessions.query(context_id, grant, ref, args)
        session = self.project_sessions._session(context_id, grant=grant)
        active = self.conversations.cli_execution(session["root"], body["capture"], grant)
        active.check()
        result = self.project_sessions.query(context_id, grant, ref, args)
        reference = active.record_cli(ref, body["callId"], args, result)
        if reference and not result.get("isError"):
            result = {**result, "content": [*result.get("content", []), {
                "type": "text", "text": f"Studio evidence reference: {reference}"}]}
        return result

    def capture_excel_result(self, body, grant):
        project = body["project"]
        self.require_excel_grant(grant, project, body["manifest"])
        active = self.conversations.cli_execution(self.root(project).parent, body["capture"], grant)
        reference = active.record_cli("excel_to_act/" + body["tool"], body["callId"], body["arguments"], body["result"])
        return {"reference": reference}

    def _analysis(self, body, folder, *, workbook):
        project = body["project"]
        if workbook:
            root = self.root(project)
            manifest = workflow.hash_file(root / workflow.MANIFEST_NAME)
            grant = body.get("mcpGrant")
            self.require_excel_grant(grant, project, manifest)
            from excel_to_act.views.studio_matrix import snapshot

            saved = workflow.load_workflow(root)[1]
            matrix = snapshot(root, saved) if workflow.workflow_origin(saved) == "native" else {}
            fingerprint = body["fingerprint"]
            scope = {"manifest": manifest, "fingerprint": fingerprint,
                     "version": drafts.current_version(root, fingerprint), "matrixRevision": matrix.get("revision")}

            def prepare(turn):
                return self._excel_conversation({**turn["scope"], "project": project, "useMcp": True,
                                                 "mcpGrant": body["mcpGrant"]})
        else:
            revision, grant_version, grant = self.project_sessions.analysis_session(body)
            scope = {"configRevision": revision, "grantVersion": grant_version}

            def prepare(turn):
                return self.project_sessions.bind_conversation({**turn["scope"], "project": project,
                                                                 "context": body["context"], "useMcp": True})()
        following = body["result"] if body["action"] == "analysis-more" else None
        scope["grantKey"] = sha256(grant.encode()).hexdigest()
        return self.conversations.analysis(folder, body["request"], body.get("known", []), scope,
                                           next_result=following, prepare=prepare)

    def _excel_conversation(self, body, plans=None):
        project, stage = body["project"], body.get("stage")
        root = self.root(project)
        data = self.snapshot(project, include_batch_order=False)

        def binding(data):
            live = data["live"]
            if type(stage) is not int or not (0 <= stage <= len(data["stages"])):
                raise PermissionError("请选择当前步骤。")
            report = data.get("calculation") if stage == 0 else data["stages"][stage - 1]
            if report is None:
                raise PermissionError("请选择当前步骤。")
            return {"manifest": live["manifest"], "fingerprint": data["fingerprint"], "version": live["version"],
                    "stageRevision": report.get("revision"), "matrixRevision": (live.get("matrix") or {}).get("revision")}

        scope = binding(data)
        if any(body[key] != value for key, value in scope.items() if key in body) or not all(
                key in body for key in ("manifest", "fingerprint", "version")):
            raise PermissionError("工作流或草稿版本冲突，请刷新后重试")
        if plans is not None and body.get("step") != _step_id(stage):
            raise PermissionError("请选择当前步骤。")
        grant = body.get("mcpGrant") if body.get("useMcp") is True else None
        available_actions = conversation_actions(data, stage, body.get("displayedReport")) if plans is not None else None

        def reports(data):
            rows = [*data["stages"], *(row for row in (data.get("inputBoundary"), data.get("calculation")) if row)]
            return [(row["revision"], row.get("jsonSha256"), row.get("mdSha256"), row["status"]) for row in rows]

        evidence = reports(data)

        def check_live():
            if grant is not None or body.get("useMcp") is True:
                self.require_excel_grant(grant, project, scope["manifest"])

        def check():
            check_live()
            if (workflow.hash_file(root / workflow.MANIFEST_NAME) != scope["manifest"]
                    or drafts.current_version(root, scope["fingerprint"]) != scope["version"]):
                raise PermissionError("工作流或草稿版本冲突，请刷新后重试")
            if data["origin"] == "native":
                from excel_to_act.views.studio_matrix import snapshot

                matrix = snapshot(root, workflow.load_workflow(root)[1])
                if (matrix or {}).get("revision") != scope["matrixRevision"]:
                    raise PermissionError("工作流或草稿版本冲突，请刷新后重试")

        def check_end():
            check_live()
            current = self.snapshot(project, include_batch_order=False)
            if binding(current) != scope or reports(current) != evidence:
                raise PermissionError("工作流或草稿版本冲突，请刷新后重试")

        tools = {}
        query = None
        if grant:
            from mcp.server.fastmcp.exceptions import ToolError

            from excel_to_act.interfaces.mcp_server import make_mcp
            from excel_to_act.views.studio_analysis import result_payload, tool_error, validate_result

            service = make_mcp(self.projects, project, port=self.chat_mcp_port,
                               expected_manifest=scope["manifest"], studio_grant=grant)
            tools = {"excel_to_act/" + tool.name: {"description": tool.description, "inputSchema": tool.inputSchema,
                                                  "outputSchema": tool.outputSchema}
                     for tool in asyncio.run(service.list_tools()) if tool.annotations and tool.annotations.readOnlyHint}

            def query(ref, args):
                if ref not in tools:
                    raise PermissionError("未授权此只读工具。")
                try:
                    result = asyncio.run(service.call_tool(ref.split("/", 1)[1], args))
                except ToolError as exc:
                    return tool_error(str(exc))
                return validate_result(result_payload(result), tools[ref]["outputSchema"])

        def verified_links(ref, result):
            payload = result.get("structuredContent")
            if result.get("isError") or not isinstance(payload, dict):
                return []
            expected = {"project": project, **{key: str(scope[key]) for key in ("manifest", "fingerprint", "version")}}

            def link(stage, view, label=None, **extra):
                return [{"url": "/?" + urlencode({**expected, "stage": stage, "view": view, **extra}),
                         "label": label or view}]

            tool = ref.removeprefix("excel_to_act/")
            if ref == EXCEL_CHANGES:
                comparison = change_link_parameters(payload)
                if not comparison:
                    return []
                file = payload.get("file")
                return [{"url": "/?" + urlencode({**expected, **comparison}),
                         "label": file["path"] if file else "Git" if payload["source"] == "git" else "Step 3"}]
            if tool == "read_scenarios":
                if payload["source"] == "draft":
                    return link(3, "matrix", matrixRevision=payload["revision"])
                source = payload.get("artifact")
                if not source:
                    records = [data["stages"][2], data.get("inputBoundary")]
                    source = next(({"revision": row["revision"], "digest": row["jsonSha256"]}
                                   for row in records if row and row.get("jsonSha256") == payload.get("sourceSha256")), None)
                if source:
                    return link(3, "submitted", recordRevision=source["revision"], recordSha=source["digest"])
            if tool == "inspect_workbook" and payload.get("workbookSha256") == data["source"].get("workbook_sha256"):
                return link(3, "excel", sheet=payload["sheet"], row=payload["row"], column=payload["column"],
                            workbookSha=payload["workbookSha256"])
            if tool == "trace_dependencies":
                return link(3, "graph", key=payload["object"]["key"])
            if tool == "read_reconciliation" and payload.get("scope") == "input_verification":
                if payload.get("workbookSha256") != data["source"].get("workbook_sha256"):
                    return []
                query = urlencode({"project": project, "run": payload["run"], "sha": payload["sourceSha256"]})
                return [{"url": "/api/input-evidence?" + query, "label": "Excel"}]
            if tool in ("read_stage_report", "read_reconciliation"):
                report = payload.get("artifact") or payload.get("report") or payload
                view = "json" if payload.get("kind") == "json" else "report"
                sha = payload.get("sha256") or payload.get("report_sha")
                number = report.get("stage", 5 if tool == "read_reconciliation" else None)
                if tool == "read_reconciliation":
                    view = "json"
                if number is not None and report.get("revision") and sha:
                    return link(number, view, recordRevision=report["revision"], recordSha=sha)
            if tool != "display_artifact" or not isinstance(payload.get("url"), str):
                return []
            url = urlsplit(payload["url"])
            params = parse_qs(url.query)
            if (url.scheme == "http" and url.netloc == f"127.0.0.1:{self.chat_mcp_port}" and url.path == "/"
                    and all(params.get(key) == [value] for key, value in expected.items())):
                return [{"url": "/?" + url.query, "label": payload["view"]}]
            return []

        def run(history, invoke, log, check_cancel):
            chat = {**body, "mode": "chat", "conversation": body.get("conversation") is not False}
            if available_actions is not None:
                chat["actionPlans"] = available_actions
            return self._agent(root, data, chat, log, invoke=invoke, history=history, save_messages=False,
                               check_cancel=check_cancel, confirm_actions=plans is not None)

        def finalize(result):
            intent = result.pop("actionIntent", None)
            if intent and plans is not None:
                from excel_to_act.steps.calculation_batch import BatchTrialBlocked

                try:
                    result["actionPlan"] = self.action_plans.from_turn(
                        root, data, stage, intent, (body["actionSession"], body["request"], body, plans))
                except BatchTrialBlocked as exc:
                    result["actionError"] = {
                        key: exc.result[key] for key in ("reason_code", "reason", "reason_zh")
                    }
                except PermissionError:
                    raise
                except (OSError, ValueError) as exc:
                    result["actionError"] = str(exc)
                if intent["id"] == "calculation-batch" and "actionError" in result:
                    result["answer"] = "未生成试算确认卡。请重新查询执行方式建议，再生成预览。"
            elif available_actions and available_actions.get("reviewBlocked"):
                result["actionError"] = available_actions["reviewBlocked"]
            return result

        versions = {key: value for key, value in scope.items() if key != "stageRevision"}
        return {"version": ["excel", versions, evidence, bool(grant)],
                "scope": {**scope, "authorized": bool(grant)}, "finalize": finalize,
                "check": check, "check_live": check_live, "check_end": check_end, "run": run, "tools": tools,
                "query": query, "link": verified_links, "native": True, "grant": grant}

    def post(self, operation, body):
        if operation in ("project-close", "project-access", "project-artifact", "project-chat"):
            return self.project_sessions.post(operation, body)
        if operation in ("pause", "resume"):
            with self.lock:
                return self.jobs[body["id"]].control(operation == "pause")
        project = body["project"]
        if operation == "project-changes":
            if "context" in body:
                return self.project_sessions.post(operation, body)
            return self.excel_project_changes(project, {k: v for k, v in body.items() if k != "project"})
        if operation == "action-plan":
            return self.action_plans.post(body)
        if operation == "conversation":
            folder = self.projects / _component(project)
            if self._has_config(folder) and not self._has_workflow(folder):
                if body.get("action") in ("analysis", "analysis-more"):
                    return self._analysis(body, folder, workbook=False)
                return self.conversations.post(folder, body, self.project_sessions.bind_conversation(body))
            root = self.root(project)
            if body.get("action") in ("analysis", "analysis-more"):
                return self._analysis(body, root.parent, workbook=True)
            plans = None
            if body.get("action") == "start" and "actionSession" in body:
                with self.lock:
                    plans = self.action_plans._session(project, body["actionSession"])
            return self.conversations.post(root.parent, body, lambda: self._excel_conversation(body, plans))
        if operation == "chat-mcp":
            with self.lock:
                if body.get("enabled") is False:
                    grant = body.get("grant")
                    if self._chat_grants.get(grant, (None,))[0] == project:
                        del self._chat_grants[grant]
                    return {"grant": ""}
                if not self.chat_mcp_port or body.get("enabled") is not True:
                    raise ValueError("当前工作台未启用项目查询。")
                root = self.root(project)
                manifest = workflow.hash_file(root / workflow.MANIFEST_NAME)
                if body.get("manifest") != manifest:
                    raise ValueError("工作流已发生变化，请刷新")
                grant = secrets.token_urlsafe(32)
                self._chat_grants[grant] = (project, manifest)
                return {"grant": grant}
        root = self.root(project)
        if operation == "display":
            message, answer = body.get("message"), body.get("answer")
            if not all(isinstance(x, str) and x.strip() and len(x) <= 4000 for x in (message, answer)):
                raise ValueError("无效的展示记录")
            drafts.record_display(root, message, answer)
            return {"saved": True}
        if operation == "history":
            return drafts.message_history(root, body.get("offset"))
        if operation == "translate":
            return drafts.translated_feedback(root, body.get("locale"), body.get("texts"))
        if operation == "excel":
            from excel_to_act.views.studio_excel import read_excel

            return read_excel(root, body)
        if operation == "execution-advice":
            from excel_to_act.steps.calculation_execution import recommend_execution

            return recommend_execution(root, body.get("request"))
        if operation == "submitted-cases":
            data = self.snapshot(project, include_batch_order=False)
            if body.get("fingerprint") != data["fingerprint"] or body.get("manifest") != data["live"]["manifest"]:
                raise ValueError("工作流已发生变化，请刷新")
            return submitted_cases(data)
        if operation == "matrix-inputs":
            from excel_to_act.views.studio_matrix import snapshot

            if workflow.hash_file(root / workflow.MANIFEST_NAME) != body["manifest"]:
                raise ValueError("工作流已发生变化，请刷新")
            matrix = snapshot(root, workflow.load_workflow(root)[1])
            if not matrix or matrix["revision"] != body["revision"]:
                raise ValueError("情景矩阵已更新，请刷新。")
            return matrix["inputs"]
        if operation in ("rust-trial", "gpu-trial") and body.get("action") == "open":
            from excel_to_act.steps.step5 import gpu_trial, rust_trial

            if workflow.hash_file(root / workflow.MANIFEST_NAME) != body.get("manifest"):
                raise ValueError("工作流已发生变化，请刷新")
            with self.lock:
                job = self.jobs.get(self.active.get(root))
                running = job is not None and job.operation == operation
            backend = rust_trial if operation == "rust-trial" else gpu_trial
            return backend.status(root, running=running)
        with self.lock:
            if root in self.active:
                raise ValueError("当前项目有任务正在执行")
            data = self.snapshot(project, include_batch_order=False)
            live = data["live"]
            if (body["fingerprint"] != data["fingerprint"] or body["manifest"] != live["manifest"]
                    or body["version"] != live["version"]):
                raise ValueError("工作流或草稿版本冲突，请刷新后重试")
            if operation == "save":
                if not isinstance(body["packet"], dict):
                    raise ValueError("缺少草稿")
                return {"version": drafts.persist(root, data, live["version"], body["packet"])}
            if operation == "execution-plan":
                from excel_to_act.views.studio_design import execution_plan

                return execution_plan(root, body, live["manifest"], self._execution_plan_key)
            if operation == "rust-trial" and body.get("action") == "run" and data["origin"] == "native":
                from excel_to_act.steps.step5.rust_trial import run

                def trial(log):
                    return {"rustStatus": run(root, log, expected_manifest=live["manifest"])["status"]}

                return self._start_operation(root, data, operation, body, execute=trial)
            if operation == "gpu-trial" and body.get("action") == "run" and data["origin"] == "native":
                from excel_to_act.steps.step5.gpu_trial import run

                fallback = body.get("fallback", False)
                if type(fallback) is not bool:
                    raise ValueError("Choose whether to run the approved Python CPU fallback.")

                def trial(log):
                    return {"gpuStatus": run(root, log, expected_manifest=live["manifest"], fallback=fallback)["status"]}

                return self._start_operation(root, data, operation, body, execute=trial)
            return self._start_operation(root, data, operation, body)

    def _start_operation(self, root, data, operation, body, *, execute=None):
        action = body.get("action") if operation == "run" else None
        manifest = data["live"]["manifest"]
        model = None
        if action in ("step5-variations", "step5-baseline"):
            manifest_bytes = (root / workflow.MANIFEST_NAME).read_bytes()
            if workflow.hash_bytes(manifest_bytes) != manifest:
                raise ValueError("工作流已发生变化，请刷新")
            generation = workflow.current_revision(json.loads(manifest_bytes), 4)
            model = generation["artifact"]["json_sha256"] if generation else ""
        return self._start(root, execute or (lambda log: self._execute(root, data, operation, body, log)),
                           manifest=manifest, reconciliation_model=model, operation=operation)

    def _execute(self, root, data, operation, body, log):
        from excel_to_act.views.studio_actions import action_fields, run_action

        live = data["live"]
        if operation == "restore":
            if type(body["target"]) is not int or not 0 <= body["target"] < live["version"]:
                raise ValueError("找不到指定版本")
            _, packet, _ = drafts.read_state(root, data["fingerprint"], body["target"])
            return {"version": drafts.persist(root, data, live["version"], packet or drafts.empty_packet(data))}
        if operation == "decision":
            guide = stage_report(data, body["stage"])["guide"]
            if body["decision"] not in ("approve", "reject") or not guide[body["decision"]]:
                raise ValueError(guide["detail"])
            log("正在核对审批记录、报告和上游证据")
            return _review(root, data, body["stage"], "human", body["decision"], body["reason"])
        if operation == "agent":
            return self._agent(root, data, body, log)
        if operation == "matrix" and data["origin"] == "native":
            from excel_to_act.views.studio_matrix import run

            return run(root, data, body, log)
        if operation != "run":
            raise ValueError("不支持的请求")
        if body["action"] == "verify":
            log("正在核验源文件、各步骤依赖和审批。大型模型可能需要几分钟。")
            with workflow.verification_session(log):
                self.snapshot(live["project"], verify=True, include_batch_order=False)
            return {"status": "pass"}
        spec = next((a for a in live["actions"] if a["id"] == body["action"]), None)
        if not spec:
            raise ValueError("不支持的工作流操作")
        if spec.get("disabledReason"):
            raise ValueError(spec["disabledReason"])
        fields = action_fields(spec, body["fields"])
        if spec["id"] == "calculation-batch" and "recommendation" in body:
            fields["recommendation"] = body["recommendation"]
        log(spec["label"])
        design = None
        if spec["id"] != "step4-numeric-preview":
            design = drafts.edited_design(data, live["draft"])
            self.verified.pop(root, None)
        return run_action(root, data, spec["id"], fields, design, log)

    def _recommend_inputs(self, root, selectors, message, locale, log, *, origin, check_cancel=None):
        from excel_to_act.views.studio_actions import _evidence_dir
        from excel_to_act.views.studio_inputs import recommend, studio_summary

        source = workflow.load_workflow(root)[1]["source"]
        out = _evidence_dir(root, "recommend-")
        if check_cancel is not None:
            check_cancel()
        evidence = recommend(Path(source["step1_source_copy_path"]), source["workbook_sha256"],
                             selectors, message, locale, log, out=out, origin=origin)
        return {"answer": studio_summary(evidence, locale, out), "decision": "uncertain", "suggestions": []}

    def _agent(self, root, data, body, log, *, invoke=None, history=None, save_messages=True, check_cancel=None,
               confirm_actions=False):
        from excel_to_act.views.studio_codex import run_codex

        live = data["live"]
        mode, stage = body["mode"], body.get("stage")
        message = body.get("message", "")
        locale = "en" if body.get("locale") == "en" else "zh-CN"
        result = None
        if mode == "stage-review":
            state = stage_report(data, stage)
            if not state["guide"]["review"]:
                raise ValueError(state["guide"]["detail"])
            if state["revision"] != data["stages"][state["stage"] - 1]["revision"]:
                raise ValueError("请选择当前步骤的最新报告")
            if state.get("boundaryOnly"):
                stage = "boundary"
            context, history = data, []
        else:
            context = {"includeMatrix": body.get("includeMatrix") is True}
            action_plans = body.get("actionPlans") or {}
            if mode == "chat" and (body.get("conversation") is True or action_plans.get("available")
                                   or action_plans.get("reviewBlocked")):
                if body.get("useMcp") is True:
                    self.require_excel_grant(body.get("mcpGrant"), live["project"], live["manifest"])
                    context["chat_mcp_port"] = self.chat_mcp_port
                    context["chat_mcp_grant"] = body["mcpGrant"]
                context.update(conversation=True, last_error=str(body.get("issue") or "")[:1500])
                if body.get("actionPlans"):
                    context["actionPlans"] = body["actionPlans"]
                context["includeMatrix"] = context["includeMatrix"] and stage == 3 and any(
                    a["id"] == "step3-input" and not a.get("disabledReason") for a in live["actions"])
            if mode == "chat" and stage == 3 and data["origin"] == "native" and isinstance(message, str):
                from excel_to_act.views.studio_inputs import recommendation_intent

                if len(message) > 4000:
                    raise ValueError("Codex 消息长度不能超过 4000 字符。")
                button = body.get("independent") is True
                intent_options = {"invoke": partial(invoke, ephemeral=True)} if invoke is not None else {}
                selectors = [] if button else (recommendation_intent(message, locale, **intent_options)
                                               if not body.get("useMcp") else None)
                if check_cancel is not None:
                    check_cancel()
                if selectors is not None:
                    if confirm_actions and not button:
                        answer = ("Review and confirm the input verification to start Excel." if locale == "en" else
                                  "请核对并确认输入验证预览，再启动 Excel 实算。")
                        result = {"answer": answer, "decision": "uncertain", "suggestions": [],
                                  "actionIntent": {"id": "verify-inputs", "fields": {}, "outputs": selectors}}
                    else:
                        result = self._recommend_inputs(root, selectors, message, locale, log,
                                                        origin="button" if button else "chat", check_cancel=check_cancel)
                elif any(term in message.casefold() for term in (
                        "候选", "推荐", "识别", "输入", "输出", "向量", "引用", "末端", "变量", "探索",
                        "转抄", "展示", "跨表", "对账项", "模块", "candidate", "recommend", "input", "output",
                        "vector", "suggest", "discover", "display", "module", "reconcil")):
                    from excel_to_act.views.studio_candidates import discover

                    context["candidates"] = discover(root, message)
            if result is None:
                context = {**data, **context, "designDraft": drafts.edited_design(data, live["draft"])}
                if mode in ("discover", "discover-all") or body.get("keys"):
                    context["headers"] = {}
                    context["cellNames"] = excel_names(root, data, context["headers"])
                if mode == "discover-all":
                    if not data.get("ontology") or data["stages"][2]["status"] == "stale":
                        raise ValueError("请先生成当前版本的本体。")
                    return _discover_all(root, {**context, "locale": locale}, log)
                history = live["messages"] if history is None else history or live["messages"]
        if result is None:
            result = run_codex({**context, "locale": locale}, mode, message, body.get("keys", []), history, stage, log,
                               **({"invoke": invoke} if invoke is not None else {}))
        if not save_messages:
            return result
        answer = result["answer"]
        packet = None
        if mode == "stage-review":
            if result["decision"] in ("approve", "reject"):
                log("核对最新报告并登记 Codex 独立复核结论")
                _review(root, data, stage, "agent", result["decision"], answer)
            else:
                log("证据不足，未写入审批")
        elif result["suggestions"]:
            packet = live["draft"] or drafts.empty_packet(data)
            for suggestion in result["suggestions"]:
                if suggestion not in packet["suggestions"]:
                    packet["suggestions"].append(suggestion)
        prompt = message or {"discover": "识别对象", "review": "复核本体",
                             "stage-review": f"独立复核 · {stage}"}.get(mode, mode)
        saved = drafts.persist(root, data, live["version"], packet, [("user", prompt), ("assistant", answer)])
        if mode == "chat" and packet is None:
            if saved == live["version"]:
                result.update(chatVersion=saved, prompt=prompt, stage=stage)
            elif result.pop("proposal", None):
                result["retryPrompt"] = prompt
        return result
