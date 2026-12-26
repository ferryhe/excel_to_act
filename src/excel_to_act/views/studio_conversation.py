"""Durable ordinary chats, separate from workflow jobs and approval evidence."""

from contextlib import closing, contextmanager
from copy import deepcopy
from hashlib import sha256
import json
from queue import Empty
import re
import secrets
import sqlite3
from threading import Condition, Event, Lock, Thread
from time import monotonic
from uuid import NAMESPACE_URL, UUID, uuid5

from excel_to_act.views import studio_codex
from excel_to_act.views.studio_analysis import (
    evidence_view, next_page, page_group, page_ranges, plan_views, same_pages, tool_error, validate_result,
)
from excel_to_act.views.studio_app_server import AppError, AppServer, _error_code, profile_path


_ACTIVE = ("pending", "running")
_PAGE_SIZE = 20
_ANSWER = re.compile(r'"answer"\s*:\s*"((?:[^"\\\x00-\x1f]|\\(?:["\\/bfnrt]|u[0-9a-fA-F]{4}))*)')
_PRESENTATION = re.compile(r'^\s*\{\s*"presentation"\s*:\s*"(analysis|answer)"')


def _json(data):
    return json.dumps(data, ensure_ascii=False, sort_keys=True, allow_nan=False)


def _partial_answer(text):
    match = _ANSWER.search(text)
    return json.loads('"' + match[1] + '"').encode("utf-8", "replace").decode() if match else ""


@contextmanager
def _database(root, *, read_only=False):
    path = root / ".studio.sqlite3"
    database = sqlite3.connect(path.as_uri() + "?mode=ro", uri=True) if read_only else sqlite3.connect(path)
    with closing(database) as db, db:
        if not read_only:
            db.execute("CREATE TABLE IF NOT EXISTS conversation_turns (request TEXT PRIMARY KEY, payload TEXT NOT NULL)")
            db.execute("CREATE TABLE IF NOT EXISTS conversation_thread (scope TEXT PRIMARY KEY, thread TEXT NOT NULL)")
        yield db


def _payload(row):
    turn = json.loads(row[0])
    if turn["status"] in _ACTIVE:
        turn.update(status="error", error="connection")
    return turn


def _public(turn, summary):
    if not summary:
        return deepcopy(turn)
    tools = [{key: value for key, value in tool.items() if key not in ("result", "view", "group", "arguments")}
             for tool in turn["tools"]]
    scope = {key: value for key, value in turn["scope"].items() if key != "grantKey"}
    return deepcopy({**turn, "tools": tools, "scope": scope})


def _history(root, scope, thread=None):
    with _database(root) as db:
        rows = db.execute("SELECT payload FROM conversation_turns ORDER BY rowid DESC LIMIT 30").fetchall()
    pairs = []
    for row in rows:
        turn = _payload(row)
        if turn["scope"].get("versionKey") != scope:
            continue
        # Once accepted, the App turn owns the earlier fallback context even if its answer failed.
        if thread and turn["thread"] == thread and turn["turn"]:
            break
        if turn["status"] == "completed" and (not thread or not turn["turn"]):
            pairs.append(({"role": "user", "content": turn["message"]},
                          {"role": "assistant", "content": turn["answer"]}))
            if len(pairs) == 4:
                break
    return [message for pair in reversed(pairs) for message in pair]


class Conversations:
    def __init__(self, projects):
        self.projects = projects
        self.lock = Condition()
        self.server_lock = Lock()
        self.active = {}
        self.paging = set()
        self.server = None
        self.closed = False

    def app_server(self):
        with self.server_lock:
            if self.closed:
                raise AppError("connection")
            if self.server is None or self.server.dead:
                if self.server is not None:
                    self.server.close()
                self.server = AppServer(profile_path(self.projects))
            return self.server

    def close(self):
        with self.server_lock:
            self.closed = True
            if self.server is not None:
                self.server.close()
                self.server = None

    def cli_execution(self, root, capture, grant):
        with self.lock:
            active = self.active.get(root)
            if (not active or not getattr(active, "capture", None) or active.capture != capture
                    or active.grant != grant or active.closed.is_set()):
                raise PermissionError("查询结果不属于当前请求。")
            return active

    @staticmethod
    def _saved_turn(root, request):
        if (root / ".studio.sqlite3").is_file():
            with _database(root, read_only=True) as db:
                table = db.execute("SELECT 1 FROM sqlite_master WHERE name='conversation_turns'").fetchone()
                row = db.execute("SELECT payload FROM conversation_turns WHERE request=?", (request,)).fetchone() if table else None
            return _payload(row) if row else None
        return None

    def analysis(self, root, request, known, scope, *, next_result=None, prepare=None):
        if not isinstance(request, str) or str(UUID(request)) != request:
            raise ValueError("Invalid conversation request ID")
        if not isinstance(known, list) or any(not isinstance(key, str) for key in known):
            raise ValueError("Invalid evidence references")
        with self.lock:
            active = self.active.get(root)
            if active and active.turn["request"] == request:
                turn = active.turn
            else:
                turn = self._saved_turn(root, request)
            if not turn or not turn["scope"].get("authorized"):
                return {"results": []}
            if any(turn["scope"].get(key) != value for key, value in scope.items()) or turn.get("error") == "scope":
                return {"results": [], "expired": True, "links": turn["links"]}
            if next_result is not None:
                page_key = (root, request)
                if turn["status"] in _ACTIVE or page_key in self.paging:
                    return {"results": [], "reason": "pageInterrupted"}
                self.paging.add(page_key)
        reason = None
        if next_result is not None:
            try:
                reason = self._next_page(root, turn, next_result, prepare)
            except PermissionError:
                return {"results": [], "expired": True, "links": turn["links"]}
            except (OSError, ValueError):
                reason = "pageInterrupted"
            finally:
                with self.lock:
                    self.paging.remove(page_key)
        with self.lock:
            known = set(known)
            return {"results": [self._evidence(row) for row in turn["tools"]
                                if "view" in row and row["resultId"] not in known],
                    "choices": turn.get("analysis", []), "status": turn["status"],
                    **({"reason": reason} if reason else {})}

    def _next_page(self, root, turn, result_id, prepare):
        first = next((row for row in turn["tools"] if row.get("resultId") == result_id), None)
        if not first or not first.get("group") or first["view"].get("version") is None:
            return "versionMismatch"
        prepared = prepare(turn)
        if sha256(prepared["grant"].encode()).hexdigest() != turn["scope"].get("grantKey"):
            raise PermissionError
        ref = f"{first['service']}/{first['tool']}"
        tool = prepared["tools"].get(ref)
        if not tool or "offset" not in tool["inputSchema"].get("properties", {}):
            return "pageInterrupted"
        pages = [row for row in turn["tools"] if row.get("group") == first["group"] and same_pages(first, row)]
        offset = next_page(pages)
        if offset is None:
            return None
        arguments = {**first["arguments"], "offset": offset}
        prepared["check"]()
        result = prepared["query"](ref, arguments)
        prepared["check"]()
        if result.get("isError"):
            return "pageInterrupted"
        links = prepared["link"](ref, result)
        view = evidence_view(turn, ref, result, prepared.get("views", {}), links, native=prepared.get("native", False))
        view["pageable"] = True
        if view["component"] != first["view"]["component"]:
            return view.get("reason", "versionMismatch")
        page = {**first, "callId": "page-" + secrets.token_hex(8), "resultId": secrets.token_hex(12),
                "result": result, "view": view, "links": links, "arguments": arguments}
        ranges = page_ranges(view, view.pop("data"))
        if any(start != offset for start, _, _ in ranges) or not all(same_pages(row, page) for row in pages):
            return "versionMismatch"
        if not any(items for _, _, items in ranges):
            return "pageInterrupted"
        turn["tools"].append(page)
        turn["cursor"] = secrets.token_hex(8)
        with _database(root) as db:
            db.execute("UPDATE conversation_turns SET payload=? WHERE request=?", (_json(turn), turn["request"]))
        return None

    @staticmethod
    def _evidence(row):
        facts = {key: row[key] for key in ("service", "tool", "callId", "resultId", "group")}
        view = row["view"]
        if view["component"] not in ("text", "error"):
            view = {**view, "data": row["result"]["structuredContent"]}
        return {**facts, **view}

    def post(self, root, body, prepare):
        action, request = body.get("action"), body.get("request")
        summary = body.get("summary") is True
        if request is not None and (not isinstance(request, str) or str(UUID(request)) != request):
            raise ValueError("Invalid conversation request ID")
        with self.lock:
            active = self.active.get(root)
            if action == "state":
                offset = body.get("offset", 0)
                if type(offset) is not int or offset < 0:
                    raise ValueError("Invalid conversation history offset")
                if (body.get("wait") is True and active and request == active.turn["request"]
                        and body.get("cursor") == active.turn["cursor"]):
                    self.lock.wait_for(lambda: self.active.get(root) is not active
                                       or active.turn["cursor"] != body["cursor"], timeout=4)
                    active = self.active.get(root)
                if active and request == active.turn["request"]:
                    turns = [_public(active.turn, summary)]
                    more = False
                elif not (root / ".studio.sqlite3").is_file():
                    turns, more = [], False
                else:
                    with _database(root, read_only=True) as db:
                        table = db.execute("SELECT 1 FROM sqlite_master WHERE name='conversation_turns'").fetchone()
                        rows = [] if not table else (db.execute("SELECT payload FROM conversation_turns WHERE request=?",
                                                               (request,)) if request else db.execute(
                            "SELECT payload FROM conversation_turns ORDER BY rowid DESC LIMIT ? OFFSET ?",
                            (_PAGE_SIZE + 1, offset))).fetchall()
                    turns = [_public(active.turn if active and turn["request"] == active.turn["request"] else turn, summary)
                             for row in reversed(rows[:_PAGE_SIZE]) if (turn := _payload(row))]
                    more = len(rows) > _PAGE_SIZE
                if request and turns and body.get("cursor") == turns[0]["cursor"]:
                    return {"turns": [], "unchanged": True}
                return {"turns": turns, "more": more}
            if action == "interrupt":
                if (active and request == active.turn["request"] and active.turn["transport"] == "app"
                        and active.turn["status"] in _ACTIVE):
                    active.cancel.set()
                return {}
            if action != "start" or request is None:
                raise ValueError("Invalid conversation action")
            message, transport = body.get("message"), body.get("transport", "app")
            if not studio_codex._short_text(message, 4000) or transport not in ("app", "cli"):
                raise ValueError("Invalid conversation input")
            with _database(root) as db:
                prior = db.execute("SELECT payload FROM conversation_turns WHERE request=?", (request,)).fetchone()
                if prior:
                    turn = active.turn if active and request == active.turn["request"] else _payload(prior)
                    return {"turns": [_public(turn, summary)]}
                if active:
                    return {"turns": [_public(active.turn, summary)], "busy": True}
                scope = {key: body[key] for key in ("context", "stage", "step", "keys", "manifest", "fingerprint",
                                                    "version", "stageRevision", "matrixRevision", "configRevision", "displayedReport",
                                                    "grantVersion", "conversation", "includeMatrix", "issue") if key in body}
                turn = {"project": body["project"], "request": request, "transport": transport, "message": message,
                        "locale": "en" if body.get("locale") == "en" else "zh-CN", "scope": scope,
                        "status": "pending", "thread": None, "turn": None, "answer": "", "tools": [], "links": [],
                        "cursor": secrets.token_hex(8)}
                db.execute("INSERT INTO conversation_turns VALUES (?,?)", (request, _json(turn)))
                active = self.active[root] = _Execution(self, root, turn, prepare)
            Thread(target=active.run, daemon=True).start()
            return {"turns": [deepcopy(turn)]}


class _Execution:
    def __init__(self, manager, root, turn, prepare):
        self.manager = manager
        self.root = root
        self.turn = turn
        self.prepare = prepare
        self.cancel = Event()
        self.closed = Event()

    def update(self, *, save=False, **fields):
        with self.manager.lock:
            self.turn.update(fields, cursor=secrets.token_hex(8))
            if save:
                self._save()
            self.manager.lock.notify_all()

    def _save(self):
        with _database(self.root) as db:
            db.execute("UPDATE conversation_turns SET payload=? WHERE request=?",
                       (_json(self.turn), self.turn["request"]))

    def run(self):
        fields = {"status": "error", "error": "codex"}
        try:
            prepared = self.prepare()
            self.check = prepared["check"]
            self.check_live = prepared.get("check_live", self.check)
            self.check()
            self.version = sha256(_json(prepared["version"]).encode()).hexdigest()
            self.tools = prepared.get("tools", {})
            self.query = prepared.get("query")
            self.link = prepared.get("link")
            self.views = prepared.get("views", {})
            self.native = prepared.get("native", False)
            self.grant = prepared.get("grant")
            self.capture = secrets.token_urlsafe(32) if self.grant and self.turn["transport"] == "cli" else None
            scope = {**self.turn["scope"], **prepared.get("scope", {}), "versionKey": self.version}
            if self.grant:
                scope["grantKey"] = sha256(self.grant.encode()).hexdigest()
            self.update(save=True, status="running", scope=scope)
            history = _history(self.root, self.version)
            invoke = None
            if self.turn["transport"] == "app":
                self.check_cancel()
                self.server = self.manager.app_server()
                self.server.verify()
                invoke = self.invoke
            elif self.capture:
                invoke = self.invoke_cli
            result = prepared["run"](history, invoke, self.progress, self.check_cancel)
            prepared.get("check_end", self.check)()
            if self.cancel.is_set() and self.turn["turn"] is None:
                raise AppError("interrupted")
            if "finalize" in prepared:
                result = prepared["finalize"](result)
            fields = {"status": "completed", "answer": result["answer"]}
            fields.update({name: result[name] for name in ("proposal", "suggestions", "actionPlan", "actionError")
                           if result.get(name)})
            choices = plan_views(getattr(self, "choices", None), self.turn["tools"])
            if choices:
                fields["analysis"] = choices
            if (presentation := getattr(self, "presentation", None)) in ("analysis", "answer"):
                fields["presentation"] = presentation
        except (OSError, ValueError) as exc:
            code = str(exc) if isinstance(exc, AppError) else "scope" if isinstance(exc, PermissionError) else (
                _error_code(str(exc).lower()))
            if code == "interrupted" or (self.cancel.is_set() and self.turn["turn"] is None):
                fields = {"status": "interrupted"}
            else:
                fields = {"status": "error", "error": code}
        except Exception:
            fields = {"status": "error", "error": "codex"}
        finally:
            self.closed.set()
            with self.manager.lock:
                try:
                    self.turn.update(fields, cursor=secrets.token_hex(8))
                    for row in self.turn["tools"]:
                        if row["status"] == "running":
                            row["status"] = "interrupted" if self.turn["status"] == "interrupted" else "error"
                    self._save()
                finally:
                    del self.manager.active[self.root]
                    self.manager.lock.notify_all()

    def progress(self, message):
        # Workflow-specific messages already have translations on the legacy job surface.
        self.update(progress="preparing")

    def check_cancel(self):
        if self.cancel.is_set():
            raise AppError("interrupted")

    def _analysis_schema(self, schema):
        if self.tools and "answer" in schema["properties"]:
            properties = schema["properties"]
            return studio_codex._schema(presentation={"type": "string", "enum": ["answer", "analysis"]},
                **properties, analysis={"type": "array", "items": studio_codex._schema(
                    result=studio_codex._TEXT, component=studio_codex._TEXT, key=studio_codex._TEXT)})
        return schema

    def invoke_cli(self, task, *, response_schema=studio_codex._OUTPUT, excel_tools=None, project_tools=None,
                   ephemeral=False):
        schema = response_schema if ephemeral else self._analysis_schema(response_schema)
        result = studio_codex._invoke(task, response_schema=schema, excel_tools=excel_tools, project_tools=project_tools,
                                      **({"capture": self.capture} if excel_tools or project_tools else {}))
        if not ephemeral and isinstance(result, dict):
            self.choices = result.get("analysis")
            self.presentation = result.get("presentation")
        return result

    def invoke(self, task, *, response_schema=studio_codex._OUTPUT, excel_tools=None, project_tools=None, ephemeral=False):
        self.check()
        self.check_cancel()
        server = self.server
        project_key = str(uuid5(NAMESPACE_URL, self.root.as_uri()))
        project_id = server.request("project/create", {"idempotencyKey": project_key, "name": "Studio conversation",
                                                       "roots": []})["project"]["id"]
        options = {"cwd": server.work.name, "approvalPolicy": "never", "sandbox": "read-only",
                   "runtimeWorkspaceRoots": [], "useSearchMcp": False}
        if ephemeral:
            thread = server.request("thread/start", {**options, "projectId": project_id, "environments": [],
                                                      "ephemeral": True, "dynamicTools": []})["thread"]
            try:
                if thread.get("projectId") != project_id or not thread.get("ephemeral"):
                    raise AppError("scope")
                prompt = studio_codex._prompt(task, response_schema)
                result = self._run_turn(server, thread["id"], prompt, response_schema, {}, ephemeral=True)
                self.check_cancel()
                return result
            finally:
                try:
                    server.request("thread/unsubscribe", {"threadId": thread["id"]}, timeout=5)
                except AppError:
                    pass
        spec, names = [], {}
        for ref, item in self.tools.items():
            slug = re.sub(r"[^A-Za-z0-9_-]", "_", ref)[:43]
            name = f"studio_{slug}_{sha256(ref.encode()).hexdigest()[:12]}"
            names[name] = ref
            spec.append({"type": "function", "name": name, "description": f"{ref}: {item.get('description') or ''}",
                         "inputSchema": item["inputSchema"], "deferLoading": False})
        with _database(self.root) as db:
            saved = db.execute("SELECT thread FROM conversation_thread WHERE scope=?", (self.version,)).fetchone()
        thread = None
        if saved:
            try:
                thread = server.request("thread/resume", {**options, "threadId": saved[0], "excludeTurns": True})["thread"]
            except AppError as exc:
                if str(exc) != "missingThread":
                    raise
        if thread is None:
            thread = server.request("thread/start", {**options, "projectId": project_id, "environments": [],
                                                      "dynamicTools": spec})["thread"]
            with _database(self.root) as db:
                db.execute("DELETE FROM conversation_thread")
                db.execute("INSERT OR REPLACE INTO conversation_thread VALUES (?,?)", (self.version, thread["id"]))
        else:
            task = {**task, "history": _history(self.root, self.version, thread["id"])}
        if thread.get("projectId") != project_id:
            raise AppError("scope")
        self.update(save=True, thread=thread["id"], progress="working")
        response_schema = self._analysis_schema(response_schema)
        prompt = studio_codex._prompt(task, response_schema, excel_tools=bool(excel_tools),
                                     project_tools=bool(project_tools), dynamic_tools=True)
        try:
            result = self._run_turn(server, thread["id"], prompt, response_schema, names)
            if isinstance(result, dict):
                self.choices = result.get("analysis")
                self.presentation = result.get("presentation")
            return result
        except (AppError, PermissionError) as exc:
            if str(exc) not in ("interrupted", "codex", "quota", "login") and not server.dead:
                with _database(self.root) as db:
                    db.execute("DELETE FROM conversation_thread WHERE scope=? AND thread=?",
                               (self.version, thread["id"]))
            raise

    def _run_turn(self, server, thread, prompt, schema, names, *, ephemeral=False):
        self.check()
        self.check_cancel()
        with server.subscribe(thread) as events:
            params = {"threadId": thread, "environments": [], "outputSchema": schema,
                      "input": [{"type": "text", "text": prompt, "text_elements": []}]}
            if not ephemeral:
                params["clientUserMessageId"] = self.turn["request"]
            turn = server.request("turn/start", params)["turn"]["id"]
            if not ephemeral:
                self.update(save=True, turn=turn)
            return self._events(server, events, names, thread, turn, ephemeral=ephemeral)

    def _events(self, server, events, names, thread, turn, *, ephemeral=False):
        buffers, results, calls = {}, {}, set()
        deadline = monotonic() + 180
        stopping = False
        while monotonic() < deadline:
            if self.cancel.is_set() and not stopping:
                stopping = True
                try:
                    server.request("turn/interrupt", {"threadId": thread, "turnId": turn}, timeout=10)
                except AppError as exc:
                    if str(exc) != "codex":
                        raise
                deadline = min(deadline, monotonic() + 10)
            if not stopping:
                try:
                    self.check_live()
                except PermissionError:
                    server.request("turn/interrupt", {"threadId": thread, "turnId": turn}, timeout=10)
                    raise
            try:
                event = events.get(timeout=0.2)
            except Empty:
                continue
            if event is None:
                raise AppError("connection")
            method, params = event.get("method"), event.get("params", {})
            if params.get("threadId") != thread or params.get("turnId", (params.get("turn") or {}).get("id")) != turn:
                if "id" in event:
                    server.send({"id": event["id"], "error": {"code": -32602, "message": "Invalid conversation scope"}})
                continue
            if method == "turn/completed":
                detail = params["turn"]
                if detail["status"] == "interrupted":
                    raise AppError("interrupted")
                if detail["status"] != "completed":
                    raise AppError(_error_code(str(detail.get("error")).lower()))
                for value in reversed(list({**buffers, **results}.values())):
                    try:
                        return json.loads(value)
                    except ValueError:
                        continue
                raise AppError("codex")
            if method == "item/tool/call":
                ref, call_id = names.get(params.get("tool")), params.get("callId")
                if not ref or not isinstance(call_id, str) or call_id in calls or stopping:
                    self._tool_reply(server, event["id"], {"isError": True, "content": []})
                    continue
                calls.add(call_id)
                service, tool = ref.split("/", 1)
                row = {"service": service, "tool": tool, "callId": call_id, "status": "running"}
                with self.manager.lock:
                    self.turn["tools"].append(row)
                    self.turn["cursor"] = secrets.token_hex(8)
                    self.manager.lock.notify_all()
                Thread(target=self._tool, args=(server, event["id"], row, ref, params.get("arguments")),
                       daemon=True).start()
            elif not stopping and method == "item/agentMessage/delta":
                item = params["itemId"]
                buffers[item] = buffers.get(item, "") + params["delta"]
                if not ephemeral:
                    fields = {}
                    if (match := _PRESENTATION.match(buffers[item])) and match[1] != self.turn.get("presentation"):
                        fields["presentation"] = match[1]
                    if answer := _partial_answer(buffers[item]):
                        fields.update(answer=answer, notice=None)
                    if fields:
                        self.update(**fields)
            elif method == "item/completed" and params["item"]["type"] == "agentMessage":
                item = params["item"]
                results[item["id"]] = item["text"]
                if not ephemeral and not stopping and (answer := _partial_answer(item["text"])):
                    self.update(answer=answer)
            elif method == "thread/tokenUsage/updated" and not ephemeral:
                self.update(usage=params["tokenUsage"])
            elif method == "error" and params.get("willRetry") and not stopping:
                self.update(notice="reconnecting")
        if stopping:
            raise AppError("connection")
        try:
            server.request("turn/interrupt", {"threadId": thread, "turnId": turn}, timeout=5)
        except AppError:
            pass
        raise AppError("timeout")

    def _tool(self, server, key, row, ref, arguments):
        reference = None
        try:
            self.check()
            if self.closed.is_set() or self.cancel.is_set():
                raise PermissionError
            if not isinstance(arguments, dict):
                raise ValueError
            result = self.query(ref, arguments)
            reference = self._record_result(row, ref, arguments, result)
        except (OSError, ValueError) as exc:
            result = tool_error(str(exc) or "Project tool unavailable or permission changed.")
            if not isinstance(exc, PermissionError):
                try:
                    reference = self._record_result(row, ref, {}, result)
                except (OSError, ValueError):
                    pass
        if not reference:
            result = {"isError": True, "content": []}
        try:
            self._tool_reply(server, key, result, reference)
        except AppError:
            pass

    def record_cli(self, ref, call_id, arguments, result):
        if ref not in self.tools or not isinstance(call_id, str) or not isinstance(arguments, dict):
            raise PermissionError("未授权此只读工具。")
        service, tool = ref.split("/", 1)
        row = {"service": service, "tool": tool, "callId": call_id}
        return self._record_result(row, ref, arguments, result, append=True)

    def _record_result(self, row, ref, arguments, result, *, append=False):
        self.check()
        schema = self.tools[ref].get("outputSchema")
        result = validate_result(result, schema)
        links = self.link(ref, result) if self.link else []
        view = evidence_view(self.turn, ref, result, self.views, links, native=self.native)
        links = view.get("links", [])
        group = page_group(ref, arguments, view)
        view["pageable"] = group is not None and "offset" in self.tools[ref]["inputSchema"].get("properties", {})
        data = view.get("data", {})
        view.pop("data", None)
        with self.manager.lock:
            if self.closed.is_set() or self.cancel.is_set():
                return None
            if append:
                if any(item["callId"] == row["callId"] and item["service"] == row["service"]
                       for item in self.turn["tools"]):
                    return None
                self.turn["tools"].append(row)
            row.update(status="error" if result.get("isError") else "completed", result=result, links=links,
                       resultId=secrets.token_hex(12), view=view, group=group, arguments=arguments)
            if group and view.get("version") is not None:
                ranges = page_ranges(view, data)
                prior = [item for item in self.turn["tools"] if item is not row and item.get("group") == group
                         and item["view"].get("version") is not None]
                if (not ranges or any(start != arguments.get("offset", 0) for start, _, _ in ranges)
                        or any(not same_pages(item, row) for item in prior)):
                    row.update(group=None, view={**view, "component": "json", "reason": "versionMismatch"})
            self.turn["links"].extend(link for link in links if link not in self.turn["links"])
            self.turn["cursor"] = secrets.token_hex(8)
            self._save()
            self.manager.lock.notify_all()
            return row["resultId"]

    def _tool_reply(self, server, key, result, reference=None):
        content = []
        for item in result.get("content", []):
            if item.get("type") == "text":
                content.append({"type": "inputText", "text": item["text"]})
            elif item.get("type") == "image":
                content.append({"type": "inputImage", "imageUrl": f"data:{item['mimeType']};base64,{item['data']}"})
            elif item.get("type") == "audio":
                content.append({"type": "inputAudio", "audioUrl": f"data:{item['mimeType']};base64,{item['data']}"})
            else:
                content.append({"type": "inputText", "text": _json(item)})
        if "structuredContent" in result and not any(_same_json(item, result["structuredContent"]) for item in content):
            content.append({"type": "inputText", "text": _json(result["structuredContent"])})
        if not content and result.get("isError"):
            text = ("Project tool unavailable or permission changed." if self.turn["locale"] == "en" else
                    "项目工具不可用或授权已变更。")
            content.append({"type": "inputText", "text": text})
        if reference and not result.get("isError"):
            content.append({"type": "inputText", "text": f"Studio evidence reference: {reference}"})
        server.send({"id": key, "result": {"success": not result.get("isError"), "contentItems": content}})


def _same_json(item, value):
    if item["type"] == "inputText":
        try:
            return json.loads(item["text"]) == value
        except ValueError:
            pass
    return False
