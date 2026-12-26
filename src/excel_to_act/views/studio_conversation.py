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
from excel_to_act.views.studio_app_server import AppError, AppServer, _error_code, profile_path


_ACTIVE = ("pending", "running")
_PAGE_SIZE = 20
_ANSWER = re.compile(r'"answer"\s*:\s*"((?:[^"\\\x00-\x1f]|\\(?:["\\/bfnrt]|u[0-9a-fA-F]{4}))*)')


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
    tools = [{key: value for key, value in tool.items() if key != "result"} for tool in turn["tools"]]
    return deepcopy({**turn, "tools": tools})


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
            scope = {**self.turn["scope"], **prepared.get("scope", {}), "versionKey": self.version}
            self.update(save=True, status="running", scope=scope)
            history = _history(self.root, self.version)
            invoke = None
            if self.turn["transport"] == "app":
                self.check_cancel()
                self.server = self.manager.app_server()
                self.server.verify()
                invoke = self.invoke
            result = prepared["run"](history, invoke, self.progress, self.check_cancel)
            prepared.get("check_end", self.check)()
            if self.cancel.is_set() and self.turn["turn"] is None:
                raise AppError("interrupted")
            if "finalize" in prepared:
                result = prepared["finalize"](result)
            fields = {"status": "completed", "answer": result["answer"]}
            fields.update({name: result[name] for name in ("proposal", "suggestions", "actionPlan", "actionError")
                           if result.get(name)})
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
        prompt = studio_codex._prompt(task, response_schema, excel_tools=bool(excel_tools),
                                     project_tools=bool(project_tools), dynamic_tools=True)
        try:
            return self._run_turn(server, thread["id"], prompt, response_schema, names)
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
                if not ephemeral and (answer := _partial_answer(buffers[item])):
                    self.update(answer=answer, notice=None)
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
        result = {"isError": True, "content": []}
        links = []
        try:
            self.check()
            if self.closed.is_set() or self.cancel.is_set():
                raise PermissionError
            if not isinstance(arguments, dict):
                raise ValueError
            result = self.query(ref, arguments)
            self.check()
            if self.link:
                links = self.link(ref, result)
        except (OSError, PermissionError, ValueError):
            result = {"isError": True, "content": []}
        with self.manager.lock:
            if self.closed.is_set() or self.cancel.is_set():
                result = {"isError": True, "content": []}
            else:
                row.update(status="error" if result.get("isError") else "completed", result=result, links=links)
                self.turn["links"].extend(link for link in links if link not in self.turn["links"])
                self.turn["cursor"] = secrets.token_hex(8)
                self.manager.lock.notify_all()
        try:
            self._tool_reply(server, key, result)
        except AppError:
            pass

    def _tool_reply(self, server, key, result):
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
        server.send({"id": key, "result": {"success": not result.get("isError"), "contentItems": content}})


def _same_json(item, value):
    if item["type"] == "inputText":
        try:
            return json.loads(item["text"]) == value
        except ValueError:
            pass
    return False
