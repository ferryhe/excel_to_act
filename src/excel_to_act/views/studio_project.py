"""Versioned standalone Studio projects and their scoped read-only sessions."""

import asyncio
from hashlib import sha256
import json
from pathlib import Path, PurePosixPath
import re
import secrets
from threading import Lock
from urllib.parse import urlencode, urlsplit

from excel_to_act.views.studio_changes import CHANGE_TOOL, PROJECT_TOOL, change_link_parameters, read_project_changes


MANIFEST = "studio.json"
_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.-]*\Z")
_EXPIRED = "项目已重新打开或配置已更改，请刷新页面并重新授权。"


def _require(condition, location, message):
    if not condition:
        raise ValueError(f"{location}: {message}")


def _read(path):
    raw = path.read_bytes()
    try:
        return raw, json.loads(raw)
    except (UnicodeError, json.JSONDecodeError) as exc:
        raise ValueError(f"{path.name}: {exc}") from exc


def _object(value, at, required, optional=()):
    _require(isinstance(value, dict), at, "应为对象")
    for key in required:
        _require(key in value, f"{at}.{key}", "缺少此字段")
    for key in value.keys() - set(required) - set(optional):
        raise ValueError(f"{at}.{key}: 未知字段")
    return value


def _array(value, at):
    _require(isinstance(value, list), at, "应为数组")
    return enumerate(value)


def _string(value, at):
    _require(isinstance(value, str) and value.strip() and value == value.strip(), at, "应为非空文本")
    return value


def _id(value, at):
    _require(bool(_ID.fullmatch(_string(value, at))), at, "标识含有无效字符")
    return value


def _strings(values, at, *, validate=_string):
    seen = set()
    for i, value in _array(values, at):
        field = f"{at}[{i}]"
        validate(value, field)
        _require(value not in seen, field, f"重复值 {value}")
        seen.add(value)
    return values


def _version(value, at):
    _require(type(value) is int and value == 1, at, "仅支持版本 1")


def _artifact(root, label, at):
    path = PurePosixPath(_string(label, at))
    _require(not path.is_absolute() and len(path.parts) and ".." not in path.parts
             and ":" not in label and "\\" not in label and "\x00" not in label,
             at, "应为项目目录内的相对文件路径")
    resolved = (root / label).resolve()
    _require(resolved.is_relative_to(root), at, "文件位于项目目录之外")
    return resolved


def _artifact_content(root, path):
    with _artifact(root, path, "artifacts").open("rb") as file:
        content = file.read(1_000_001)
    if len(content) > 1_000_000:
        raise ValueError("产物超过 1 MB，无法在工作台预览。")
    return content


def _manifest(root, project):
    path = root / MANIFEST
    _require(path.resolve() == path, MANIFEST, "应为项目目录内的配置文件")
    raw, spec = _read(path)
    _object(spec, MANIFEST, ("version", "categories", "steps"), ("title", "mcpServers", "views"))
    _version(spec["version"], "version")
    title = _string(spec.get("title", project), "title")
    servers = _strings(spec.get("mcpServers", []), "mcpServers", validate=_id)

    def tool_ref(value, at):
        server, _, name = _string(value, at).partition("/")
        _id(name, at)
        _require(server in servers, at, f"未在 mcpServers 中声明服务 {server}")

    categories = {}
    for i, row in _array(spec["categories"], "categories"):
        at = f"categories[{i}]"
        _object(row, at, ("id", "title"))
        key = _id(row["id"], at + ".id")
        _require(key not in categories, at + ".id", f"重复分类 {key}")
        categories[key] = {"id": key, "title": _string(row["title"], at + ".title")}

    steps = {}
    for i, row in _array(spec["steps"], "steps"):
        at = f"steps[{i}]"
        _object(row, at, ("id", "title", "category"), ("after", "tools", "artifacts"))
        key = _id(row["id"], at + ".id")
        _require(key not in steps, at + ".id", f"重复步骤 {key}")
        category = _id(row["category"], at + ".category")
        _require(category in categories, at + ".category", f"未知分类 {category}")
        artifacts = _strings(row.get("artifacts", []), at + ".artifacts")
        steps[key] = {"id": key, "title": _string(row["title"], at + ".title"), "category": category,
                      "after": _strings(row.get("after", []), at + ".after", validate=_id),
                      "tools": _strings(row.get("tools", []), at + ".tools", validate=tool_ref),
                      "artifacts": [{"path": value, "available": _artifact(
                          root, value, f"{at}.artifacts[{n}]").is_file()} for n, value in enumerate(artifacts)],
                      "status": "navigation"}

    positions = {key: i for i, key in enumerate(steps)}
    trail, visited = set(), set()

    def visit(key):
        trail.add(key)
        for j, previous in enumerate(steps[key]["after"]):
            at = f"steps[{positions[key]}].after[{j}]"
            _require(previous in steps, at, f"未知前置步骤 {previous}")
            _require(previous not in trail, at, f"前置步骤形成循环 {key} → {previous}")
            if previous not in visited:
                visit(previous)
        trail.remove(key)
        visited.add(key)

    for key in steps:
        if key not in visited:
            visit(key)

    views = spec.get("views", {})
    _require(isinstance(views, dict), "views", "应为对象")
    for key, view in views.items():
        at = f"views.{key}"
        tool_ref(key, at)
        _object(view, at, ("component",), ("rows", "key", "columns"))
        _string(view["component"], at + ".component")
        for field in ("rows", "key"):
            if field in view:
                _string(view[field], f"{at}.{field}")
        if "columns" in view:
            _strings(view["columns"], at + ".columns")

    return sha256(raw).hexdigest(), {"project": project, "title": title, "directory": root.name,
                                     "categories": list(categories.values()), "steps": list(steps.values()),
                                     "mcpServers": servers, "views": views}


def _validate_service(entry, at):
    _object(entry, at, ("readOnlyTools",), ("url", "command", "args"))
    _strings(entry["readOnlyTools"], at + ".readOnlyTools", validate=_id)
    if "url" in entry:
        field = at + ".url"
        value = _string(entry["url"], field)
        try:
            url = urlsplit(value)
            valid = url.scheme in ("http", "https") and bool(url.hostname) and url.username is None and url.port != 0
        except ValueError as exc:
            raise ValueError(f"{field}: {exc}") from exc
        _require(valid and not {"command", "args"} & entry.keys(), field, "应为有效的 MCP HTTP 连接")
    else:
        _string(entry.get("command"), at + ".command")
        for i, arg in _array(entry.get("args", []), at + ".args"):
            _require(isinstance(arg, str), f"{at}.args[{i}]", "应为文本")


def load_registry(path):
    if path is None:
        return {}, {}
    _, value = _read(path)
    at = path.name
    _object(value, at, ("version", "servers"))
    _version(value["version"], at + ".version")
    definitions = value["servers"]
    _require(isinstance(definitions, dict), at + ".servers", "应为对象")
    usable, invalid = {}, {}
    for key, entry in definitions.items():
        field = f"{at}.servers.{key}"
        try:
            _id(key, field)
            _validate_service(entry, field)
        except ValueError as exc:
            invalid[key] = str(exc)
        else:
            usable[key] = entry
    return usable, invalid


class ProjectSessions:
    def __init__(self, registry: Path | None = None):
        self.registry = registry
        self.port = None
        self._contexts = {}
        self._lock = Lock()

    def close(self, context_id, project=None):
        with self._lock:
            session = self._contexts.get(context_id)
            if session and (project is None or session["context"]["project"] == project):
                del self._contexts[context_id]

    def open(self, root, project):
        try:
            revision, context = _manifest(root, project)
        except (OSError, ValueError, RecursionError) as exc:
            return {"project": project, "title": project, "error": str(exc)}
        try:
            registered, invalid = load_registry(self.registry if self.port else None)
        except (OSError, ValueError) as exc:
            registered, invalid = {}, {}
            context["serviceError"] = str(exc)
        errors = [invalid[name] for name in context["mcpServers"] if name in invalid]
        if errors:
            context["serviceError"] = " · ".join(errors)
        definitions = {name: registered[name] for name in context["mcpServers"] if name in registered}
        references = dict.fromkeys(tool for step in context["steps"] for tool in step["tools"]) | dict.fromkeys(
            context["views"])
        if definitions:
            from excel_to_act.interfaces.studio_project_mcp import discover

            services = asyncio.run(discover(definitions))
        else:
            services = {}
        context["services"] = {
            name: {"available": services.get(name) is not None,
                   "reason": "invalidConfig" if name in invalid else "offline" if name in definitions else "notConfigured"}
            for name in context["mcpServers"]
        }
        context["tools"] = {}
        for ref in references:
            server, name = ref.split("/")
            service = services.get(server)
            tool = service.get(name) if service is not None else None
            context["tools"][ref] = ({"available": True, **tool} if tool is not None else {
                "available": False, "reason": ("notAvailable" if service is not None
                                               else context["services"][server]["reason"])})
        if self.port:
            context["tools"][PROJECT_TOOL] = {"available": True, **CHANGE_TOOL}
        for service in context["services"].values():
            if service["available"]:
                del service["reason"]

        context["id"] = context_id = secrets.token_urlsafe(24)
        context["revision"] = revision
        with self._lock:
            self._contexts[context_id] = {"root": root, "revision": revision, "definitions": definitions,
                                          "context": context, "grant": "", "grantVersion": 0, "history": []}
        return context

    def _current(self, session):
        root = session["root"]
        try:
            definitions, _ = load_registry(self.registry if self.port else None)
        except (OSError, ValueError):
            definitions = {}
        try:
            manifest = root / MANIFEST
            excel = root / "workflow" / "workflow.json"
            current = {name: definitions[name] for name in session["context"]["mcpServers"] if name in definitions}
            valid = (not excel.is_file() and manifest.resolve() == manifest
                     and sha256(manifest.read_bytes()).hexdigest() == session["revision"]
                     and current == session["definitions"])
        except (OSError, ValueError):
            valid = False
        if not valid:
            self.close(session["context"]["id"])
            raise PermissionError(_EXPIRED)

    def _session(self, context_id, project=None, grant=None):
        with self._lock:
            session = self._contexts.get(context_id)
            if (not session or (project is not None and session["context"]["project"] != project)
                    or (grant is not None and (not grant or session["grant"] != grant))):
                raise PermissionError(_EXPIRED)
        self._current(session)
        return session

    def bind_conversation(self, body):
        session = self._session(body["context"], body["project"])
        with self._lock:
            grant, version = session["grant"], session["grantVersion"]
        return lambda: self.conversation(body, session, grant, version)

    def conversation(self, body, session, grant, grant_version):
        from excel_to_act.views.studio_codex import ask_project

        context_id, project = body["context"], body["project"]
        context = session["context"]
        if (body.get("configRevision", session["revision"]) != session["revision"]
                or body.get("grantVersion", grant_version) != grant_version
                or body.get("useMcp", bool(grant)) is not bool(grant)):
            raise PermissionError(_EXPIRED)
        step = next((row for row in context["steps"] if row["id"] == body.get("step")), None)
        if step is None and (context["steps"] or body.get("step") is not None):
            raise PermissionError(_EXPIRED)
        tools = {ref: tool for ref, tool in context["tools"].items() if tool["available"]} if grant else {}

        def check_live():
            if grant:
                with self._lock:
                    if self._contexts.get(context_id) is not session or session["grant"] != grant:
                        raise PermissionError(_EXPIRED)

        def check():
            check_live()
            self._current(session)

        def run(history, invoke, log, _check_cancel):
            check()
            answer = ask_project(context, step, body["message"], history, body.get("locale"), self.port, grant,
                                 invoke=invoke)
            return {"answer": answer}

        def verified_links(ref, result):
            if result.get("isError"):
                return []
            data = result.get("structuredContent")
            if ref == PROJECT_TOOL and isinstance(data, dict):
                comparison = change_link_parameters(data)
                if not comparison:
                    return []
                binding = {"project": project, "projectRevision": session["revision"]}
                file = data.get("file")
                query = urlencode({**binding, **comparison})
                links = [{"url": "/?" + query, "label": file["path"] if file else "Git"}]
                locations = file["locations"] if file else []
                for owner in locations:
                    query = urlencode({**binding, **owner})
                    name = next(row["title"] for row in context["steps"] if row["id"] == owner["step"])
                    links.append({"url": "/?" + query, "label": name})
                return links
            artifact = data.get("artifact") if isinstance(data, dict) else None
            declared = [row for row in context["steps"] if ref in row["tools"]]
            location = step if step in declared else next(iter(declared), None)
            links = []
            if location:
                category = next(row for row in context["categories"] if row["id"] == location["category"])
                query = urlencode({"project": project, "step": location["id"], "category": category["id"],
                                   "projectRevision": session["revision"]})
                links.append({"url": "/?" + query, "label": f"{category['title']} · {location['title']}"})
            rows = [row for row in context["steps"] if any(
                candidate["path"] == artifact and candidate["available"] for candidate in row["artifacts"])]
            owner = step if step in rows else rows[0] if len(rows) == 1 else None
            if owner is None:
                return links
            try:
                content = _artifact_content(session["root"], artifact)
                digest = sha256(content).hexdigest()
                if data.get("artifactSha256", digest) != digest:
                    return links
            except (OSError, ValueError):
                return links
            query = urlencode({"project": project, "step": owner["id"], "artifact": artifact,
                               "projectRevision": session["revision"], "artifactSha256": digest})
            return [{"url": "/?" + query, "label": artifact}, *links]

        return {"version": ["project", session["revision"], session["definitions"], bool(grant), tools],
                "scope": {"configRevision": session["revision"], "authorized": bool(grant),
                          "grantVersion": grant_version, "stepTitle": step["title"] if step else context["title"]},
                "check": check, "check_live": check_live, "run": run, "tools": tools,
                "query": lambda ref, args: self.query(context_id, grant, ref, args), "link": verified_links,
                "views": context["views"], "grant": grant}

    def analysis_session(self, body):
        session = self._session(body["context"], body.get("project"))
        with self._lock:
            if not session["grant"]:
                raise PermissionError(_EXPIRED)
            return session["revision"], session["grantVersion"], session["grant"]

    def post(self, operation, body):
        context_id, project = body["context"], body["project"]
        if operation == "project-close":
            self.close(context_id, project)
            return {}
        if operation == "project-access" and body.get("enabled") is False:
            with self._lock:
                session = self._contexts.get(context_id)
                if session and session["context"]["project"] == project:
                    session["grant"] = ""
                    session["grantVersion"] += 1
                    return {"enabled": False, "grantVersion": session["grantVersion"]}
            return {"enabled": False, "grantVersion": 0}
        session = self._session(context_id, project)
        context = session["context"]
        if operation == "project-access" and body.get("enabled") is True:
            if not self.port or not any(tool["available"] for tool in context["tools"].values()):
                raise ValueError("当前项目没有可授权的只读工具。")
            with self._lock:
                if self._contexts.get(context_id) is not session:
                    raise PermissionError(_EXPIRED)
                session["grant"] = secrets.token_urlsafe(32)
                session["grantVersion"] += 1
                return {"enabled": True, "grantVersion": session["grantVersion"]}

        if operation == "project-changes":
            result = self.changes(session, {k: v for k, v in body.items() if k not in ("project", "context")})
            self._session(context_id, project)
            return result
        step = next((row for row in context["steps"] if row["id"] == body.get("step")), None)
        if operation == "project-artifact":
            path = body.get("path")
            if not step or not any(item["path"] == path for item in step["artifacts"]):
                raise ValueError("当前步骤未声明此产物。")
            try:
                content = _artifact_content(session["root"], path)
            except FileNotFoundError as exc:
                raise ValueError(f"已保存证据缺失 · {path}") from exc
            digest = sha256(content).hexdigest()
            if "artifactSha256" in body and (body.get("projectRevision") != session["revision"]
                    or body["artifactSha256"] != digest):
                raise PermissionError("产物版本已更改，请重新获取链接。")
            reply = {"artifactSha256": digest, "category": step["category"]}
            known = body.get("knownArtifactSha256", [])
            _require(isinstance(known, list), "knownArtifactSha256", "应为数组")
            if digest not in known:
                reply["text"] = content.decode("utf-8")
            return reply
        if operation != "project-chat":
            raise ValueError("不支持的项目操作。")
        if not step and (context["steps"] or body.get("step") is not None):
            raise ValueError("未找到当前步骤。")
        message = _string(body.get("message"), "message")
        _require(len(message) <= 4000, "message", "消息超过 4000 字")

        from excel_to_act.views.studio_codex import ask_project

        with self._lock:
            grant = session["grant"]
            history = session["history"][-8:]
        answer = ask_project(context, step, message, history, body.get("locale"), self.port, grant)
        self._session(context_id, project, grant or None)
        with self._lock:
            session["history"] = [*history, {"role": "user", "content": message},
                                   {"role": "assistant", "content": answer}]
        return {"answer": answer}

    def changes(self, session, body):
        context = session["context"]
        locations = {}
        for step in context["steps"]:
            paths = {PurePosixPath(file["path"]).as_posix() for file in step["artifacts"]}
            for path in paths:
                locations.setdefault(path, []).append({"step": step["id"], "category": step["category"]})
        return read_project_changes(session["root"], context["project"], body, locations=locations)

    def query(self, context_id, grant, ref, arguments):
        session = self._session(context_id, grant=grant)
        if not isinstance(ref, str) or not session["context"]["tools"].get(ref, {}).get("available"):
            raise PermissionError("当前项目未授权此只读工具。")
        _require(isinstance(arguments, dict), "arguments", "应为对象")
        if ref == PROJECT_TOOL:
            result = self.changes(session, arguments)
            self._session(context_id, grant=grant)
            return {"structuredContent": result, "content": [{"type": "text", "text": json.dumps(result, ensure_ascii=False)}]}
        from excel_to_act.interfaces.studio_project_mcp import call

        service, name = ref.split("/")
        result = asyncio.run(call(session["definitions"][service], name, arguments,
                                  lambda: self._session(context_id, grant=grant)))
        self._session(context_id, grant=grant)
        return result
