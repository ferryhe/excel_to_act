"""Single-operator, loopback-only transport for the Studio web application."""

from base64 import b64encode
from gzip import compress
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
import json
from pathlib import Path
import secrets
from time import monotonic
from urllib.parse import parse_qsl, urlsplit
from zipfile import BadZipFile

from excel_to_act.views.studio import render_studio
from excel_to_act.views.studio_live import Studio
from excel_to_act.workbench.evidence import report_text, saved_report, stage_report


def _accepts_gzip(headers):
    weights = {}
    for header in headers:
        for entry in header.lower().split(","):
            coding, _, parameter = entry.partition(";")
            parameter = parameter.strip()
            try:
                weight = float(parameter[2:]) if parameter.startswith("q=") else float(not parameter)
            except ValueError:
                weight = 0
            weights[coding.strip()] = weight if 0 <= weight <= 1 else 0
    gzip_weight = weights.get("gzip", weights.get("*", 0))
    return gzip_weight > 0 and gzip_weight >= weights.get("identity", 0)


def make_server(projects: Path, project: str = "", port: int = 0, *, chat_mcp: bool = False,
                password: str | None = None, mcp_registry: Path | None = None):
    studio = Studio(projects, project, mcp_registry=mcp_registry)
    if password is None:
        password = secrets.token_urlsafe(24)
    if len(password) < 16 or not password.isascii() or not password.isprintable() or not password.strip():
        raise ValueError("Studio password must be at least 16 printable ASCII characters.")
    authorization = b"Basic " + b64encode(f"studio:{password}".encode("ascii"))
    tokens: dict[str, str] = {}
    create_token = secrets.token_urlsafe(32)

    def project_token(name):
        return tokens.setdefault(name, secrets.token_urlsafe(32))

    class Handler(BaseHTTPRequestHandler):
        _post_body_read = False

        def _discard_rejected_post(self):
            try:
                size = int(self.headers.get("Content-Length", "0"))
            except ValueError:
                return
            if not 0 < size <= 64 * 1024:
                return
            # Windows can reset the connection when closing with unread request bytes.
            timeout = self.connection.gettimeout()
            deadline = monotonic() + 0.1
            try:
                while size and (remaining := deadline - monotonic()) > 0:
                    self.connection.settimeout(remaining)
                    chunk = self.rfile.read1(size)
                    if not chunk:
                        break
                    size -= len(chunk)
            except OSError:
                pass
            finally:
                self.connection.settimeout(timeout)

        def _send(self, payload, kind="application/json", code=200, *, etag=None):
            if code in (401, 403) and self.command == "POST" and not self._post_body_read:
                self._discard_rejected_post()
            if code == 304:
                payload = ""
            elif kind == "application/json":
                payload = json.dumps(payload, ensure_ascii=False, default=str, allow_nan=False)
            content = payload.encode("utf-8")
            gzip = kind == "text/html" and _accepts_gzip(self.headers.get_all("Accept-Encoding", []))
            if gzip:
                content = compress(content, compresslevel=1, mtime=0)
            self.send_response(code)
            if code == 401:
                self.send_header("WWW-Authenticate", 'Basic realm="Excel-to-Act Studio"')
            if kind == "text/html":
                self.send_header("Vary", "Accept-Encoding")
            if gzip:
                self.send_header("Content-Encoding", "gzip")
            self.send_header("Content-Type", kind + "; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.send_header("Cache-Control", "no-store")
            if etag:
                self.send_header("ETag", etag)
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("X-Frame-Options", "DENY")
            self.send_header("Referrer-Policy", "same-origin")
            self.end_headers()
            self.wfile.write(content)

        def _check_token(self, expected):
            if not expected or not secrets.compare_digest(
                    self.headers.get("X-Studio-Token", "").encode(), expected.encode()):
                raise PermissionError("项目会话已变更，请刷新页面")

        def _request(self):
            url = urlsplit(self.path)
            params = dict(parse_qsl(url.query))
            host = self.headers.get("Host", "")
            if host not in (f"127.0.0.1:{self.server.server_port}", f"localhost:{self.server.server_port}"):
                return self._send({"error": "仅限本机访问"}, code=403)
            origin = self.headers.get("Origin")
            if self.command == "POST" and url.path in ("/api/project-query", "/api/excel-query-access",
                                                      "/api/excel-query-result"):
                credential = self.headers.get("Authorization", "")
                if origin or not credential.startswith("Bearer "):
                    raise PermissionError("项目工具查询需要当前 Agent 的只读授权。")
                body = self._json_body()
                grant = credential.removeprefix("Bearer ")
                if url.path == "/api/excel-query-access":
                    studio.require_excel_grant(grant, body["project"], body["manifest"])
                    return self._send({})
                if url.path == "/api/excel-query-result":
                    return self._send(studio.capture_excel_result(body, grant))
                return self._send(studio.project_query(body, grant))
            if (self.command == "POST" or origin) and origin != "http://" + host:
                return self._send({"error": "请从本机工作台操作"}, code=403)
            if not secrets.compare_digest(self.headers.get("Authorization", "").encode(), authorization):
                return self._send({"error": "Studio login required"}, code=401)
            if self.command == "GET":
                if url.path == "/":
                    data = studio.page(params.get("project"), params.get("context"))
                    live = data["live"]
                    live.update(token=project_token(live["project"]), createToken=create_token)
                    return self._send(render_studio(data), "text/html")
                if url.path == "/api/job":
                    job = studio.jobs[params["id"]]
                    self._check_token(tokens.get(job.project))
                    return self._send(job.snapshot())
                if url.path == "/api/conversation":
                    self._check_token(tokens.get(params.get("project")))
                    return self._send(studio.post("conversation", {**params, "action": "state",
                                                                 "offset": int(params.get("offset", "0")),
                                                                 "summary": params.get("summary") == "true",
                                                                 "wait": params.get("wait") == "true"}))
                if url.path in ("/api/report", "/api/input-evidence", "/api/reconciliation-detail",
                                "/api/formula-capabilities"):
                    self._check_token(tokens.get(params.get("project")))
                if url.path == "/api/formula-capabilities":
                    from excel_to_act.views.studio_excel import read_formula_capabilities

                    return self._send(read_formula_capabilities(studio.root(params["project"]), manifest=params["manifest"]))
                if url.path == "/api/reconciliation-detail":
                    detail, digest = studio.reconciliation_detail(
                        params["project"], revision=params.get("revision"), report_sha=params.get("report_sha"),
                        job_id=params.get("job_id"), case_id=params.get("case_id"), target=params.get("target"),
                        manifest=params.get("manifest"), grant=self.headers.get("X-Studio-Grant"))
                    etag = f'"{digest}"'
                    unchanged = self.headers.get("If-None-Match") == etag
                    return self._send(detail, code=304 if unchanged else 200, etag=etag)
                if url.path == "/api/input-evidence":
                    from excel_to_act.views.studio_inputs import read_evidence

                    report = read_evidence(studio.root(params["project"]), params["run"], params["sha"])
                    return self._send(report, "text/plain")
                if url.path == "/api/report":
                    stage = params["stage"]
                    if "revision" in params:
                        view = "submitted" if params.get("view") == "submitted" else None
                        content, _artifact, _manifest = saved_report(
                            studio.root(params["project"]), stage if stage == "boundary" else int(stage),
                            params["kind"], int(params["revision"]), params.get("sha"), view=view)
                        return self._send(content, "application/json" if view else "text/plain")
                    data = studio.snapshot(params["project"], include_batch_order=False)
                    report = stage_report(data, "boundary" if stage == "boundary" else int(stage))
                    return self._send(report_text(report, params["kind"], params.get("sha")), "text/plain")
            if self.command == "POST" and url.path.startswith("/api/"):
                if not self.headers.get("X-Studio-Token"):
                    raise PermissionError("项目会话已变更，请刷新页面")
                if url.path == "/api/create":
                    self._check_token(create_token)
                if url.path == "/api/create":
                    result = studio.create(params["project"], params["filename"], BytesIO(self._read_body(512)))
                    return self._send({**result, "jobToken": project_token(params["project"])})
                body = self._json_body()
                operation = url.path[5:]
                owner = studio.jobs[body["id"]].project if operation in ("pause", "resume") else body["project"]
                self._check_token(tokens.get(owner))
                return self._send(studio.post(operation, body))
            self._send({"error": "未知地址"}, code=404)

        def _read_body(self, max_mb):
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= max_mb * 1024**2:
                raise ValueError("请求为空或超出大小限制")
            raw = self.rfile.read(size)
            self._post_body_read = True
            return raw

        def _json_body(self):
            body = json.loads(self._read_body(16))
            if not isinstance(body, dict):
                raise ValueError("请求格式无效")
            return body

        def do_GET(self):
            try:
                self._request()
            except (ConnectionError, TimeoutError):
                return
            except PermissionError as exc:
                self._send({"error": str(exc)}, code=403)
            except (OSError, ValueError, KeyError, TypeError, BadZipFile) as exc:
                self._send({"error": str(exc)}, code=400)
            except Exception as exc:
                self._send({"error": str(exc)}, code=500)

        do_POST = do_GET

    if chat_mcp:
        from importlib.util import find_spec

        if find_spec("mcp") is None:
            raise ValueError("请先安装 MCP 扩展 pip install 'excel-to-act[mcp]'")
    class Server(ThreadingHTTPServer):
        def server_close(self):
            try:
                studio.conversations.close()
            finally:
                super().server_close()

    server = Server(("127.0.0.1", port), Handler)
    server.password = password
    if chat_mcp:
        studio.chat_mcp_port = server.server_port
        studio.project_sessions.port = server.server_port
    return server
