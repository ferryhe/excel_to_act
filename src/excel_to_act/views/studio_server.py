"""Single-operator, loopback-only transport for the Studio web application."""

from base64 import b64encode
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
import json
from pathlib import Path
import secrets
from urllib.parse import parse_qsl, urlsplit
from zipfile import BadZipFile

from excel_to_act.views.studio import render_studio
from excel_to_act.views.studio_live import Studio
from excel_to_act.workbench.evidence import report_text, stage_report


def make_server(projects: Path, project: str = "", port: int = 0, *, chat_mcp: bool = False,
                password: str | None = None):
    studio = Studio(projects, project)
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
        def _send(self, payload, kind="application/json", code=200):
            if kind == "application/json":
                payload = json.dumps(payload, ensure_ascii=False, default=str, allow_nan=False)
            content = payload.encode("utf-8")
            self.send_response(code)
            if code == 401:
                self.send_header("WWW-Authenticate", 'Basic realm="Excel-to-Act Studio"')
            self.send_header("Content-Type", kind + "; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.send_header("Cache-Control", "no-store")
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
            if (self.command == "POST" or origin) and origin != "http://" + host:
                return self._send({"error": "请从本机工作台操作"}, code=403)
            if not secrets.compare_digest(self.headers.get("Authorization", "").encode(), authorization):
                return self._send({"error": "Studio login required"}, code=401)
            if self.command == "GET":
                if url.path == "/":
                    data = studio.page(params.get("project"))
                    live = data["live"]
                    live.update(token=project_token(live["project"]), createToken=create_token)
                    return self._send(render_studio(data), "text/html")
                if url.path == "/api/job":
                    job = studio.jobs[params["id"]]
                    self._check_token(tokens.get(job.project))
                    return self._send(job.snapshot())
                if url.path in ("/api/report", "/api/input-evidence"):
                    self._check_token(tokens.get(params.get("project")))
                if url.path == "/api/input-evidence":
                    from excel_to_act.views.studio_inputs import read_evidence

                    report = read_evidence(studio.root(params["project"]), params["run"], params["sha"])
                    return self._send(report, "text/plain")
                if url.path == "/api/report":
                    data = studio.snapshot(params["project"])
                    stage = params["stage"]
                    report = stage_report(data, "boundary" if stage == "boundary" else int(stage))
                    return self._send(report_text(report, params["kind"], params.get("sha")), "text/plain")
            if self.command == "POST" and url.path.startswith("/api/"):
                if not self.headers.get("X-Studio-Token"):
                    raise PermissionError("项目会话已变更，请刷新页面")
                if url.path == "/api/create":
                    self._check_token(create_token)
                size = int(self.headers.get("Content-Length", "0"))
                if not 0 < size <= (512 if url.path == "/api/create" else 16) * 1024**2:
                    raise ValueError("请求为空或超出大小限制")
                raw = self.rfile.read(size)
                if url.path == "/api/create":
                    result = studio.create(params["project"], params["filename"], BytesIO(raw))
                    return self._send({**result, "jobToken": project_token(params["project"])})
                body = json.loads(raw)
                if not isinstance(body, dict):
                    raise ValueError("请求格式无效")
                operation = url.path[5:]
                owner = studio.jobs[body["id"]].project if operation in ("pause", "resume") else body["project"]
                self._check_token(tokens.get(owner))
                return self._send(studio.post(operation, body))
            self._send({"error": "未知地址"}, code=404)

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
    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    server.password = password
    if chat_mcp:
        studio.chat_mcp_port = server.server_port
    return server
