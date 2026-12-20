"""Loopback-only transport for the Studio web application."""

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


def make_server(projects: Path, project: str = "", port: int = 0, *, chat_mcp: bool = False):
    studio = Studio(projects, project)

    class Handler(BaseHTTPRequestHandler):
        def _send(self, payload, kind="application/json", code=200):
            if kind == "application/json":
                payload = json.dumps(payload, ensure_ascii=False, default=str, allow_nan=False)
            content = payload.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", kind + "; charset=utf-8")
            self.send_header("Content-Length", str(len(content)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.send_header("X-Frame-Options", "DENY")
            self.end_headers()
            self.wfile.write(content)

        def _request(self):
            url = urlsplit(self.path)
            params = dict(parse_qsl(url.query))
            host = self.headers.get("Host", "")
            if host not in (f"127.0.0.1:{self.server.server_port}", f"localhost:{self.server.server_port}"):
                return self._send({"error": "仅限本机访问"}, code=403)
            if self.command == "GET":
                if url.path == "/":
                    return self._send(render_studio(studio.page(params.get("project"))), "text/html")
                if url.path == "/api/input-evidence":
                    from excel_to_act.views.studio_inputs import read_evidence

                    report = read_evidence(studio.root(params["project"]), params["run"], params["sha"])
                    return self._send(report, "text/plain")
                if url.path == "/api/report":
                    data = studio.snapshot(params["project"])
                    stage = params["stage"]
                    report = stage_report(data, "boundary" if stage == "boundary" else int(stage))
                    return self._send(report_text(report, params["kind"], params.get("sha")), "text/plain")
            if (self.headers.get("Origin", "http://" + host) != "http://" + host
                    or not secrets.compare_digest(self.headers.get("X-Studio-Token", ""), studio.token)):
                return self._send({"error": "会话已变更，请刷新页面"}, code=403)
            if self.command == "GET" and url.path == "/api/job":
                return self._send(studio.jobs[params["id"]].snapshot())
            if self.command == "POST" and url.path.startswith("/api/"):
                size = int(self.headers.get("Content-Length", "0"))
                if not 0 < size <= (512 if url.path == "/api/create" else 16) * 1024**2:
                    raise ValueError("请求为空或超出大小限制")
                raw = self.rfile.read(size)
                if url.path == "/api/create":
                    return self._send(studio.create(params["project"], params["filename"], BytesIO(raw)))
                body = json.loads(raw)
                if not isinstance(body, dict):
                    raise ValueError("请求格式无效")
                return self._send(studio.post(url.path[5:], body))
            self._send({"error": "未知地址"}, code=404)

        def do_GET(self):
            try:
                self._request()
            except (ConnectionError, TimeoutError):
                return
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
    if chat_mcp:
        studio.chat_mcp_port = server.server_port
    return server
