"""Studio's isolated, local Codex App Server connection."""

from contextlib import contextmanager
from itertools import count
import json
import os
from pathlib import Path
from queue import Empty, Queue
import subprocess
from tempfile import TemporaryDirectory
from threading import Lock, Thread

from excel_to_act.views.studio_codex import _executable


class AppError(ValueError):
    pass


_DISABLED = ("shell_tool", "unified_exec", "multi_agent", "multi_agent_v2", "apps", "plugins", "hooks",
             "browser_use", "computer_use", "memories", "image_generation", "goals", "code_mode")


def profile_path(projects):
    personal = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex").resolve()
    default = (Path(os.environ["LOCALAPPDATA"]) / "ExcelToAct" if os.environ.get("LOCALAPPDATA") else
               Path.home() / ".local" / "state" / "excel-to-act") / "codex"
    path = Path(os.environ.get("EXCEL_TO_ACT_CODEX_HOME") or default).expanduser()
    if not path.is_absolute():
        raise AppError("profile")
    path = path.resolve()
    if (path.is_relative_to(projects) or path.is_relative_to(personal)
            or path.is_relative_to((Path.home() / ".codex").resolve())):
        raise AppError("profile")
    return path


def _check_profile(home):
    # This profile accepts Codex login credentials, with an application-controlled configuration.
    if any((home / name).exists() for name in ("config.toml", "AGENTS.md", "AGENTS.override.md", "hooks.json", "rules")):
        raise AppError("profile")


def _command(home):
    _check_profile(home)
    return [_executable(), "app-server", "--listen", "stdio://",
            *[arg for feature in _DISABLED for arg in ("--disable", feature)],
            "--enable", "skip_host_skill_discovery", "--enable", "fast_mode",
            "-c", 'web_search="disabled"', "-c", "project_doc_max_bytes=0",
            "-c", "skills.include_instructions=false", "-c", "mcp_servers={}",
            "-c", 'cli_auth_credentials_store="file"',
            "-c", 'approval_policy="never"', "-c", 'sandbox_mode="read-only"']


class AppServer:
    def __init__(self, home):
        self.home = home
        self.work = TemporaryDirectory(prefix="excel-to-act-app-")
        self.lock = Lock()
        self.pending = {}
        self.events = {}
        self.ids = count(1)
        self.dead = False
        try:
            home.mkdir(parents=True, exist_ok=True)
            env = {**os.environ, "CODEX_HOME": str(home), "HOME": self.work.name, "USERPROFILE": self.work.name}
            for name in ("OPENAI_API_KEY", "CODEX_API_KEY", "CODEX_ACCESS_TOKEN"):
                env.pop(name, None)
            self.process = subprocess.Popen(
                _command(home), cwd=self.work.name, env=env,
                stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, encoding="utf-8",
                errors="replace", creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
            )
        except (OSError, ValueError) as exc:
            self.work.cleanup()
            raise AppError("profile" if str(exc) == "profile" else "startup") from exc
        self.reader = Thread(target=self._read, daemon=True)
        self.reader.start()
        try:
            self.request("initialize", {"clientInfo": {"name": "excel-to-act-studio", "version": "1"},
                                        "capabilities": {"experimentalApi": True}})
            self.send({"method": "initialized"})
        except AppError:
            self.close()
            raise

    def verify(self):
        _check_profile(self.home)
        config = self.request("config/read", {"includeLayers": False, "cwd": self.work.name})["config"]
        features = config.get("features") or {}
        if (config.get("sandbox_mode") != "read-only" or config.get("approval_policy") != "never"
                or config.get("web_search") != "disabled" or config.get("project_doc_max_bytes") != 0
                or any(config.get(key) for key in ("mcp_servers", "plugins", "developer_instructions", "instructions",
                                                   "model_instructions_file", "hooks"))
                or any(features.get(key) is not False for key in _DISABLED)
                or features.get("skip_host_skill_discovery") is not True):
            raise AppError("profile")
        if not self.request("account/read", {"refreshToken": False}).get("account"):
            raise AppError("login")

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.close()

    def close(self):
        if self.process.poll() is None:
            self.process.terminate()
            try:
                self.process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                self.process.kill()
                self.process.wait(timeout=5)
        self.reader.join(timeout=5)
        self.process.stdin.close()
        self.process.stdout.close()
        self.work.cleanup()

    def send(self, message):
        with self.lock:
            if self.dead:
                raise AppError("connection")
            try:
                self.process.stdin.write(json.dumps(message, ensure_ascii=False) + "\n")
                self.process.stdin.flush()
            except (OSError, ValueError) as exc:
                raise AppError("connection") from exc

    def request(self, method, params, *, timeout=25):
        reply = Queue()
        with self.lock:
            key = next(self.ids)
            self.pending[key] = reply
        try:
            self.send({"id": key, "method": method, "params": params})
            try:
                response = reply.get(timeout=timeout)
            except Empty as exc:
                raise AppError("timeout") from exc
            if response is None:
                raise AppError("connection")
            if "error" in response:
                error = str(response["error"].get("message", "")).lower()
                if method == "thread/resume" and any(text in error for text in ("no rollout", "not found", "not materialized")):
                    raise AppError("missingThread")
                raise AppError(_error_code(error))
            return response["result"]
        finally:
            with self.lock:
                self.pending.pop(key, None)

    @contextmanager
    def subscribe(self, thread_id):
        events = Queue()
        with self.lock:
            if self.dead or thread_id in self.events:
                raise AppError("connection")
            self.events[thread_id] = events
        try:
            yield events
        finally:
            with self.lock:
                self.events.pop(thread_id, None)

    def _read(self):
        try:
            for line in self.process.stdout:
                message = json.loads(line)
                key, method = message.get("id"), message.get("method")
                with self.lock:
                    queue = (self.events.get(message.get("params", {}).get("threadId")) if method else
                             self.pending.get(key))
                if key is not None and method and (method != "item/tool/call" or queue is None):
                    self.send({"id": key, "error": {"code": -32601, "message": "Unavailable in read-only Studio"}})
                elif queue is not None:
                    queue.put(message)
        except (AppError, OSError, ValueError):
            pass
        finally:
            with self.lock:
                self.dead = True
                for queue in (*self.pending.values(), *self.events.values()):
                    queue.put(None)


def _error_code(error):
    if any(word in error for word in ("unauthorized", "not logged in", "token expired", "401", "authentication", "登录")):
        return "login"
    if any(word in error for word in ("429", "quota", "usage limit", "rate limit", "额度")):
        return "quota"
    if any(word in error for word in ("connection", "network", "dns", "timed out", "无法连接")):
        return "connection"
    if "超过 180 秒" in error:
        return "timeout"
    return "codex"
