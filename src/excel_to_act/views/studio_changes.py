"""Read Git changes and exact saved scenario values within one Studio project."""

from math import isfinite
import os
from pathlib import PurePosixPath
import re
import subprocess
from threading import Timer

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.workbench.evidence import NoSavedScenarios, _step_id, saved_report


PROJECT_TOOL = ".studio/read_project_changes"
CHANGE_TOOL = {"description": "Compare changes in this project only. List Git changes, then read a tracked file "
                "using its path and state. Use offset for more rows. Never infer workflow or approval status.",
               "inputSchema": {"type": "object", "properties": {
                   "source": {"type": "string", "enum": ["git"]}, "path": {"type": "string"},
                   "state": {"type": "string", "enum": ["staged", "unstaged", "untracked", "conflicted"]},
                   "offset": {"type": "integer", "minimum": 0}}, "additionalProperties": False}}
EXCEL_CHANGES = "excel_to_act/read_project_changes"
_PAGE = 30
_MAX_PATCH = 32_000
_MAX_FILE = 1_000_000
_GIT_BINARY_PREFIX = 8_000
_MAX_BLOB_PROBE = 8_000_000
_GIT_DIFF = ["diff", "--no-ext-diff", "--no-textconv", "--no-color", "--no-renames", "--relative"]
_WORKBOOKS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm", ".xlam", ".ods"}
_EXCEL_PRIVATE = {"workflow", "input", "step1", "operators", "studio-discovery.json", "studio-progress.json",
                  "studio-replay.json"}


def _git_command(root, extra, *args):
    # Avoid inherited repository selectors and optional index writes, including Git's fsmonitor hook.
    env = {key: value for key, value in os.environ.items() if not key.upper().startswith("GIT_")}
    env["LC_ALL"] = "C"
    env["GIT_NO_LAZY_FETCH"] = "1"
    return ["git", "--no-optional-locks", "-c", "core.fsmonitor=false", *extra, "-C", str(root), *args], env


def _git(root, extra, *args, input=None):
    command, env = _git_command(root, extra, *args)
    return subprocess.run(command, capture_output=True, timeout=10, env=env, input=input)


def _allowed_path(root, label, *, excel):
    path = PurePosixPath(label)
    if (not path.parts or path.is_absolute() or ".." in path.parts or "\\" in label
            or any(part.startswith(".") and part not in (".gitignore", ".gitattributes") for part in path.parts)
            or path.suffix.lower() in _WORKBOOKS or (excel and path.parts[0].lower() in _EXCEL_PRIVATE)):
        return False
    return (root / label).resolve().is_relative_to(root)


def _mark_filtered_worktree(root, rows, drivers):
    candidates = [row for row in rows if row["state"] == "unstaged" and row["code"] == "M"]
    if not drivers or not candidates:
        return
    paths = b"".join(row["path"].encode("utf-8") + b"\x00" for row in candidates)
    attrs = _git(root, (), "check-attr", "-z", "--stdin", "filter", input=paths)
    attrs.check_returncode()
    fields = iter(attrs.stdout.removesuffix(b"\x00").split(b"\x00"))
    filtered = {path.decode("utf-8") for path, _, driver in zip(fields, fields, fields, strict=True) if driver in drivers}
    for row in candidates:
        if row["path"] in filtered:
            row.update(code="?", reason="filterUnavailable")


def _blob_has_binary_prefix(root, extra, oid):
    command, env = _git_command(root, extra, "cat-file", "blob", oid)
    with subprocess.Popen(command, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, env=env) as blob:
        timer = Timer(10, blob.kill)
        timer.start()
        try:
            prefix = blob.stdout.read(_GIT_BINARY_PREFIX)
            if len(prefix) < _GIT_BINARY_PREFIX and blob.wait(timeout=10):
                raise subprocess.CalledProcessError(blob.returncode, command)
            return b"\x00" in prefix
        finally:
            timer.cancel()
            blob.kill()


def _diff_objects(root, extra, oids):
    if not oids:
        return {}
    metadata = _git(root, extra, "cat-file", "--batch-check=%(objectsize) %(deltabase)",
                    input=b"\n".join(oids) + b"\n")
    metadata.check_returncode()
    return {oid.decode("ascii"): (int(size), not base.strip(b"0"))
            for oid, (size, base) in zip(oids, (row.split() for row in metadata.stdout.splitlines()), strict=True)}


def _oversize_is_binary(root, extra, label, worktree, oids):
    attrs = _git(root, extra, "check-attr", "-z", "diff", "--", label)
    attrs.check_returncode()
    driver = attrs.stdout.split(b"\x00")[2]
    if driver in (b"set", b"unset"):
        return driver == b"unset"
    if driver != b"unspecified":
        setting = _git(root, extra, "config", "--type=bool", "--get", "diff." + driver.decode("utf-8") + ".binary")
        if setting.returncode != 1:
            setting.check_returncode()
            return setting.stdout.strip() == b"true"
    # Git uses a NUL in the first 8,000 bytes for automatic binary detection.
    if worktree and worktree.is_file():
        with worktree.open("rb") as file:
            if b"\x00" in file.read(_GIT_BINARY_PREFIX):
                return True
    return any(_blob_has_binary_prefix(root, extra, oid) for oid in oids)


def _patch(root, extra, label, state, head, modes, oids):
    def result(status, hunks=None):
        return {"status": status, "hunks": hunks or []}

    sides = modes[:2] if state == "staged" else modes[1:]
    if state not in ("staged", "unstaged") or any(mode not in (b"000000", b"100644", b"100755") for mode in sides):
        return result("unavailable")
    worktree = root / label if state == "unstaged" else None
    oids = dict.fromkeys(oid for oid in (oids if state == "staged" else oids[1:]) if oid.strip(b"0"))
    objects = _diff_objects(root, extra, oids)
    if ((worktree and worktree.is_file() and worktree.stat().st_size > _MAX_FILE)
            or any(size > _MAX_FILE for size, _ in objects.values())):
        # A packed delta can require inflating a much larger base even when the requested prefix is short.
        probes = (oid for oid, (size, standalone) in objects.items() if standalone and size <= _MAX_BLOB_PROBE)
        return result("binary" if _oversize_is_binary(root, extra, label, worktree, probes) else "limited")
    args = ["--cached", head] if state == "staged" and head else ["--cached"] if state == "staged" else []
    patch = _git(root, [*extra, "--literal-pathspecs"], *_GIT_DIFF, *args, "--", label)
    patch.check_returncode()
    hunks = re.split(rb"(?m)^(?=@@ )", patch.stdout)
    if b"\x00" in patch.stdout or re.search(rb"(?m)^Binary files .+ differ$", hunks[0]):
        return result("binary")
    if not hunks[1:]:
        return result("metadata" if patch.stdout else "unavailable")
    available = []
    remaining = _MAX_PATCH
    for hunk in hunks[1:]:
        if len(hunk) > remaining:
            return result("limited", available + [hunk[:remaining].decode("utf-8", "replace")] if remaining else available)
        available.append(hunk.decode("utf-8", "replace"))
        remaining -= len(hunk)
    return result("text", available)


def _git_changes(root, result, offset, path, state, locations, *, excel):
    result.update(files=[], offset=offset, total=0)
    location = _git(root, (), "rev-parse", "--show-prefix")
    if location.returncode and b"not a git repository" in location.stderr:
        return {**result, "status": "noGit"}
    location.check_returncode()
    prefix = location.stdout.removesuffix(b"\n").removesuffix(b"\r")
    ignored = _git(root, (), "check-ignore", "--no-index", "--quiet", "--", ".")
    if ignored.returncode == 0:
        return {**result, "status": "ignored"}
    if ignored.returncode != 1:
        ignored.check_returncode()

    # Git's status and worktree diff may invoke clean filters from project configuration.
    settings = _git(root, (), "config", "-z", "--name-only", "--get-regexp", r"^filter\..*\.(clean|process|required)$")
    if settings.returncode not in (0, 1):
        settings.check_returncode()
    keys = settings.stdout.decode("utf-8").strip("\x00").split("\x00") if settings.stdout else []
    extra = [item for key in keys
             for item in ("-c", key + ("=false" if key.endswith(".required") else "="))]
    status = _git(root, extra, "status", "--porcelain=v2", "--branch", "-z", "--no-renames",
                  "--ignore-submodules=dirty", "--untracked-files=all", "--", ".")
    status.check_returncode()
    rows = []
    head = None
    selected = None
    for row in status.stdout.split(b"\x00"):
        if row.startswith(b"# branch.oid "):
            oid = row.split()[-1]
            head = None if oid == b"(initial)" else oid.decode("ascii")
            continue
        elif row.startswith(b"1 "):
            _, xy, _, mh, mi, mw, hh, hi, raw = row.split(b" ", 8)
            modes, oids = (mh, mi, mw), (hh, hi)
            states = [(name, chr(flag)) for name, flag in zip(("staged", "unstaged"), xy, strict=True) if flag != 46]
        elif row.startswith((b"? ", b"u ")):
            raw = row[2:] if row[:1] == b"?" else row.split(b" ", 10)[-1]
            states = [("untracked", "?")] if row[:1] == b"?" else [("conflicted", "U")]
            modes, oids = (), ()
        else:
            continue
        if not raw.startswith(prefix):
            continue
        try:
            label = raw[len(prefix):].decode("utf-8")
        except UnicodeDecodeError:
            continue
        if not _allowed_path(root, label, excel=excel):
            continue
        for change, code in states:
            item = {"path": label, "state": change, "code": code, "locations": locations.get(label, [])}
            rows.append(item)
            if (label, change) == (path, state):
                selected = (item, modes, oids)
    _mark_filtered_worktree(root, rows, {key.split(".", 1)[1].rsplit(".", 1)[0].encode("utf-8") for key in keys})
    state_of_comparison = "available" if any("reason" not in row for row in rows) else "indeterminate" if rows else "clean"
    result.update(status=state_of_comparison,
                  baseline={"head": head, "staged": ["HEAD" if head else "empty tree", "index"],
                            "unstaged": ["index", "working tree"], "untracked": ["working tree"]},
                  files=rows[offset:offset + _PAGE], total=len(rows))
    if path is not None:
        if not selected:
            result["patch"] = {"status": "unavailable", "hunks": []}
        else:
            item, modes, oids = selected
            result["file"] = item
            result["patch"] = ({"status": item["reason"], "hunks": []} if "reason" in item
                               else _patch(root, extra, path, state, head, modes, oids))
        result["files"] = []
    return result


def _scenario_rows(matrix):
    inputs = {row["address"]: row for row in matrix["inputs"] if row.get("enabled")}
    cases = {row["id"]: row["values"] for row in matrix["cases"]}
    if not cases or len(cases) != len(matrix["cases"]) or any(value.keys() - inputs.keys() for value in cases.values()):
        raise ValueError("Invalid saved scenarios")
    numbers = [row["base"] for row in inputs.values()] + [value for row in cases.values() for value in row.values()]
    if not all(type(value) in (str, bool) or type(value) in (int, float) and isfinite(value) for value in numbers):
        raise ValueError("Invalid scalar values")
    return inputs, cases


def _scenario_changes(root, result, offset):
    from excel_to_act.views import studio_matrix

    result.update(location={"step": _step_id(3), "category": "inputs"}, values=[], offset=offset, total=0)
    stamp = workflow.hash_file(root / workflow.MANIFEST_NAME)
    _, manifest = workflow.load_workflow(root)
    if workflow.workflow_origin(manifest) != "native":
        return {**result, "status": "missingDraft"}
    record = workflow.current_revision(manifest, 3)
    if not record:
        return {**result, "status": "missingSubmitted"}
    revision, digest = record["revision"], record["artifact"]["json_sha256"]
    baseline = result["baseline"] = {"submitted": {"revision": revision, "digest": digest}}
    try:
        submitted, _, read_stamp = saved_report(root, 3, "json", revision, digest, view="submitted", require_current=True)
        if read_stamp != stamp:
            raise ValueError("Workflow changed")
        old_inputs, old_cases = _scenario_rows(submitted)
    except NoSavedScenarios:
        return {**result, "status": "missingSubmitted"}
    except (OSError, ValueError, KeyError, TypeError):
        return {**result, "status": "invalidSubmitted"}
    try:
        path = root / "studio-work" / "matrix.json"
        if path.resolve() != path:
            raise ValueError("Invalid draft path")
        saved = studio_matrix._read(path)
        if not saved or saved.get("submitted") or saved.get("published"):
            return {**result, "status": "missingDraft"}
        baseline["draft"] = {"revision": saved["revision"]}
        if not studio_matrix._current(saved, manifest) or not re.fullmatch(r"[a-f0-9]{64}", saved["revision"]):
            raise ValueError("Draft does not match current source")
        new_inputs, new_cases = _scenario_rows(saved)
    except (OSError, ValueError, KeyError, TypeError, AttributeError, OverflowError):
        return {**result, "status": "invalidDraft"}
    rows = []
    for case in old_cases.keys() | new_cases.keys():
        previous, current = old_cases.get(case), new_cases.get(case)
        for address in old_inputs.keys() | new_inputs.keys():
            old = previous.get(address, old_inputs[address]["base"]) if previous is not None and address in old_inputs else None
            new = current.get(address, new_inputs[address]["base"]) if current is not None and address in new_inputs else None
            if old != new or isinstance(old, bool) != isinstance(new, bool):
                name = (new_inputs.get(address) or old_inputs[address])["name"]
                rows.append({"case": case, "address": address, "input": name, "submitted": old, "draft": new})
    if workflow.hash_file(root / workflow.MANIFEST_NAME) != stamp:
        return {**result, "status": "queryError"}
    rows.sort(key=lambda row: (row["case"], row["address"]))
    return {**result, "status": "available" if rows else "clean", "values": rows[offset:offset + _PAGE],
            "total": len(rows)}


def read_project_changes(root, project, arguments, *, locations=None, excel_root=None):
    if not isinstance(arguments, dict) or arguments.keys() - {"source", "path", "state", "offset"}:
        raise ValueError("请选择项目比较来源。")
    source = arguments.get("source", "git")
    path, state, offset = arguments.get("path"), arguments.get("state"), arguments.get("offset", 0)
    if (source not in ("git", "scenarios") or type(offset) is not int or offset < 0
            or ((path is not None or state is not None) and (source != "git" or not isinstance(path, str)
                or state not in ("staged", "unstaged", "untracked", "conflicted")))
            or (source == "scenarios" and excel_root is None)):
        raise ValueError("请选择有效的比较来源、文件状态或页码。")
    result = {"project": project, "source": source}
    try:
        if source == "scenarios":
            result = _scenario_changes(excel_root, result, offset)
        else:
            result = _git_changes(root, result, offset, path, state, locations or {}, excel=excel_root is not None)
    except (OSError, ValueError, subprocess.SubprocessError):
        return {"project": project, "source": source, "status": "queryError", "total": 0, "offset": offset}
    return {**result, "snapshot": workflow.hash_bytes(workflow.json_bytes(result))}


def change_link_parameters(result):
    file = result.get("file")
    if not result.get("snapshot") or ("patch" in result and not file):
        return None
    return {"changes": result["source"], "changesVersion": result["snapshot"], "offset": result["offset"],
            **({"path": file["path"], "state": file["state"]} if file else {})}
