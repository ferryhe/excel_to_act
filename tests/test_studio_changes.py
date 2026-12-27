"""Project comparisons use temporary repositories and saved workflow evidence."""

import asyncio
from base64 import b64encode
from concurrent.futures import ThreadPoolExecutor
import os
from pathlib import Path
from shutil import copytree
from struct import pack
import subprocess
import sys
from zlib import compress, crc32

from openpyxl import Workbook, load_workbook
import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_matrix
from excel_to_act.views.studio_conversation import Conversations
from excel_to_act.views.studio_live import Studio
from test_studio import studio_workflow  # noqa: F401
from test_studio_conversation import SimulatedApp
from test_studio_live import reconciliation_server
from test_studio_projects import bridge_query, loopback
from test_studio_workspace import _scenario_revision


def git(root, *args):
    return subprocess.run(["git", "-C", str(root), *args], check=True, capture_output=True).stdout


@pytest.fixture
def research_changes(tmp_path):
    root = tmp_path / "research"
    copytree(Path(__file__).resolve().parents[1] / "examples/studio/research", root)
    git(tmp_path, "init", "-q")
    (tmp_path / "outside.md").write_text("Before outside\n", encoding="utf-8")
    (root / ".gitignore").write_text("ignored.md\n", encoding="utf-8")
    (root / "notes.txt").write_text("Original notes\n", encoding="utf-8")
    (root / "image.bin").write_bytes(b"before\0")
    (root / "source.xlsx").write_bytes(b"synthetic workbook")
    (root / ".studio.sqlite3").write_bytes(b"synthetic session data")
    git(tmp_path, "add", "--all")
    git(tmp_path, "-c", "user.name=Test", "-c", "user.email=test@example.com", "commit", "-qm", "baseline")
    (root / "sources.md").write_text("Staged source\n", encoding="utf-8")
    git(tmp_path, "add", "research/sources.md")
    (root / "sources.md").write_text("Working source\n", encoding="utf-8")
    (root / "notes.txt").write_text("New notes\n", encoding="utf-8")
    (root / "image.bin").write_bytes(b"after\0")
    (root / "source.xlsx").write_bytes(b"synthetic replacement")
    (root / ".studio.sqlite3").write_bytes(b"synthetic replacement")
    (root / "new.md").write_text("Untracked content\n", encoding="utf-8")
    (root / "ignored.md").write_text("Ignore\n", encoding="utf-8")
    (tmp_path / "outside.md").write_text("Unrelated change\n", encoding="utf-8")
    return root


def test_project_changes_share_an_authorized_read_only_git_view(research_changes):
    root = research_changes
    studio = Studio(root.parent)
    studio.project_sessions.port = 1
    context = studio.page(root.name)["projectContext"]
    binding = {"context": context["id"], "project": root.name}
    index = (root.parent / ".git" / "index").read_bytes()
    status = git(root.parent, "--no-optional-locks", "status", "--porcelain=v1", "-z")
    files = {p.relative_to(root): p.read_bytes() for p in root.rglob("*") if p.is_file()}

    def read(**arguments):
        return studio.post("project-changes", {**binding, "source": "git", **arguments})

    listing = read()
    assert listing["status"] == "available"
    assert listing["baseline"]["head"] == git(root.parent, "rev-parse", "HEAD").decode().strip()
    rows = {(row["path"], row["state"]): row for row in listing["files"]}
    assert rows.keys() == {("sources.md", "staged"), ("sources.md", "unstaged"), ("notes.txt", "unstaged"),
                           ("new.md", "untracked"), ("image.bin", "unstaged")}
    assert rows["sources.md", "staged"]["locations"] == [{"step": "find", "category": "sources"}]
    assert not rows["notes.txt", "unstaged"]["locations"]
    staged = read(path="sources.md", state="staged")
    working = read(path="sources.md", state="unstaged")
    assert "+Staged source" in staged["patch"]["hunks"][0]
    assert "-Staged source" in working["patch"]["hunks"][0]
    assert "+Working source" in working["patch"]["hunks"][0]
    assert read(path="image.bin", state="unstaged")["patch"] == {"status": "binary", "hunks": []}
    assert read(path="new.md", state="untracked")["patch"] == {"status": "unavailable", "hunks": []}
    studio.post("project-access", {**binding, "enabled": True})
    _, _, grant = studio.project_sessions.analysis_session(binding)

    def query(**arguments):
        return studio.project_sessions.query(context["id"], grant, ".studio/read_project_changes", arguments)

    assert query()["structuredContent"] == listing
    assert query(path="sources.md", state="staged")["structuredContent"] == staged
    studio.post("project-access", {**binding, "enabled": False})
    with pytest.raises(PermissionError):
        query()
    assert (root.parent / ".git" / "index").read_bytes() == index
    assert git(root.parent, "--no-optional-locks", "status", "--porcelain=v1", "-z") == status
    assert {p.relative_to(root): p.read_bytes() for p in root.rglob("*") if p.is_file()} == files


def test_project_changes_list_submodule_pointers_without_reading_submodule_edits(tmp_path):
    repository, dependency = tmp_path / "superproject", tmp_path / "dependency"
    repository.mkdir()
    dependency.mkdir()
    project = repository / "research"
    copytree(Path(__file__).resolve().parents[1] / "examples/studio/research", project)
    git(repository, "init", "-q")
    git(dependency, "init", "-q")

    def commit(root, message):
        git(root, "-c", "user.name=Test", "-c", "user.email=test@example.com", "commit", "-qm", message)

    (dependency / "reference.md").write_text("First reference version\n", encoding="utf-8")
    git(dependency, "add", "reference.md")
    commit(dependency, "first reference")
    git(repository, "-c", "protocol.file.allow=always", "submodule", "add", dependency.as_uri(), "research/reference")
    git(repository, "add", "--all")
    commit(repository, "first pointer")

    submodule = project / "reference"
    internal = submodule / "reference.md"
    scratch = submodule / "local.md"
    internal.write_text("Second reference version\n", encoding="utf-8")
    scratch.write_text("Local submodule note\n", encoding="utf-8")
    studio = Studio(repository)
    studio.project_sessions.port = 1
    context = studio.page(project.name)["projectContext"]
    binding = {"project": project.name, "context": context["id"]}
    studio.post("project-access", {**binding, "enabled": True})
    _, _, grant = studio.project_sessions.analysis_session(binding)
    indexes = [Path(git(root, "rev-parse", "--path-format=absolute", "--git-path", "index").decode().strip())
               for root in (repository, submodule)]

    def checked_read(**args):
        paths = [*indexes, internal, scratch]
        before = [path.read_bytes() for path in paths]
        result = studio.post("project-changes", {**binding, **args})
        agent = studio.project_sessions.query(context["id"], grant, ".studio/read_project_changes", args)
        assert agent["structuredContent"] == result
        assert [path.read_bytes() for path in paths] == before
        return result

    assert checked_read()["status"] == "clean"
    git(submodule, "add", "reference.md")
    commit(submodule, "second reference")
    for state, native in (("unstaged", b"1 .M S"), ("staged", b"1 M. S")):
        if state == "staged":
            git(repository, "add", "research/reference")
        assert native in git(project, "--no-optional-locks", "status", "--porcelain=v2", "--ignore-submodules=dirty", "--", ".")
        result = checked_read()
        assert result["status"] == "available"
        assert result["files"] == [{"path": "reference", "state": state, "code": "M", "locations": []}]
        assert checked_read(path="reference", state=state)["patch"] == {"status": "unavailable", "hunks": []}


def test_project_changes_report_ancestor_ignored_project(tmp_path):
    root = tmp_path / "research"
    copytree(Path(__file__).resolve().parents[1] / "examples/studio/research", root)
    git(tmp_path, "init", "-q")
    git(tmp_path, "add", "--all")
    git(tmp_path, "-c", "user.name=Test", "-c", "user.email=test@example.com", "commit", "-qm", "baseline")
    (tmp_path / ".gitignore").write_text("/research/\n", encoding="utf-8")
    (tmp_path / "outside.md").write_text("Unrelated change\n", encoding="utf-8")
    (root / "sources.md").write_text("Already tracked before ignore\n", encoding="utf-8")
    studio = Studio(root.parent)
    studio.project_sessions.port = 1
    context = studio.page(root.name)["projectContext"]
    binding = {"context": context["id"], "project": root.name}
    result = studio.post("project-changes", {**binding, "source": "git"})
    assert result["status"] == "ignored" and not result["files"]
    studio.post("project-access", {**binding, "enabled": True})
    _, _, grant = studio.project_sessions.analysis_session(binding)
    assert studio.project_sessions.query(context["id"], grant, ".studio/read_project_changes", {})[
        "structuredContent"] == result


def test_generic_cli_bridge_reads_only_while_project_is_authorized(research_changes, monkeypatch):
    root = research_changes
    studio = Studio(root.parent)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *_a, **_k: studio)
    with loopback(root.parent, None) as server:
        context = studio.page(root.name)["projectContext"]
        body = {"project": root.name, "context": context["id"]}
        args = {"path": "notes.txt", "state": "unstaged"}
        studio.post("project-access", {**body, "enabled": True})
        _, _, grant = studio.project_sessions.analysis_session(body)
        binding = server.server_port, context["id"], grant
        reply = bridge_query(root, binding, ".studio/read_project_changes", args)
        assert reply.structuredContent == studio.post("project-changes", {**body, **args})
        assert "+New notes" in reply.structuredContent["patch"]["hunks"][0]
        studio.post("project-access", {**body, "enabled": False})
        assert bridge_query(root, binding, ".studio/read_project_changes", args).isError


def test_git_changes_locate_declared_relative_artifacts(research_changes):
    root = research_changes
    config = root / "studio.json"
    spec = workflow.read_json(config)
    spec["steps"][0]["artifacts"] = ["./sources.md"]
    config.write_bytes(workflow.json_bytes(spec))
    studio = Studio(root.parent)
    context = studio.page(root.name)["projectContext"]
    body = {"project": root.name, "context": context["id"]}
    result = studio.post("project-changes", body)
    assert [row["locations"] for row in result["files"] if row["path"] == "sources.md"] == [
        [{"step": "find", "category": "sources"}], [{"step": "find", "category": "sources"}],
    ]
    artifact = studio.post("project-artifact", {**body, "step": "find", "path": "./sources.md"})
    assert artifact["text"].splitlines() == ["Working source"]


def test_git_lfs_worktree_with_a_disabled_filter_is_not_reported_as_a_text_change(tmp_path):
    from excel_to_act.views.studio_changes import read_project_changes

    if subprocess.run(["git", "lfs", "version"], capture_output=True).returncode:
        pytest.skip("Git LFS required")
    git(tmp_path, "init", "-q")
    git(tmp_path, "lfs", "install", "--local", "--skip-smudge")
    git(tmp_path, "lfs", "track", "data.csv")
    data = tmp_path / "data.csv"
    original = "month,value\njan,100\n"
    data.write_text(original, encoding="utf-8")
    git(tmp_path, "add", "--all")
    git(tmp_path, "-c", "user.name=Test", "-c", "user.email=test@example.com", "commit", "-qm", "baseline")
    previous = data.stat()
    data.write_text(original, encoding="utf-8")
    os.utime(data, (previous.st_atime, previous.st_mtime + 3))
    index = (tmp_path / ".git" / "index").read_bytes()
    assert not git(tmp_path, "--no-optional-locks", "status", "--porcelain")
    result = read_project_changes(tmp_path, "lfs", {})
    assert result["status"] == "indeterminate"
    assert result["files"][0]["code"] == "?" and result["files"][0]["reason"] == "filterUnavailable"
    args = {"path": data.name, "state": "unstaged"}
    assert read_project_changes(tmp_path, "lfs", args)["patch"] == {"status": "filterUnavailable", "hunks": []}
    assert (tmp_path / ".git" / "index").read_bytes() == index and data.read_text(encoding="utf-8") == original

    data.write_text(original.replace("100", "175"), encoding="utf-8")
    git(tmp_path, "add", data.name)
    data.write_text(original.replace("100", "200"), encoding="utf-8")
    assert read_project_changes(tmp_path, "lfs", {**args, "state": "staged"})["patch"]["status"] == "text"
    assert read_project_changes(tmp_path, "lfs", args)["patch"]["status"] == "filterUnavailable"


def test_git_changes_distinguish_clean_unborn_and_query_failure(tmp_path, monkeypatch):
    from excel_to_act.views import studio_changes

    git(tmp_path, "init", "-q")
    assert studio_changes.read_project_changes(tmp_path, "example", {})["status"] == "clean"
    (tmp_path / "new.txt").write_text("New staged file\n", encoding="utf-8")
    git(tmp_path, "add", "new.txt")
    args = {"path": "new.txt", "state": "staged"}
    result = studio_changes.read_project_changes(tmp_path, "example", args)
    assert result["baseline"]["staged"] == ["empty tree", "index"]
    assert "+New staged file" in result["patch"]["hunks"][0]

    def timed_out(*_args):
        raise subprocess.TimeoutExpired("git", 10)

    monkeypatch.setattr(studio_changes, "_git", timed_out)
    assert studio_changes.read_project_changes(tmp_path, "example", {})["status"] == "queryError"


def test_large_git_blob_uses_attributes_without_reading_the_entire_blob(tmp_path, monkeypatch):
    from excel_to_act.views import studio_changes

    git(tmp_path, "init", "-q")
    (tmp_path / "large.txt").write_bytes(b"a\n" * 4_100_000)
    git(tmp_path, "add", "large.txt")

    def unexpected_blob_read(*_args):
        pytest.fail("An oversized Git blob was opened for a prefix probe")

    monkeypatch.setattr(studio_changes, "_blob_has_binary_prefix", unexpected_blob_read)
    args = {"path": "large.txt", "state": "staged"}
    assert studio_changes.read_project_changes(tmp_path, "example", args)["patch"] == {"status": "limited", "hunks": []}
    (tmp_path / ".gitattributes").write_text("large.txt -diff\n", encoding="utf-8")
    assert studio_changes.read_project_changes(tmp_path, "example", args)["patch"] == {"status": "binary", "hunks": []}


@pytest.fixture
def excel_changes(studio_workflow):  # noqa: F811
    root, _, design, _ = studio_workflow
    submitted = _scenario_revision(root, design, "scenario", 2)
    path = root / "studio-work" / "matrix.json"
    path.parent.mkdir(exist_ok=True)
    data = {"binding": studio_matrix._binding(workflow.load_workflow(root)[1]),
            "inputs": [{"address": "Model!A1", "name": "Volume draft name", "base": 1, "enabled": True}],
            "cases": [{"id": "scenario-00", "kind": "baseline", "values": {}},
                      {"id": "scenario-01", "kind": "single", "values": {"Model!A1": 7}}], "outputs": ["GP"]}

    def save(value):
        data["cases"][1]["values"]["Model!A1"] = value
        data.pop("revision", None)
        data["revision"] = workflow.hash_bytes(workflow.json_bytes(data))
        path.write_bytes(workflow.json_bytes(data))
        return data["revision"]

    return root, submitted, path, save


def test_saved_scenario_changes_use_exact_values_and_the_existing_excel_grant(excel_changes, monkeypatch):
    from excel_to_act.interfaces.mcp_server import make_mcp
    from mcp.server.fastmcp.exceptions import ToolError

    root, submitted, path, save = excel_changes
    draft = save(7)
    studio = Studio(root.parent.parent, root.parent.name)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *_a, **_k: studio)
    before = (root / "workflow.json").read_bytes()
    body = {"project": root.parent.name, "source": "scenarios"}
    assert studio.post("project-changes", {**body, "source": "git"})["status"] == "noGit"
    result = studio.post("project-changes", body)
    assert result["status"] == "available", result
    assert result["location"] == {"step": "step-3", "category": "inputs"}
    assert result["baseline"]["submitted"]["revision"] == submitted["revision"]
    assert result["baseline"]["draft"]["revision"] == draft
    assert [(row["case"], row["address"], row["submitted"], row["draft"]) for row in result["values"]] == [
        ("scenario-01", "Model!A1", 2, 7),
    ]

    with loopback(studio.projects, None) as server:
        manifest = studio.page(root.parent.name)["live"]["manifest"]
        access = {"project": root.parent.name, "manifest": manifest, "enabled": True}
        grant = studio.post("chat-mcp", access)["grant"]
        agent = make_mcp(studio.projects, root.parent.name, port=server.server_port, expected_manifest=manifest,
                         studio_grant=grant)

        def read():
            return asyncio.run(agent.call_tool("read_project_changes", {"source": "scenarios"}))[1]

        assert read() == result
        new_draft = save(9)
        changed = read()
        assert changed == studio.post("project-changes", body)
        assert changed["baseline"]["draft"]["revision"] == new_draft != draft
        assert changed["values"][0]["draft"] == 9
        studio.post("chat-mcp", {**access, "enabled": False, "grant": grant})
        with pytest.raises(ToolError, match="授权"):
            read()

    (root / submitted["artifact"]["json"]).unlink()
    assert studio.post("project-changes", body)["status"] == "invalidSubmitted"
    assert (root / "workflow.json").read_bytes() == before
    assert path.is_file()


def test_stale_and_unmatched_saved_scenarios(excel_changes):
    root, _, path, save = excel_changes
    save(7)
    studio = Studio(root.parent.parent, root.parent.name)
    args = {"project": root.parent.name, "source": "scenarios"}
    raw = workflow.read_json(path)
    raw["cases"][1]["id"] = "new-case"
    path.write_bytes(workflow.json_bytes(raw))
    differences = studio.post("project-changes", args)
    assert [(r["case"], r["submitted"], r["draft"]) for r in differences["values"]] == [
        ("new-case", None, 7), ("scenario-01", 2, None),
    ]
    raw["binding"][0] = "0" * 64
    path.write_bytes(workflow.json_bytes(raw))
    assert studio.post("project-changes", args)["status"] == "invalidDraft"
    path.unlink()
    assert studio.post("project-changes", args)["status"] == "missingDraft"


@pytest.fixture
def source_bound_scenarios(tmp_path):
    project = tmp_path / "model"
    project.mkdir()
    spreadsheet = project / "source.xlsx"
    book = Workbook()
    book.active.title = "Model"
    book.active["A1"] = 1
    book.save(spreadsheet)
    source = {"source_id": "synthetic", "run_id": "source", "workbook_path": str(spreadsheet),
              "workbook_sha256": workflow.hash_file(spreadsheet)}
    root, _ = workflow.create_workflow(project / "workflow", source)

    def approve(stage):
        for reviewer in ("agent", "human"):
            workflow.record_decision(root, stage, reviewer, "approve", "Synthetic test")

    extracted = workflow.append_stage_artifact(root, 1, "extraction.json", {}, "# Extraction")
    approve(1)
    indexed = workflow.append_stage_artifact(root, 2, "index.json", {}, "# Index",
                                             input_stages={1: extracted["artifact"]})
    approve(2)
    cases, files = [], []
    for value, case, kind in ((1, "saved", "baseline"), (2, "single_001", "single")):
        request = root / f"{case}.json"
        request.write_bytes(workflow.json_bytes({"inputs": {"volume": {"values": value}}, "external_data": {}}))
        files.append({"path": str(request), "sha256": workflow.hash_file(request)})
        cases.append({"id": case, "kind": kind})
    record = workflow.append_stage_artifact(root, 3, "input_boundary.json", {
        "schema_version": "step3.input_boundary.v1", "phase": "input_boundary", "source": source,
        "target_selection": {"targets": [{"selector": "GP"}]},
        "sample_boundary": {"request_case_count": 2, "matrix_cases": cases, "request_cases": files,
                            "request_fields": [{"name": "volume", "source_cells": ["Model!A1"]}],
                            "external_vectors": []},
    }, "# Boundary", input_stages={2: indexed["artifact"]}, input_files={"source_workbook": spreadsheet})
    draft = root / "studio-work" / "matrix.json"
    draft.parent.mkdir()
    matrix = {"binding": studio_matrix._binding(workflow.load_workflow(root)[1]), "outputs": ["GP"],
              "inputs": [{"address": "Model!A1", "name": "Volume", "base": 1, "enabled": True}],
              "cases": [{**cases[0], "values": {}}, {**cases[1], "values": {"Model!A1": 7}}]}
    matrix["revision"] = workflow.hash_bytes(workflow.json_bytes(matrix))
    draft.write_bytes(workflow.json_bytes(matrix))
    return root, indexed, record, spreadsheet, draft, approve


@pytest.mark.parametrize("changed", ["stage2-report", "source-workbook"])
def test_saved_scenario_comparison_requires_current_upstream_evidence(source_bound_scenarios, changed, monkeypatch):
    from excel_to_act.interfaces.mcp_server import make_mcp
    from excel_to_act.workbench.evidence import saved_report

    root, indexed, record, spreadsheet, draft, approve = source_bound_scenarios
    studio = Studio(root.parent.parent, root.parent.name)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *_a, **_k: studio)
    args = {"project": root.parent.name, "source": "scenarios"}
    assert studio.post("project-changes", args)["status"] == "available"
    approve(3)
    workflow_path = root / workflow.MANIFEST_NAME
    before = workflow_path.read_bytes(), draft.read_bytes()
    with loopback(studio.projects, None) as server:
        manifest = workflow.hash_file(workflow_path)
        grant = studio.post("chat-mcp", {"project": root.parent.name, "manifest": manifest, "enabled": True})["grant"]
        agent = make_mcp(studio.projects, root.parent.name, port=server.server_port, expected_manifest=manifest,
                         studio_grant=grant)
        valid = studio.post("project-changes", args)
        assert valid["values"][0]["draft"] == 7
        if changed == "stage2-report":
            (root / indexed["artifact"]["md"]).rename(root / "moved-index.md")
        else:
            book = load_workbook(spreadsheet)
            book.active["A1"] = 99
            book.save(spreadsheet)
        state = workflow.stage_status(root, workflow.load_workflow(root)[1], 3)
        assert state["status"] == "stale"
        current = studio.post("project-changes", args)
        assert current["status"] == "invalidSubmitted" and not current["values"]
        assert current["snapshot"] != valid["snapshot"]
        assert asyncio.run(agent.call_tool("read_project_changes", {"source": "scenarios"}))[1] == current

    digest = record["artifact"]["json_sha256"]
    exact, _, _ = saved_report(root, 3, "json", record["revision"], digest, view="submitted")
    assert [case["id"] for case in exact["cases"]] == ["saved", "single_001"]
    assert (workflow_path.read_bytes(), draft.read_bytes()) == before


@pytest.fixture
def chromium_page():
    playwright = pytest.importorskip("playwright.sync_api")
    with playwright.sync_playwright() as pw:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        executable = chrome if sys.platform == "win32" and chrome.is_file() else Path(pw.chromium.executable_path)
        if not executable.is_file():
            pytest.skip("Chromium required")
        browser = pw.chromium.launch(executable_path=executable)

        def connect(server, project):
            credential = b64encode(f"studio:{server.password}".encode()).decode()
            page = browser.new_page(viewport={"width": 1420, "height": 900},
                                    extra_http_headers={"Authorization": "Basic " + credential})
            page.add_init_script("localStorage.setItem('excel-to-act.studio.preferences', JSON.stringify({locale:'en'}));")
            reads, errors = [], []
            page.on("request", lambda request: reads.append(request.post_data_json)
                    if request.url.endswith("/api/project-changes") else None)
            page.on("pageerror", lambda error: errors.append(str(error)))
            page.goto(f"http://127.0.0.1:{server.server_port}/?project={project}")
            return page, playwright.expect, reads, errors

        yield connect
        browser.close()


def test_chromium_git_changes_are_lazy_and_locate_in_generic_project(research_changes, chromium_page):
    root = research_changes
    with loopback(root.parent, None) as server:
        page, expect, reads, errors = chromium_page(server, root.name)
        page.locator('[data-browse-mode="directory"]').click()
        expect(page.locator("[data-project-changes]")).to_be_visible()
        assert not reads
        page.locator("[data-project-changes]").click()
        panel = page.locator('[data-workspace-view="changes"]')
        expect(panel.get_by_role("heading", name="Changes")).to_be_visible()
        expect(panel).to_contain_text("Staged · HEAD → index")
        expect(panel).to_contain_text("Untracked · Working tree only")
        assert len(reads) == 1
        expect(panel).not_to_contain_text("outside.md")
        expect(panel).not_to_contain_text("ignored.md")
        expect(panel.get_by_role("button", name="new.md", exact=True)).to_have_count(0)

        panel.get_by_role("button", name="sources.md", exact=True).first.click()
        expect(panel.locator("pre")).to_contain_text("+Staged source")
        assert len(reads) == 2 and reads[-1]["state"] == "staged"
        panel.get_by_role("button", name="Search the library").click()
        expect(page.locator("#browse-step h3")).to_have_text("Search the library")
        panel.get_by_role("button", name="All files").click()
        panel.get_by_role("button", name="notes.txt", exact=True).click()
        expect(panel.locator("pre")).to_contain_text("+New notes")
        assert len(reads) == 4
        (root / "notes.txt").write_text("Updated notes\n", encoding="utf-8")
        panel.get_by_role("button", name="Refresh").click()
        expect(panel.locator("pre")).to_contain_text("+Updated notes")
        assert len(reads) == 5
        page.locator("#studio-language").click()
        expect(panel.get_by_role("heading", name="改动")).to_be_visible()
        assert len(reads) == 5
        panel.locator("[data-changes-list]").click()
        panel.get_by_role("button", name="image.bin", exact=True).click()
        expect(panel).to_contain_text("二进制文件仅显示状态和路径")
        expect(panel.locator("pre")).to_have_count(0)
        assert not errors


def test_chromium_labels_large_binary_and_text_diffs_without_excerpts(research_changes, chromium_page):
    root = research_changes
    (root / ".studio.sqlite3").unlink()

    def chunk(kind, data):
        return pack(">I", len(data)) + kind + data + pack(">I", crc32(kind + data))

    def image(value):
        pixels = (b"\0" + bytes([value]) * 800 * 3) * 800
        return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", pack(">IIBBBBB", 800, 800, 8, 2, 0, 0, 0))
                + chunk(b"IDAT", compress(pixels, level=0)) + chunk(b"IEND", b""))

    png, notes = root / "report.png", root / "long.txt"
    png.write_bytes(image(100))
    notes.write_text("Original text\n", encoding="utf-8")
    git(root, "add", "report.png", "long.txt")
    png.write_bytes(image(175))
    notes.write_text("A large text result\n" * 60_000, encoding="utf-8")
    assert png.stat().st_size > 1_000_000 and notes.stat().st_size > 1_000_000
    assert b"Binary files" in git(root, "diff", "--", "report.png")

    with loopback(root.parent, None) as server:
        page, expect, _, errors = chromium_page(server, root.name)
        page.locator('[data-browse-mode="directory"]').click()
        page.locator("[data-project-changes]").click()
        panel = page.locator('[data-workspace-view="changes"]')
        panel.get_by_role("button", name="report.png", exact=True).last.click()
        expect(panel).to_contain_text("Binary files show their path and status only.")
        expect(panel.locator("pre")).to_have_count(0)
        panel.get_by_role("button", name="All files").click()
        panel.get_by_role("button", name="report.png", exact=True).first.click()
        expect(panel).to_contain_text("Binary files show their path and status only.")
        expect(panel.locator("pre")).to_have_count(0)
        panel.get_by_role("button", name="All files").click()
        panel.get_by_role("button", name="long.txt", exact=True).last.click()
        expect(panel).to_contain_text("No excerpts are available.")
        expect(panel.locator("pre")).to_have_count(0)
        assert not errors


def test_chromium_stale_upstream_evidence_invalidates_captured_scenarios(source_bound_scenarios, chromium_page, monkeypatch):
    root, indexed, _, _, _, approve = source_bound_scenarios
    approve(3)
    studio = Studio(root.parent.parent, root.parent.name)
    monkeypatch.setattr("excel_to_act.views.studio_server.Studio", lambda *_a, **_k: studio)
    with reconciliation_server(studio.projects, root.parent.name, chat_mcp=True) as server:
        def capture_link():
            snapshot = studio.snapshot(root.parent.name)
            body = {"project": root.parent.name, "manifest": snapshot["live"]["manifest"], "enabled": True}
            grant = studio.post("chat-mcp", body)["grant"]
            prepared = studio._excel_conversation({**body, "stage": 3, "fingerprint": snapshot["fingerprint"],
                                                  "version": snapshot["live"]["version"], "useMcp": True, "mcpGrant": grant})
            result = prepared["query"]("excel_to_act/read_project_changes", {"source": "scenarios"})
            link, = prepared["link"]("excel_to_act/read_project_changes", result)
            return link["url"]

        with ThreadPoolExecutor(max_workers=1) as calls:
            link = calls.submit(capture_link).result()
        page, expect, _, errors = chromium_page(server, root.parent.name)
        page.goto(f"http://127.0.0.1:{server.server_port}{link}")
        panel = page.locator('[data-workspace-view="changes"]')
        expect(panel.get_by_role("row", name="single_001").get_by_role("cell")).to_have_text(["Volume Model!A1", "2", "7"])
        (root / indexed["artifact"]["md"]).rename(root / "moved-index.md")
        page.reload()
        expect(panel.get_by_role("alert")).to_contain_text("The captured comparison changed")
        panel.locator("[data-changes-refresh]").click()
        expect(panel).to_contain_text("The submitted version or its scenario evidence is missing, stale, or mismatched.")
        expect(panel.get_by_role("row", name="single_001")).to_have_count(0)
        assert not errors


def test_chromium_saved_scenario_changes_work_without_git(excel_changes, chromium_page):
    root, submitted, _, save = excel_changes
    draft = save(7)
    with reconciliation_server(root.parent.parent, root.parent.name) as server:
        page, expect, reads, errors = chromium_page(server, root.parent.name)
        page.locator('[data-browse-mode="directory"]').click()
        assert not reads
        page.locator("[data-project-changes]").click()
        panel = page.locator('[data-workspace-view="changes"]')
        expect(panel).to_contain_text("This project has no Git repository.")
        panel.get_by_role("button", name="Saved scenario differences").click()
        expect(panel).to_contain_text(f"R{submitted['revision']}")
        expect(panel).to_contain_text(draft)
        cells = panel.get_by_role("row", name="scenario-01").get_by_role("cell")
        expect(cells).to_have_text(["Volume draft name Model!A1", "2", "7"])
        panel.locator("[data-changes-locate]").click()
        expect(page.locator("#browse-step h3")).to_contain_text("3")
        assert len(reads) == 2
        current = save(9)
        panel.get_by_role("button", name="Refresh").click()
        expect(panel).to_contain_text(current)
        expect(cells).to_have_text(["Volume draft name Model!A1", "2", "9"])
        assert len(reads) == 3 and not errors


@pytest.mark.parametrize("source", ["git", "scenarios"])
def test_chromium_shows_captured_changes_and_detects_an_outdated_link(
        source, request, monkeypatch, chromium_page):
    if source == "git":
        project = request.getfixturevalue("research_changes")
        (project / ".studio.sqlite3").unlink()
        ref = ".studio/read_project_changes"
    else:
        root, submitted, _, save = request.getfixturevalue("excel_changes")
        draft = save(7)
        project = root.parent
        ref = "excel_to_act/read_project_changes"
    app = SimulatedApp()
    monkeypatch.setattr(Conversations, "app_server", lambda self: app)
    with reconciliation_server(project.parent, project.name, chat_mcp=True) as server:
        page, expect, _, errors = chromium_page(server, project.name)
        page.locator("#chat-options summary").click()
        page.locator("#chat-mcp").check()
        page.locator("#codex-input").fill("Show captured project changes")
        page.locator('#codex-form button[value="chat"]').click()
        thread, turn, _ = app.started.get(timeout=12)
        names = {tool["description"].split(":", 1)[0]: tool["name"] for tool in app.threads[thread]["tools"]}
        args = {"source": source}
        if source == "git":
            app.event(thread, turn, "item/tool/call", rpc_id=1, callId="1", tool=names[ref], arguments=args)
            assert app.tool_replies.get(timeout=12)["result"]["success"]
            args = {**args, "path": "notes.txt", "state": "unstaged"}
        app.event(thread, turn, "item/tool/call", rpc_id=2, callId="2", tool=names[ref], arguments=args)
        assert app.tool_replies.get(timeout=12)["result"]["success"]
        answer = {"answer": "Captured evidence", "presentation": "analysis", "analysis": []}
        if source == "scenarios":
            answer.update(action="answer", instruction="", inputs=[], outputs=[])
        app.finish_json(thread, turn, answer)
        expect(page.locator('[data-conversation-state="completed"]')).to_be_visible(timeout=12_000)
        page.locator("[data-conversation-analysis]").click()
        panels = page.locator('[data-analysis-component="changes"]')
        evidence = panels.last
        if source == "git":
            expect(panels.first.get_by_role("cell", name="sources.md").first).to_be_visible()
            expect(evidence.get_by_text("+New notes", exact=False).first).to_be_visible()
            expect(evidence).to_contain_text(git(project, "rev-parse", "HEAD").decode().strip())
            link = evidence.get_by_role("link", name="notes.txt")
            (project / "notes.txt").write_text("Updated notes\n", encoding="utf-8")
            current = "+Updated notes"
        else:
            expect(evidence).to_contain_text(f"R{submitted['revision']}")
            expect(evidence).to_contain_text(draft)
            expect(evidence.get_by_role("cell", name="7", exact=True)).to_be_visible()
            link = evidence.get_by_role("link", name="Step 3")
            current = save(9)
        link.click()
        panel = page.locator('[data-workspace-view="changes"]')
        expect(panel.get_by_role("alert")).to_contain_text("The captured comparison changed")
        expect(panel).not_to_contain_text(current)
        panel.locator("[data-changes-refresh]").click()
        expect(panel).to_contain_text(current)
        assert not errors
