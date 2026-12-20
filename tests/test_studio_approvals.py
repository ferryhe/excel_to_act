"""Exercise the live workflow as a user, without touching real approval records."""

from pathlib import Path
import sys
from threading import Event, Thread

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_to_act.steps import conversion_workflow as workflow
from excel_to_act.views import studio_actions, studio_codex, studio_matrix
from excel_to_act.views.studio_live import Studio
from excel_to_act.views.studio_server import make_server


def _project(folder):
    workbook = Workbook()
    workbook.active.title = "Model"
    workbook.active["A1"] = 10
    workbook.active["B1"] = "=A1*2"
    workbook.defined_names.add(DefinedName("Result", attr_text="'Model'!$B$1"))
    source = folder / "model.xlsx"
    workbook.save(source)
    workbook.close()
    root = Path(studio_actions.create_project(source, folder / "demo", lambda _: None)["workflow"])
    _, manifest = workflow.load_workflow(root)
    manifest["mode"] = "synthetic_fixture"
    workflow._write_manifest(root, manifest)
    return root


def test_approval_lifecycle_in_browser(tmp_path, monkeypatch):
    pw = pytest.importorskip("playwright.sync_api")
    root = _project(tmp_path)
    reviews = []

    def codex(data, mode, message, keys, history, stage, log):
        assert mode == "stage-review" and history == [] and data["mode"] == "synthetic_fixture"
        reviews.append(stage)
        return {"answer": "Synthetic independent review", "suggestions": [], "decision": "approve"}

    monkeypatch.setattr(studio_codex, "run_codex", codex)
    with make_server(tmp_path, "demo") as server, pw.sync_playwright() as engine:
        chrome = Path("C:/Program Files/Google/Chrome/Application/chrome.exe")
        binary = chrome if sys.platform == "win32" and chrome.exists() else Path(engine.chromium.executable_path)
        if not binary.is_file():
            pytest.skip("Chrome or Chromium required")
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            browser = engine.chromium.launch(executable_path=binary)
            page = browser.new_page(
                http_credentials={"username": "studio", "password": server.password}, viewport={"width": 1440, "height": 900})
            page.set_default_timeout(12000)
            page.on("dialog", lambda dialog: dialog.accept())
            errors = []
            page.on("pageerror", lambda error: errors.append(str(error)))
            page.goto(f"http://127.0.0.1:{server.server_port}/")

            def stage(n):
                page.click(f'#steps [data-value="{n-1}"]')

            def run(action, outputs=None):
                if not page.is_visible(f'[data-value="{action}"]'):
                    page.click(".stage-extras > summary")
                page.click(f'[data-value="{action}"]')
                if outputs:
                    page.fill("#action-form textarea", outputs)
                check = page.locator("#action-form input[type=checkbox]")
                if check.count():
                    check.check()
                submit("#action-form .primary")

            def submit(selector):
                with page.expect_navigation(wait_until="domcontentloaded"):
                    page.click(selector)

            def decide(action, text):
                if not page.is_visible(f'[data-action="human-{action}"]'):
                    page.click(".stage-extras > summary")
                page.click(f'[data-action="human-{action}"]')
                page.fill("#decision-form [name=reason]", text)
                page.check("#decision-form input[type=checkbox]")
                submit("#decision-form .primary")

            def approve():
                assert not page.locator("[data-action=human-approve]").count()
                submit("[data-action=stage-review]")
                assert not page.locator("[data-action=stage-review]").count()
                page.click("#chat-options > summary")
                page.select_option("#artifact-select", "approvals")
                assert "Synthetic independent review" in page.inner_text(".approvals")
                if reviews[-1] in ("boundary", 3):
                    expected = "确认输入边界" if reviews[-1] == "boundary" else "批准设计报告"
                    assert expected in page.inner_text(".guide-next")
                    assert not page.locator('#steps [data-value="2"] b.done').count()
                decide("approve", "Reviewed synthetic evidence")
                assert not page.locator("[data-action=human-approve]").count()

            stage(2)
            assert not page.locator('[data-value="step2-index"]').count()
            stage(1)
            approve()
            assert "审批已记录" in page.inner_text(".heading")
            assert "未复核审批" not in page.inner_text("#main")
            assert "当前证据未核验" not in page.inner_text("#main")
            stage(2)
            run("step2-index")
            decide("reject", "Please regenerate the source index")
            page.click("#chat-options > summary")
            page.select_option("#artifact-select", "approvals")
            assert "Please regenerate the source index" in page.inner_text(".approvals")
            assert not page.locator("[data-action=stage-review]").count()
            run("step2-index")
            approve()
            stage(3)
            assert page.locator('[data-value="step3-input"]').count() == 1
            run("step3-prepare")
            assert page.locator('[data-value="step3-input"]').count() == 1
            run("step3-input", "Result")
            assert "定义模型边界" in page.inner_text(".design-progress [aria-current=step]")
            assert page.locator(".design-progress li").count() == 3
            approve()
            step3 = page.locator('#steps [data-value="2"]')
            assert "进行中" in step3.inner_text()
            assert not step3.locator("b.done").count()
            assert not page.locator(".heading .tag.good").count()
            assert "2 / 7" in page.inner_text("#workflow-progress")
            assert "建立本体" in page.inner_text(".design-progress [aria-current=step]")
            assert page.locator(".design-progress .done").count() == 1
            assert "建立本体" in page.inner_text(".guide-next")
            with monkeypatch.context() as patch:
                patch.setattr(studio_matrix, "snapshot", lambda *_: {
                    "revision": "other", "outputs": ["Other"], "inputs": [], "cases": []})
                page.reload()
                assert page.is_visible('.guide-next [data-value="step3-semantics"]')
                assert "Result" in page.inner_text(".focus-scope")
                assert "Other" not in page.inner_text(".focus-scope")
                assert not page.is_visible("[data-action=chat-review]")
                page.click(".scope-difference summary")
                assert page.is_visible(".scope-difference [data-action=chat-review]")
            page.reload()
            assert page.is_visible('.guide-next [data-value="step3-semantics"]')
            page.click("#studio-language")
            assert "In progress" in step3.inner_text()
            assert "Build ontology" in page.inner_text(".guide-next")
            page.click("#studio-language")
            stage(4)
            assert not page.locator('[data-value="step4-generate"]').count()
            assert "单独提交并批准" in page.inner_text(".guide-next")
            page.click('.guide-next [data-action="stage"][data-value="2"]')
            finish_trace = Event()

            def interrupted_mapping(root, manifest, log):
                log({"phase": "trace", "total": 32, "completed": 26, "caseId": "single_026"})
                assert finish_trace.wait(15)
                log({"phase": "mapping", "total": 32, "completed": 0, "caseId": "saved"})
                raise ValueError("定义名称需要唯一的逻辑对象 · Result · Model!B1 · 匹配到 0 个对象")

            with monkeypatch.context() as patch:
                patch.setattr(studio_actions, "_prepare_semantics", interrupted_mapping)
                page.click('.guide-next [data-value="step3-semantics"]')
                page.click("#action-form .primary")
                page.wait_for_selector("#progress-steps .progress-active")
                assert "26/32" in page.inner_text(".progress-active")
                assert "Excel 实算" in page.inner_text("#progress-steps")
                assert page.locator(".progress-done").count() == 3
                page.click("#studio-language")
                assert "Trace formula dependencies" in page.inner_text(".progress-active")
                page.click("#studio-language")
                finish_trace.set()
                page.wait_for_selector("#progress-steps .progress-error")
                assert "saved" in page.inner_text(".progress-error")
                assert "Model!B1" in page.inner_text("#job-failure")
                page.reload()
                assert "Model!B1" in page.inner_text("#job-failure")
                assert page.locator(".progress-done").count() == 4
                assert "生成设计草稿" in page.inner_text(".progress-pending")
                page.click('#codex-job-actions [data-action="mapping-cell"]')
                page.locator("#excel-inspector").filter(has_text="Model!B1").wait_for()
                page.click('[data-action="excel-back"]')
            run("step3-semantics")
            assert page.is_visible(".flow-map")
            assert not page.locator(".progress-error").count()
            assert not step3.locator("b.done").count()
            assert not page.locator("#main .report-actions, #main [data-action=run-action]").count()
            assert page.is_visible("#codex .guide-next") and page.is_visible("aside .design-progress")
            assert "审阅模型设计" in page.inner_text(".design-progress [aria-current=step]")
            assert page.locator(".design-progress .done").count() == 2
            assert "本体草稿已生成" in page.inner_text(".guide-next")
            assert not page.locator("[data-action=chat-candidates]").count()
            assert not page.locator('.guide-next [data-action="codex-review"], .guide-next [data-value="graph"]').count()
            assert not page.locator('#tools [data-value="review"]').count()
            page.click("#chat-options > summary")
            page.click('#tools [data-value="graph"]')
            page.click("#chat-options > summary")
            page.click('#chat-screen [data-action="codex-review"]')
            assert "本体完善（可选）" in page.inner_text(".heading h1")
            assert "不影响提交和审批" in page.inner_text(".heading")
            assert page.locator('#tools [data-value="graph"].active').count() == 1
            page.click('#codex-messages [data-value="graph"]')
            assert "本体草稿" in page.inner_text(".heading")
            assert "Result" in page.inner_text("#center")
            page.click("#codex [data-action=edit]")
            assert page.input_value("#edit [name=label]") == "Result"
            page.fill("[name=definition]", "Review before submission")
            page.click("#edit .primary")
            page.locator("#saved").filter(has_text="版本 1").wait_for()
            page.click('#steps [data-value="2"]')
            page.reload()
            assert page.locator(".design-progress .done").count() == 2
            page.click('.guide-next [data-value="step3-preview"]')
            page.wait_for_selector("#main #projected-message[data-preview]")
            assert not page.is_visible("#dialog")
            page.click('#codex .guide-next [data-value="step3-submit"]')
            page.check("#action-form input[type=checkbox]")
            submit("#action-form .primary")
            assert not step3.locator("b.done").count()
            submitted = workflow.current_revision(workflow.load_workflow(root)[1], 3)
            report = workflow.read_json(root / submitted["artifact"]["json"])
            assert "Review before submission" in str(report["design"])
            assert report["ontology"]["outputs"]
            decide("reject", "Review the design description")
            assert not step3.locator("b.done").count()
            assert not page.locator('[data-value="step3-semantics"]').count()
            assert page.locator('.guide-next [data-value="step3-submit"]').count() == 1
            with monkeypatch.context() as patch:
                matrix = {"revision": "fixture", "submitted": 1, "outputs": ["Result"], "inputs": [], "cases": []}
                patch.setattr(studio_matrix, "snapshot", lambda *_: dict(matrix))
                page.reload()
                page.click("#chat-options > summary")
                page.click("[data-action=edit-matrix]")
                assert "Result" in page.inner_text("#define-outputs")
                assert not page.locator(".output-warning").count()  # Design R2 uses boundary R1.
                matrix["submitted"] = 3
                page.reload()
                page.click(".scope-difference summary")
                warning = page.inner_text(".output-warning")
                assert "设计报告 R2" in warning and "输入边界 R1" in warning and "矩阵 R3" in warning
                matrix["outputs"] = ["Other", "Model!B1"]
                page.reload()
                page.click(".scope-difference summary")
                assert "Other" in page.inner_text(".output-warning")
                page.click("#chat-options > summary")
                page.click("[data-action=edit-matrix]")
                page.click("#define-outputs")
                assert page.locator("#fields-outputs .output-field b").all_text_contents() == ["Result"]
                page.click("#fields-outputs [data-matrix=generate]")
                assert page.input_value("#matrix-form textarea") == "Result"
                page.click("#matrix-form [data-action=close]")
                page.check("#baseline-only")
                page.click("#submit-baseline")
                assert page.input_value("#action-form textarea") == "Result"
                page.fill("#action-form textarea", "Model!B1")
                assert "Model!B1" in page.inner_text("#action-form [role=status]")
                assert "R3" in page.inner_text("#action-form [role=status]")
                page.click("#action-form [data-action=close]")
                page.uncheck("#baseline-only")
                page.click("#editor-done")
                page.click('.guide-next [data-value="step3-submit"]')
                assert "输入边界 R1" in page.inner_text("#action-form .output-warning")
                page.click("#action-form [data-action=close]")
                matrix.pop("submitted")
                page.reload()
                page.click(".scope-difference summary")
                assert "矩阵草稿" in page.inner_text(".output-warning")
                page.click("#studio-language")
                page.click(".scope-difference summary")
                assert "Matrix draft" in page.inner_text(".output-warning")
                page.click("#studio-language")
            page.reload()
            run("step3-submit")
            approve()
            assert step3.locator("b.done").count() == 1
            assert page.locator(".design-progress .done").count() == 3
            assert not page.locator(".design-progress [aria-current]").count()
            assert "3 / 7" in page.inner_text("#workflow-progress")
            page.click('.guide-next [data-action="stage"][data-value="3"]')
            run("step4-generate")
            assert reviews == [1, 2, "boundary", 3]
            assert not errors
            assert workflow.workflow_status(root)["next_permitted_stage"] == 4
            browser.close()
        finally:
            server.shutdown()
            worker.join()


def test_status_check_cooperatively_pauses_and_rechecks_files(tmp_path, monkeypatch):
    root = _project(tmp_path)
    live = Studio(tmp_path, "demo")
    data = live.page()
    checks = []
    original = workflow._file_digest
    workbook = Path(data["source"]["workbook_path"])

    def count(path):
        if path == workbook:
            checks.append(path)
        return original(path)

    monkeypatch.setattr(workflow, "_file_digest", count)
    with workflow.verification_session(lambda _: None):
        first = workflow.hash_file(workbook)
        assert workflow.hash_file(workbook) == first
        assert len(checks) == 1
        workbook.write_bytes(b"replacement")
        assert workflow.hash_file(workbook) != first
    assert len(checks) == 2
    assert root.exists()
    from time import monotonic, sleep
    from excel_to_act.views.studio_live import Job
    job = Job()
    assert job.control(True)["status"] == "pausing"
    thread = Thread(target=job.log, args=("next case",), daemon=True)
    thread.start()
    deadline = monotonic() + 2
    while job.state["status"] != "paused" and monotonic() < deadline:
        sleep(.01)
    assert job.state["status"] == "paused" and thread.is_alive()
    assert job.control(False)["status"] == "running"
    thread.join(2)
    assert not thread.is_alive()
