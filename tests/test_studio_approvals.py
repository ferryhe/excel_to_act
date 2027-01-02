"""Exercise the live workflow as a user, without touching real approval records."""

from pathlib import Path
import sys
from threading import Event, Thread

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_to_act.steps import calculation_batch, conversion_workflow as workflow
from excel_to_act.views import studio_actions, studio_codex, studio_live, studio_matrix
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
        if mode == "chat":
            assert stage == 0 and keys == [] and data["conversation"] and not data["includeMatrix"]
            return {"answer": "Synthetic calculation answer", "suggestions": [], "decision": "uncertain"}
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
            page.locator("#steps button").nth(3).click()
            assert "请先完成第 1 步的审批。" in page.inner_text(".guide-next")
            page.click('.guide-next [data-action="stage"][data-value="0"]')
            approve()
            assert "审批已记录" in page.inner_text(".heading")
            assert "未复核审批" not in page.inner_text("#main")
            assert "当前证据未核验" not in page.inner_text("#main")
            page.locator("#steps button").nth(3).click()
            assert "请先完成第 2 步的审批。" in page.inner_text(".guide-next")
            page.click('.guide-next [data-action="stage"][data-value="1"]')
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
            assert "2 / 8" in page.inner_text("#workflow-progress")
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
            page.locator("#steps button").nth(3).click()
            assert page.inner_text("#main h1") == "4 · 计算分类与优化建议"
            assert "等待上游完成" in page.inner_text(".guide-next")
            assert page.locator(".path-list li").count() == 8
            assert "分析与设计" in page.inner_text(".path-list [aria-current=step]")
            assert "等待第 3 步" in page.inner_text("#main .heading")
            page.click("#workflow-progress button")
            assert page.locator(".workflow-path").is_visible()
            assert page.inner_text("#main h1").startswith("3 ·")
            page.locator("#steps button").nth(3).click()
            assert not page.locator('[data-value="calculation-plan"]').count()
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
            assert page.inner_text("#saved") == ""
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
            assert "3 / 8" in page.inner_text("#workflow-progress")
            assert "前往第 4 步" in page.inner_text(".guide-next")
            page.click('.guide-next [data-action="stage"]')
            assert page.inner_text("#main h1") == "4 · 计算分类与优化建议"
            assert not page.locator('[data-action="stage-review"], [data-action="human-approve"]').count()
            assert not page.locator("#classification-browser").count()
            approved_stages = workflow.load_workflow(root)[1]["stages"]
            submit('.guide-next [data-value="calculation-plan"]')
            assert workflow.load_workflow(root)[1]["stages"] == approved_stages
            assert "4 / 8" in page.inner_text("#workflow-progress")
            assert "已完成" in page.inner_text(".heading .tag.good")
            assert "分类汇总" in page.inner_text("#stage-report")
            assert "结构识别率 100% → 100%" in page.inner_text("#stage-report")
            assert "已观察且无已知风险" in page.inner_text("#stage-report")
            assert "维度分类率" in page.inner_text("#stage-report")
            assert "已触发对象的静态分类" in page.inner_text("#stage-report")
            assert "已测路径维度分类率" in page.inner_text("#stage-report")
            assert "仅覆盖已测路径。复用需要另行核验" in page.inner_text("#stage-report")
            assert "复用候选" in page.inner_text("#stage-report")
            assert "递推保留计算顺序" in page.inner_text("#stage-report")
            assert "个公式族" in page.inner_text("#stage-report")
            assert "个公式模板" in page.inner_text("#stage-report")
            assert not page.locator('[data-value="calculation-batch"]').count()
            classifications = page.locator("#classification-browser")
            assert classifications.get_by_role("heading", name="本体计算对象").is_visible()
            methods = classifications.locator("#classification-method")
            axes = classifications.locator("#classification-axis")
            methods.select_option(index=1)
            axes.select_option(index=1)
            selected = classifications.get_by_label("计算对象", exact=True)
            assert selected.locator("option").count() > 0
            if selected.locator("option").count() > 1:
                selected.select_option(index=1)
            details = classifications.locator("#classification-object-detail")
            assert "分类依据" in details.inner_text()
            assert "沿用第 3 步的计算方法。" in details.inner_text()
            assert methods.locator("option:checked").inner_text() in details.inner_text()
            assert axes.locator("option:checked").inner_text() in details.inner_text()
            classifications.get_by_label("只看待复核").check()
            if selected.is_enabled():
                assert "待复核" in details.inner_text()
            else:
                assert classifications.get_by_role("status").inner_text() == "0 个匹配"
            classifications.get_by_label("只看待复核").uncheck()
            details.get_by_role("button", name="在本体图谱中查看").click()
            assert "含第 4 步计算分类的本体" in page.inner_text("#main .heading")
            assert "计算分类与优化建议" in page.inner_text("#detail")
            assert "分类依据" in page.inner_text("#detail")
            page.locator("#steps button").nth(3).click()
            page.get_by_text("维度分布和潜在复用范围", exact=True).click()
            assert page.get_by_role("cell", name="投影时间", exact=True).is_visible()
            page.click("#calculation-details summary")
            pw.expect(page.locator("#calculation-details")).to_contain_text("Design SHA-256")
            assert not page.locator('#artifact-select option[value="approvals"], [data-action="human-approve"]').count()
            page.click("#studio-language")
            assert page.inner_text("#main h1") == "4 · Calculation classification and optimization opportunities"
            assert "Structure recognition rate 100% → 100%" in page.inner_text("#stage-report")
            assert "Retained the Step 3 method." in page.inner_text("#classification-object-detail")
            assert "Dimension classification rate" in page.inner_text("#stage-report")
            assert "Static classification of observed objects" in page.inner_text("#stage-report")
            assert "Dimension classification rate on tested paths" in page.inner_text("#stage-report")
            assert "were observed and have no known risks" in page.inner_text("#stage-report")
            assert "Go to Stage 5" in page.inner_text(".guide-next")
            page.click("#studio-language")
            assert page.locator("#codex-configure").is_hidden() and page.locator("#codex-diagnose").is_hidden()
            page.fill("#codex-input", "这次识别覆盖了哪些计算？")
            page.click("#chat-options summary")
            page.click("#conversation-cli")
            pw.expect(page.locator("#codex-messages")).to_contain_text("Synthetic calculation answer")
            assert not page.locator('[data-action="chat-apply"]').count()
            page.click('#steps [data-value="0"]')
            page.fill("#codex-input", "展示第 4 步报告")
            page.click('#codex-form button[value="chat"]')
            assert page.inner_text("#main h1") == "4 · 计算分类与优化建议"
            assert "已展示 · 计算分类与优化建议" in page.inner_text("#codex-messages")
            page.fill("#codex-input", "下一步")
            page.click('#codex-form button[value="chat"]')
            page.click('.guide-next [data-action="stage"]')
            assert page.inner_text("#main h1") == "5 · 生成模型"
            assert "审批编号" not in page.inner_text("#main .heading")
            from excel_to_act import formualizer_engine as native

            with monkeypatch.context() as patch:
                def absent():
                    raise native.PinUnavailable("Formualizer test wheel is absent")

                patch.setattr(native, "probe", absent)
                before_preview = (root / workflow.MANIFEST_NAME).read_bytes()
                page.click(".stage-extras > summary")
                page.get_by_role("button", name="Formualizer 数值试算").click()
                page.click("#action-form .primary")
                pw.expect(page.locator("#dialog")).to_contain_text("已回退到 Python")
                pw.expect(page.locator("#dialog")).to_contain_text("Formualizer test wheel is absent")
                page.get_by_text("查看目标值", exact=True).click()
                pw.expect(page.locator("#dialog pre")).to_contain_text('"python": 20')
                page.locator('#dialog [data-action="close"]').click()
                assert (root / workflow.MANIFEST_NAME).read_bytes() == before_preview
                assert not (root / "stage4" / "discovery").exists()
            run("step4-generate")
            assert "报告沿用审批编号 4，对应工作台第 5 步。" in page.inner_text("#main .heading")
            assert "个生成的公式实现" in page.inner_text("#code-statistics")
            page.click("#studio-language")
            assert "The report uses approval stage 4, which corresponds to Studio Step 5." in page.inner_text("#main .heading")
            assert "Formula and pricing files" in page.inner_text("#code-statistics")
            page.click("#studio-language")
            studio_url = f"http://127.0.0.1:{server.server_port}/?project=demo"
            page.goto(f"{studio_url}&stage=3&view=excel")
            page.locator("#excel-inspector").wait_for()
            page.locator("#steps button").nth(3).click()
            assert page.url.endswith("&stage=0")
            page.reload()
            assert page.inner_text("#main h1") == "4 · 计算分类与优化建议"
            page.goto(f"{studio_url}&stage=4")
            assert page.inner_text("#main h1") == "5 · 生成模型"
            assert reviews == [1, 2, "boundary", 3]
            assert not errors
            assert workflow.workflow_status(root)["next_permitted_stage"] == 4
            approve()
            page.locator("#steps button").nth(4).click()
            assert not page.locator('[data-value="calculation-batch"]').count()  # Single saved case.
            page.get_by_role("button", name="执行方式建议").click()
            page.locator("#execution-advice-form button.primary").click()
            page.locator("#execution-advice-result").get_by_text(
                "当前证据不足以确认可执行方案。"
            ).wait_for()
            assert not page.get_by_role("button", name="查看试算并确认").count()
            page.click('#execution-advice-form [data-action="close"]')
            reviewed = workflow.load_workflow(root)[1]
            diagnostic = root / "stage5" / "branch-gaps.json"
            diagnostic.parent.mkdir(exist_ok=True)
            diagnostic.write_bytes(workflow.json_bytes({
                "schema_version": "step5.branch_gaps.v1",
                "stage4_artifact_sha256": workflow.current_revision(reviewed, 4)["artifact"]["json_sha256"],
                "source_sha256": reviewed["source"]["workbook_sha256"],
                "cases": 1, "outputs": 1, "formulas": 2, "differences": 0, "covered": 2, "outcomes": 4,
                "exceptions": 0, "gaps": [{"arm": "cost:1:if/false", "cell": "Model!B1"},
                                           {"arm": "fee:1:ifna/fallback", "cell": "Model!C1"}],
            }))
            page.goto(f"{studio_url}&stage=5")
            assert page.locator("#gap-report tbody tr").count() == 2
            page.check("#gap-errors")
            assert page.locator("#gap-report tbody tr").count() == 1
            assert "Model!C1" in page.inner_text("#gap-report tbody")
            page.fill("#gap-search", "Model!B1")
            assert not page.locator("#gap-report tbody tr").count()
            assert not page.locator("[data-action=human-approve]").count()
            assert workflow.load_workflow(root)[1] == reviewed
            page.goto(f"{studio_url}&stage=4")
            build_snapshot = studio_live._snapshot
            batch_summary = {}

            def eligible_snapshot(*args, **kwargs):
                data = build_snapshot(*args, **kwargs)
                data["stages"][3]["batchModel"] = True
                return data

            guarded_action = {"id": "recommendation", "plan": "fixture", "request": {"workers": 2}}
            phase = {"effective": {"effective_bytes": 1073741824, "basis": ["user"]}}
            guard = {
                "scope": "trial_tree_private_commit",
                "ceiling_bytes": 1000000000,
                "coordinator_bytes_at_finish": 30000000,
            }
            receipt = {
                "schema_version": "step5.batch_trial_execution.v1",
                "actual_strategy": "python.cpu.full",
                "actual_workers": 2,
                "requested_memory_bytes": 1073741824,
                "revalidated_resource": {"serial": phase, "batch": phase},
                "actual_resource": {"serial": guard, "batch": guard, "tree_peak_bytes": None},
            }

            def simulated_trial(trial_root, workers, _log, *, recommendation=None):
                # The workflow fixture only has one case. Exercise the browser with a synthetic trial result.
                assert trial_root == root and workers == 2
                batch_summary.update(cases=2, workers=2, workersUsed=2, seconds=.125, matched=2, outputs=2,
                                     mismatchCount=0, formulaReuses=1, requestReuses=0,
                                     formulaReusesByAxes={"fixed": 1})
                result = {"status": "pass", "calculationBatch": dict(batch_summary)}
                if recommendation is not None:
                    assert recommendation == guarded_action
                    batch_summary["execution"] = result["execution"] = receipt
                return result

            monkeypatch.setattr(studio_live, "_snapshot", eligible_snapshot)
            monkeypatch.setattr(calculation_batch, "run_batch_trial", simulated_trial)
            monkeypatch.setattr(calculation_batch, "saved_trial", lambda *_: batch_summary or None)
            page.reload()
            batch = page.locator("#calculation-batch")
            batch.get_by_role("button", name="运行 CPU 批量试算").click()
            assert page.locator("#action-form select[name=workers] option").all_text_contents() == ["1", "2", "3", "4"]
            page.select_option("#action-form select[name=workers]", "2")
            submit("#action-form .primary")
            assert "选择 2 个" in batch.inner_text()
            assert "个情景与串行结果一致" in batch.inner_text()
            assert "公式结果复用 1 次" in batch.inner_text()
            assert not batch.locator(".batch-execution").count()
            assert workflow.load_workflow(root)[1] == reviewed

            from excel_to_act.steps import calculation_execution

            def guarded_advice(query_root, request):
                assert (
                    query_root == root and request["purpose"] == "trial" and request["workers"] == 2
                )
                assert request["memory_bytes"] == 1073741824
                return {
                    "status": "suggested",
                    "reason": "Bound fixture",
                    "reason_zh": "已绑定样例",
                    "evidence_time": None,
                    "action": guarded_action,
                }

            monkeypatch.setattr(calculation_execution, "recommend_execution", guarded_advice)
            batch.get_by_role("button", name="执行方式建议").click()
            page.check('#execution-advice-form [name="trial"]')
            page.select_option('#execution-advice-form [name="workers"]', "2")
            page.fill('#execution-advice-form [name="memory"]', "1024")
            page.locator("#execution-advice-form button.primary").click()
            page.get_by_role("button", name="查看试算并确认").click()
            submit("#action-form .primary")
            details = batch.locator(".batch-execution")
            details.locator("summary").click()
            assert "python.cpu.full" in details.inner_text()
            assert "1,024 MiB" in details.inner_text() and "用户上限" in details.inner_text()
            assert "试算进程树私有提交量" in details.inner_text()
            assert "未测量" in details.inner_text()
            assert workflow.load_workflow(root)[1] == reviewed
            page.reload()
            page.click("#studio-language")
            assert "matched serial results" in batch.inner_text()
            details.locator("summary").click()
            assert (
                "Actual workers 2" in details.inner_text()
                and "Not measured" in details.inner_text()
            )
            assert "requested 2" in batch.inner_text()
            page.click('#steps [data-value="0"]')
            page.fill("#codex-input", "Show the engineering batch trial")
            page.click('#codex-form button[value="chat"]')
            assert batch.is_visible()
            assert page.inner_text("#main h1") == "5 · Generate model"
            assert "Showing · Generate model" in page.inner_text("#codex-messages")
            page.locator("#steps button").nth(3).click()
            assert not batch.count()
            assert not errors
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
