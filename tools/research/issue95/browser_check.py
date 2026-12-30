"""Check an offline-built Pages site in desktop and mobile Chromium."""

import json
import os
import re
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
from unittest.mock import patch
from urllib.parse import urlsplit

from tools.research.issue95 import build

NEW_ARCHIVE = "2027-01-01.1"


class StaticHandler(SimpleHTTPRequestHandler):
    def end_headers(self):
        self.send_header("Cache-Control", "public, max-age=300")
        super().end_headers()

    def log_message(self, *_args):
        pass


def transfer(page):
    return page.evaluate("""() => {
        const records = [...performance.getEntriesByType('navigation'),
                         ...performance.getEntriesByType('resource')];
        return {
            total: records.length,
            network: records.filter(entry => entry.transferSize > 0).length,
            bytes: records.reduce((size, entry) => size + entry.transferSize, 0),
            milliseconds: Math.round(records[0].duration)
        };
    }""")


def check_page(context, origin, layout, temp, screenshots):
    from playwright.sync_api import expect

    page = context.new_page()
    exceptions = []
    page.on("pageerror", lambda error: exceptions.append(str(error)))
    foreign = []
    page.on("request", lambda request: foreign.append(request.url)
            if urlsplit(request.url).netloc != urlsplit(origin).netloc else None)
    page.goto(origin + "excel_to_act/", wait_until="networkidle")
    expect(page.get_by_role("heading", name="Excel 转换与计算排行榜")).to_be_visible()
    expect(page.get_by_role("table")).to_have_count(1)
    expect(page.locator("#language")).to_have_count(1)
    board = page.locator("#scores tbody tr")
    expect(board).to_have_count(12)
    assert [name.splitlines()[0] for name in board.locator("th").all_inner_texts()] == [
        "excel_to_act · Python", "Formualizer", "Pycel", "formulas", "Excel Grapher", "Modelwright",
        "Codcel CLI", "xl_translator", "excel_to_act · Rust", "Abacus AFC", "excel_to_code", "excel2py",
    ]
    expect(board.locator("td:nth-child(3)")).to_have_text([
        "71.30", "64.77", "54.77", "51.92", "46.73", "40.01", "38.47", "36.46", "21.74", "12.67", "7.92", "0.00",
    ])
    expect(board.first).to_contain_text("18 / 23")
    expect(board.locator("td:nth-child(12) small")).to_have_text([
        "Python · 2 步", "Python / Rust · 3 步", "Python · 2 步", "Python · 4 步", "Python · 3 步",
        "Python · 6 步", "Rust · 3 步", "Python · 5 步", "Rust · 4 步", "Java · 4 步", "Ruby · 3 步", "Python · AttributeError",
    ])
    expect(board.locator("td:nth-child(7) small")).to_have_text([
        "18 / 23", "自建适配 · 16 / 23", "13 / 23", "14 / 23", "12 / 23", "10 / 23",
        "9 / 23", "9 / 23", "固定输入 · 5 / 23", "3 / 23", "2 / 23", "启动失败 · 0 / 23",
    ])
    expect(page.locator('#scores button[value="time"]')).to_have_text("复算耗时")
    for i, reason in [(1, "NoFormulas"), (3, "timeout"), (9, "NullPointerException"), (11, "ExcelToPy.inputs")]:
        board.nth(i).locator("td:nth-child(7) button").click()
        expect(page.locator("#failure-title")).to_contain_text("独立运行未通过")
        expect(page.locator("#failed-files")).to_contain_text(reason)
        page.keyboard.press("Escape")
    expect(page.locator("#basis")).to_contain_text("不读取原 Excel 文件")
    expect(page.locator("#calls")).to_contain_text("通过 Python 接口调用 Rust 内核")
    expect(page.locator("#scope")).to_contain_text("23 份合成工作簿等权")
    board.first.locator("td:last-child button").click()
    expect(page.locator("#failed-files")).to_contain_text("features.xlsx · 23 / 23 · 缺 2 个参考值")
    page.keyboard.press("Escape")
    expect(board.last).to_contain_text("启动失败")
    board.last.locator("td:last-child button").click()
    expect(page.locator("#failed-files li")).to_have_count(23)
    expect(page.locator("#failed-files")).to_contain_text("AttributeError")
    page.get_by_role("button", name="关闭").click()
    board.nth(3).locator("td:last-child button").click()
    expect(page.locator("#failed-files")).to_contain_text("shared_formula_loading.xlsx")
    page.keyboard.press("Escape")
    expect(page.locator("#scope")).to_contain_text("未调用 AI")
    expect(page.locator("#basis")).to_contain_text("单份中位数")
    assert page.locator("body").evaluate("(body) => body.scrollWidth === innerWidth")
    initial = transfer(page)
    page.locator('#views button[value="batch"]').click()
    expect(board).to_have_count(14)
    expect(board.filter(has_text="lifelib · modelx")).to_contain_text("75 万项全对")
    for language in ("Rust", "Python"):
        row = board.filter(has_text=f"excel_to_act · {language}")
        expect(row).to_contain_text("独立转换")
        expect(row).to_contain_text("75 万项全对")
        expect(row).to_contain_text("MiB")
    expect(board.filter(has_text="MiB")).to_have_count(7)
    expect(board.filter(has_text="原生 · Windows")).to_have_count(2)
    expect(board.filter(has_text="12 进程")).to_have_count(6)
    expect(board.filter(has_text="formulas")).to_contain_text("超时前峰值")
    expect(board.filter(has_text="Excel Grapher")).to_contain_text("MOD")
    expect(page.locator("#batch-note")).to_be_visible()
    page.get_by_role("button", name="English").click()
    expect(board.filter(has_text="Microsoft Excel")).to_contain_text("750,000 matched")
    expect(board.filter(has_text="excel_to_act · Python")).to_contain_text("Standalone")
    page.locator('#speed-head button[value="batchRam"]').click()
    ram = [float(text.split()[0]) for text in board.locator('td:nth-child(5)').all_inner_texts()[:7]]
    assert ram == sorted(ram) and ram[0] > 0
    page.locator('#speed-head button[value="batch"]').click()
    page.locator('#speed-head button[value="batch"]').click()
    expect(board.first.locator("td").first).to_have_text("7")
    expect(board.last.locator("td").first).to_have_text("—")
    page.locator('#views button[value="score"]').click()
    expect(board).to_have_count(12)
    page.get_by_role("button", name="中文").click()
    page.locator('#scores button[value="pass"]').click()
    expect(board.locator("td:first-child")).to_have_text(["1", "1", "3", "4", "5", "6", "7", "7", "9", "10", "11", "12"])
    page.locator('#scores button[value="accuracy"]').click()
    expect(board.first).to_contain_text("91.94%")
    page.get_by_role("button", name="English").click()
    expect(board.first).to_contain_text("excel_to_act")
    expect(board.first).to_contain_text("2 steps")
    for key, winner in [("conversion", "excel_to_code"), ("ram", "excel_to_act · Rust")]:
        page.locator(f'#scores button[value="{key}"]').click()
        expect(board.first).to_contain_text(winner)
        expect(board.last.locator("td").first).to_have_text("—")
    page.locator('#scores button[value="time"]').click()
    expect(board.first).to_contain_text("0.16 µs")
    expect(board.last.locator("td").first).to_have_text("—")
    page.locator('#scores button[value="time"]').click()
    expect(board.first).to_contain_text("1.05 ms")
    expect(board.last.locator("td").first).to_have_text("—")
    for toggle in page.locator("#board summary").all():
        toggle.click()
    expect(page.locator("#workbooks li")).to_have_count(23)
    expect(page.locator("#workbooks")).not_to_contain_text("encrypted.xlsx")
    expect(page.locator("#score-note")).to_contain_text("1/23")
    expect(page.locator('#scores button[value="accuracy"]')).to_have_text("Avg. accuracy")
    expect(page.locator("#calls")).to_contain_text("evaluate_all")
    expect(page.locator("#calls code")).to_have_count(12)
    expect(page.locator("#basis")).to_contain_text("without the original workbook")
    expect(page.locator("#scores .untested")).to_have_count(0)
    expect(page.locator("#matched")).to_contain_text("Python 89.19 µs · Rust 0.16 µs")
    expect(page.locator("#python-results")).to_contain_text("5.27 ms")
    expect(page.locator("#rust-results")).to_contain_text("5/23")
    expect(page.locator("#analysis-results")).to_contain_text("19/23")
    assert not re.search(r"[一-鿿]", page.locator("main").inner_text())
    assert transfer(page)["bytes"] == initial["bytes"]
    page.goto(origin + "excel_to_act/?lang=en", wait_until="networkidle")
    expect(page.get_by_role("heading", name="Excel conversion and calculation leaderboard")).to_be_visible()
    repeat = transfer(page)
    assert initial["network"] >= 4 and repeat["network"] < initial["network"]
    assert 0 < initial["bytes"] < 80_000 and repeat["bytes"] < initial["bytes"]
    print(json.dumps({"layout": layout, "initial": initial, "repeat": repeat}, ensure_ascii=False))
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-leaderboard.png", full_page=True)
    page.get_by_role("button", name="中文").click()
    page.locator("#explore").click()
    expect(page.get_by_role("heading", name="Excel 转换与性能实测")).to_be_visible()
    expect(page.get_by_label("数据版本")).to_have_value(build.DEFAULT_RELEASE)
    rank = page.locator(".rank-item")
    expect(rank).to_have_count(4)
    comparison = page.locator("#comparison")
    expect(comparison).to_be_visible()
    expect(comparison.get_by_role("rowheader")).to_have_text(
        ["project", "formualizer", "formulas", "pycel"] * 2
    )
    for heading in ("逐格通过", "改值与恢复全对", "独立 Python 包全对", "首次合计（ms）", "后 5 次合计中位数（ms）",
                    "文件内存峰值中位数（MiB）"):
        expect(comparison.get_by_role("columnheader", name=heading)).to_be_visible()
    expect(page.locator("#comparison-timing")).to_contain_text("×")
    expect(page.locator("#comparison-quality")).to_contain_text("未测")
    project_quality = page.locator("#comparison-quality").get_by_role("row").filter(has_text="project")
    expect(project_quality.get_by_role("cell")).to_have_text(
        ["18 / 23 → 18 / 23", "15,879 / 16,475 → 16,458 / 16,475", "10 / 10 → 10 / 10", "17 / 23 → 18 / 23"]
    )
    expect(page.locator("#comparison-scope")).to_contain_text(f"{build.AFTER_108_RELEASE} → {build.AFTER_118_RELEASE}")
    expect(page.locator("#comparison-timing-scope")).to_contain_text("12 份、71 格")
    expect(page.locator("#ranking-context")).to_contain_text("12 份共同全对 · 71 格")
    page.get_by_label("工具版本").select_option("project · 0.1.0")
    expect(comparison.get_by_role("rowheader")).to_have_text(["project", "project"])
    expect(page.locator("#comparison-timing-scope")).to_contain_text("12 份、71 格")
    page.get_by_label("样本类别").select_option("lifelib 合成在保保单")
    expect(comparison).to_be_hidden()
    page.get_by_role("button", name="清空筛选").click()
    expect(comparison).to_be_visible()
    expect(comparison.get_by_role("rowheader")).to_have_count(8)
    expect(page.locator("#accuracy")).to_contain_text("整份通过")
    page.locator("#file-results summary").click()
    expect(page.locator("#files tbody tr")).to_have_count(24)
    expect(page.locator("#files")).to_contain_text("shared_formula_loading.xlsx")
    expect(page.locator("#code")).to_contain_text("改值与恢复")
    page.get_by_label("计时范围 / 指标").select_option("file_peak")
    expect(rank.first).to_contain_text("MiB")
    page.get_by_label("计时范围 / 指标").select_option("reload")
    assert page.locator("body").evaluate("(body) => body.scrollWidth === innerWidth")
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-synthetic.png", full_page=True)
    initial = transfer(page)
    page.locator("#order").select_option("reverse")
    page.locator("#tool").select_option("project · 0.1.0")
    page.locator("#show-observations").check()
    page.get_by_role("button", name="English").click()
    expect(page.locator("html")).to_have_attribute("lang", "en")
    expect(page.get_by_role("heading", name="Excel conversion benchmarks")).to_be_visible()
    expect(page.get_by_label("Tool and version")).to_have_value("project · 0.1.0")
    expect(page.get_by_label("Sort by")).to_have_value("reverse")
    expect(page.locator("#show-observations")).to_be_checked()
    expect(page.locator("#files tbody tr")).to_have_count(24)
    expect(page.locator("#file-results")).to_have_attribute("open", "")
    expect(rank).to_have_count(1)
    expect(page.locator("#comparison-quality")).to_contain_text("16,458 / 16,475")
    assert transfer(page)["bytes"] == initial["bytes"]
    assert page.evaluate("performance.getEntriesByType('resource').filter(r => r.name.endsWith('/benchmarks.json')).length") == 1
    assert "lang=en" in page.url
    page.get_by_role("button", name="Reset filters").click()
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-english.png")
    for group in ("synthetic24", "claims", "lifelib"):
        page.locator(f'#groups button[value="{group}"]').click()
        assert not re.search(r"[一-鿿]", page.locator("main").inner_text())
        assert page.locator("body").evaluate("(body) => body.scrollWidth === innerWidth")
    page.locator("#tool").select_option(label="Python, 2 cores · python 3.11.9")
    page.locator("#device").select_option(label="CPU · 2 cores")
    page.locator("#metric").select_option("warm_rate")
    expect(rank).to_have_count(1)
    expect(rank).to_contain_text("outputs/s")
    page.get_by_role("button", name="中文").click()
    expect(page.locator("#metric")).to_have_value("warm_rate")
    expect(rank).to_have_count(1)
    expect(rank).to_contain_text("Python 双核")
    expect(rank).to_contain_text("输出值/秒")
    page.goto(origin + "excel_to_act/?group=claims", wait_until="networkidle")
    expect(comparison).to_be_hidden()
    expect(rank).to_have_count(2)
    expect(rank.first).to_contain_text("formulas")
    expect(rank.first).to_contain_text("7.085 ms")
    expect(rank.first).to_contain_text("1.414×")
    assert page.locator("body").evaluate("(body) => body.scrollWidth === innerWidth")
    if screenshots:
        page.screenshot(path=screenshots / f"worker-{layout}.png", full_page=True)
    page.get_by_label("排序").select_option("reverse")
    expect(rank.first).to_contain_text("project")
    page.get_by_label("查看观察与缺失项").check()
    expect(page.locator("#observations")).to_contain_text("formualizer")
    expect(page.locator("#observations")).to_contain_text("有测量 · 不可比")
    page.get_by_label("排序").select_option("best")
    page.get_by_label("计时范围 / 指标").select_option("case_rate")
    expect(rank).to_have_count(2)
    expect(rank.nth(0)).to_contain_text("formulas")
    expect(rank.nth(0)).to_contain_text("706.277 案例/秒")
    expect(rank.nth(1)).to_contain_text("project")
    expect(rank.nth(1)).to_contain_text("499.242 案例/秒")
    observation_rows = page.locator("#observations tbody tr")
    expect(observation_rows).to_have_count(2)
    expect(page.locator("#observations")).to_contain_text("formualizer")
    expect(page.locator("#observations")).to_contain_text("pycel")
    page.get_by_label("计时范围 / 指标").select_option("cold")
    expect(rank).to_have_count(0)
    expect(page.locator("#observations")).to_contain_text("未测")
    page.get_by_label("工具版本").select_option("Python 单核 · python 3.11.9")
    expect(page.locator("#summary")).to_have_text("没有符合筛选条件的记录。可清空筛选或切换工作量。")
    page.get_by_role("button", name="清空筛选").click()
    expect(rank).to_have_count(2)
    page.get_by_role("button", name="lifelib 定期寿险投影", exact=False).click()
    expect(rank).to_have_count(6)
    expect(rank.first).to_contain_text("CUDA + CPU")
    expect(rank.first).to_contain_text("5.883 ms")
    expect(rank.first).to_contain_text("334.248×")
    expect(page.locator("#accuracy")).to_contain_text("7,500,000")
    expect(page.locator("#accuracy")).to_contain_text("8,250,000")
    page.get_by_label("样本类别").select_option("lifelib 合成在保保单")
    page.get_by_label("执行环境").select_option("Windows · 20 逻辑核 · NVIDIA GeForce RTX 5080")
    page.get_by_label("执行设备").select_option("CPU · 双核")
    expect(rank).to_have_count(2)
    page.get_by_label("计时范围 / 指标").select_option("vram_warm")
    page.get_by_label("查看观察与缺失项").check()
    expect(page.locator("#observations")).to_contain_text("不适用")
    expect(rank).to_have_count(0)
    expect(page.get_by_role("link", name="原工具目录", exact=False)).to_have_attribute(
        "href", "https://ferryhe.github.io/AI-Actuarial-CaseStudy/excel/"
    )
    expect(page.get_by_role("link", name="复跑步骤与方法")).to_have_attribute("href", build.DOC_94)
    report = page.get_by_role("link", name="实测汇总报告").get_attribute("href")
    assert context.request.get(origin + "excel_to_act/" + report).ok
    notice = page.get_by_role("link", name="lifelib 署名与许可证").get_attribute("href")
    assert context.request.get(origin + "excel_to_act/" + notice).ok
    with page.expect_download() as download:
        page.get_by_role("link", name="下载此版汇总数据（JSON）").click()
    saved = temp / "downloaded.json"
    download.value.save_as(saved)
    assert json.loads(saved.read_bytes())["release"] == build.DEFAULT_RELEASE
    with page.expect_download() as download:
        page.get_by_role("link", name="下载 #92 公开来源清单（JSON）").click()
    download.value.save_as(saved)
    assert len(json.loads(saved.read_bytes())["sources"]) == 41
    if screenshots:
        page.get_by_role("button", name="清空筛选").click()
        page.screenshot(path=screenshots / f"worker-{layout}-lifelib.png", full_page=True)
    page.goto(origin + f"excel_to_act/?release={build.AFTER_108_RELEASE}&group=synthetic24&view=details", wait_until="networkidle")
    expect(page.locator("#comparison-quality")).to_contain_text("14,950 / 16,475 → 15,879 / 16,475")
    expect(page.locator("#comparison-timing-scope")).to_contain_text("11 份、65 格")
    page.goto(origin + f"excel_to_act/?release={build.SYNTHETIC_RELEASE}&group=synthetic24&view=details", wait_until="networkidle")
    expect(page.get_by_label("数据版本")).to_have_value(build.SYNTHETIC_RELEASE)
    expect(comparison).to_be_hidden()
    expect(rank).to_have_count(4)
    expect(page.get_by_role("link", name="下载逐轮测量（JSON）")).to_have_attribute(
        "href", f"datasets/{build.SYNTHETIC_RELEASE}/samples24-measurements.json"
    )
    page.goto(origin + f"excel_to_act/?lang=en&release={build.SYNTHETIC_RELEASE}&group=synthetic24")
    expect(page.locator("#basis")).to_contain_text("11 files")
    expect(page.locator("#tested")).to_contain_text(build.SYNTHETIC_RELEASE)
    page.locator("#explore").click()
    expect(page.get_by_label("Data release")).to_have_value(build.SYNTHETIC_RELEASE)
    expect(page.locator("#ranking-context")).to_contain_text("11 files passed by all")
    page.get_by_role("button", name="English").click()
    page.goto(origin + "excel_to_act/?group=claims")
    expect(page.get_by_role("button", name="Two-period claims workbook", exact=False)).to_be_visible()
    page.get_by_role("button", name="中文").click()
    page.goto(origin + f"excel_to_act/?release={NEW_ARCHIVE}", wait_until="networkidle")
    expect(page.get_by_label("数据版本")).to_have_value(NEW_ARCHIVE)
    expect(page.get_by_role("link", name="下载此版汇总数据（JSON）")).to_have_attribute(
        "href", f"datasets/{NEW_ARCHIVE}/benchmarks.json"
    )
    page.get_by_label("数据版本").select_option(build.RELEASE)
    expect(page.get_by_role("link", name="下载此版汇总数据（JSON）")).to_have_attribute(
        "href", f"datasets/{build.RELEASE}/benchmarks.json"
    )
    page.goto(origin + "excel_to_act/?lang=zh", wait_until="networkidle")
    expect(page.locator("#loop-report")).to_contain_text("1,060 格共用一个循环")
    page.locator("#loop-report").click()
    expect(page.get_by_role("heading", name="Rust 公式分组前后对照")).to_be_visible()
    comparison = page.locator("#loops")
    expect(comparison).to_contain_text("14,501")
    expect(comparison.get_by_role("table")).to_have_count(3)
    loaded = transfer(page)
    page.get_by_role("button", name="English").click()
    expect(comparison).to_contain_text("Computation bodies")
    expect(comparison.get_by_role("link", name="Method and reproduction steps")).to_be_visible()
    expect(comparison).to_contain_text("Median ratios (conversion / repeat / RSS)")
    expect(comparison).to_contain_text("1.023 / 1.002")
    expect(comparison).to_contain_text("separate Windows test")
    expect(comparison).to_contain_text("16,416 → 16,416")
    expect(comparison).to_contain_text("1,060 → 1")
    expect(comparison).to_contain_text("750,000")
    assert not re.search(r"[一-鿿]", comparison.inner_text())
    assert page.locator("body").evaluate("(body) => body.scrollWidth === innerWidth")
    assert transfer(page)["bytes"] == loaded["bytes"]
    with page.expect_download() as download:
        page.get_by_role("link", name="Download all runs and failure reasons (JSON)").click()
    download.value.save_as(saved)
    runs = json.loads(saved.read_bytes())
    assert runs["schema_version"] == "issue121.v1" and len(runs["samples"]["after"]) == 23
    assert saved.read_bytes() == build.read_approved(build.ROOT)[build.LOOPS]
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-rust-loops.png", full_page=True)
    page.locator("#home").click()
    expect(page.get_by_role("heading", name="Excel conversion and calculation leaderboard")).to_be_visible()
    assert not any("backend-comparison" in name or "backends.js" in name for name in page.evaluate(
        "performance.getEntriesByType('resource').map(entry => entry.name)"))
    page.get_by_role("link", name="Shared plan comparison").click()
    expect(page.get_by_role("heading", name="Shared calculation plan")).to_be_visible()
    expect(page.locator("#coverage")).to_contain_text("12 / 23")
    expect(page.locator("#scope")).to_contain_text("16,475")
    expect(page.locator("#cuda-scope")).to_contain_text("RTX 5080")
    expect(page.locator("#cuda")).to_contain_text("128 / 16")
    expect(page.locator("#cuda-three")).to_contain_text("96 / 16 bytes")
    expect(page.locator("#selector")).to_contain_text("Rust")
    expect(page.locator("#matched").get_by_role("columnheader", name="Project Ruby")).to_be_visible()
    published = json.loads((build.ROOT / build.BACKENDS).read_bytes())
    repeat_rust = published["matched"]["metrics"]["rust"]["repeat_ms"]
    assert 0 < repeat_rust < 0.001
    expected = page.evaluate("value => new Intl.NumberFormat('en', {maximumSignificantDigits: 3}).format(value)", repeat_rust)
    repeat_row = page.locator("#matched").get_by_role("row", name="Repeat model call (ms)")
    expect(repeat_row.get_by_role("cell").nth(1)).to_have_text(expected)
    expect(page.locator("#matched-title").locator("..")).to_contain_text("Ruby reads and parses the request file before timing")
    assert page.locator("body").evaluate("body => body.scrollWidth === innerWidth")
    if layout == "mobile":
        assert page.locator("#cuda .table-scroll").evaluate("item => item.scrollWidth > item.clientWidth")
    page.wait_for_load_state("networkidle")
    measured_transfer = transfer(page)
    page.get_by_role("button", name="中文").click()
    expect(page.get_by_role("heading", name="共享计算计划")).to_be_visible()
    expect(page.locator("#cuda-three")).to_contain_text("96 / 16 字节")
    expect(page.locator("#matched-title").locator("..")).to_contain_text("Python 每次计时调用都读取并解析模型布局")
    translated_transfer = transfer(page)
    assert all(translated_transfer[key] == measured_transfer[key] for key in ("network", "bytes"))
    with page.expect_download() as download:
        page.get_by_role("link", name="下载测量数据（JSON）").click()
    download.value.save_as(saved)
    assert saved.read_bytes() == (build.ROOT / build.BACKENDS).read_bytes().replace(b'\r\n', b'\n')
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-shared-plan.png", full_page=True)
    page.get_by_role("link", name="历史数据").click()
    expect(page.get_by_label("数据版本")).to_have_value(build.DEFAULT_RELEASE)
    assert not exceptions and not foreign


def main():
    from playwright.sync_api import expect, sync_playwright

    screenshot_path = os.environ.get("BENCHMARK_SCREENSHOTS")
    screenshots = Path(screenshot_path) if screenshot_path else None
    if screenshots:
        screenshots.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory() as temp:
        root = Path(temp)
        # Keep a newer synthetic archive registered while the homepage defaults to the earlier one.
        archive = build.initial_dataset(build.ROOT)
        data = json.loads(archive["benchmarks.json"])
        archive["benchmarks.json"] = json.dumps({**data, "release": NEW_ARCHIVE}).encode()
        with patch.dict(build.DATASETS, {NEW_ARCHIVE: lambda _root: archive}):
            build.publish(build.ROOT, root / "excel_to_act")
        with ThreadingHTTPServer(("127.0.0.1", 0), partial(StaticHandler, directory=root)) as server:
            thread = Thread(target=server.serve_forever, daemon=True)
            thread.start()
            try:
                origin = f"http://127.0.0.1:{server.server_port}/"
                with sync_playwright() as pw:
                    browser = pw.chromium.launch(channel=os.environ.get("BENCHMARK_BROWSER_CHANNEL"))
                    for layout, size in (("desktop", (1440, 1000)), ("mobile", (390, 844))):
                        context = browser.new_context(viewport={"width": size[0], "height": size[1]},
                                                      is_mobile=layout == "mobile", has_touch=layout == "mobile")
                        check_page(context, origin, layout, root, screenshots)
                        context.close()
                    context = browser.new_context(java_script_enabled=False)
                    page = context.new_page()
                    page.goto(origin + "excel_to_act/")
                    expect(page.get_by_role("link", name="下载汇总数据")).to_have_attribute(
                        "href", f"datasets/{build.DEFAULT_RELEASE}/benchmarks.json"
                    )
                    context.close()
                    browser.close()
            finally:
                server.shutdown()
                thread.join()


if __name__ == "__main__":
    main()
