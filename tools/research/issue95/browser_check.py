"""Check an offline-built Pages site in desktop and mobile Chromium."""

import os
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
from urllib.parse import urlsplit

from tools.research.issue95 import build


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


def check_page(context, url, layout, screenshots):
    from playwright.sync_api import expect

    page = context.new_page()
    errors = []
    page.on("pageerror", lambda error: errors.append(str(error)))
    page.on("request", lambda req: errors.append(req.url)
            if urlsplit(req.url).netloc != urlsplit(url).netloc else None)
    board = page.locator("#scores tbody tr")
    gpu = page.locator('[data-engine="hybrid"]')
    for load in ("first", "repeat"):
        page.goto(url, wait_until="networkidle")
        expect(board).to_have_count(14)
        expect(board.first).to_contain_text("excel_to_act · Rust")
        expect(board.first).to_contain_text("18/23")
        expect(board.nth(1)).to_contain_text("CPU + CUDA")
        expect(gpu).to_contain_text("64.342")
        expect(gpu.locator("th small")).to_have_text("GPU 通过 1/23 · 纯 CPU 17 部分上卡 0 · 失败 5")
        expect(board.nth(2)).to_contain_text("Python")
        expect(board.nth(2)).to_contain_text("64.337")
        expect(page.locator("#notes")).to_contain_text("RTX 5080")
        expect(board.nth(7)).to_contain_text("12/23")
        expect(page.locator("nav a")).to_have_count(3)
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        detail = gpu.locator("th small").bounding_box()
        assert detail["x"] + detail["width"] <= page.viewport_size["width"]
        print(layout, load, transfer(page))
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}.png", full_page=True)
    page.get_by_role("button", name="综合分").click()
    expect(board.first).to_contain_text("excel2py")
    page.get_by_role("button", name="复算").click()
    expect(board.last).to_contain_text("excel2py")
    page.locator("#batch").click()
    expect(board).to_have_count(16)
    expect(page.locator("td.unavailable")).to_have_count(8)
    expect(page.locator('[data-engine="ruby"]')).to_contain_text("暂不支持批量切换")
    expect(page.locator('[data-engine="formulas"]')).to_contain_text("运行超时（180 秒）")
    expect(page.locator('[data-engine="excel_to_code"]')).to_contain_text("不支持 INDEX")
    expect(page.locator('[data-engine="afc"]')).to_contain_text("构建超时（180 秒）")
    expect(board.nth(8).locator(".rank")).to_have_text("–")
    expect(board.first).to_contain_text("43.98")
    expect(board.nth(1)).to_contain_text("709.91")
    expect(board.nth(2)).to_contain_text("810.11")
    expect(board.first).to_contain_text("5,389.86")
    expect(board.nth(3)).to_contain_text("lifelib")
    expect(board.nth(3)).to_contain_text("2,853.10")
    expect(board.nth(3).locator("td").last).to_have_text("12")
    expect(board.nth(3)).to_contain_text("不适用")
    expect(page.locator('[data-engine="formualizer"]')).to_contain_text("未记录")
    expect(gpu).to_contain_text("1,105.43")
    expect(gpu).to_contain_text("92.46")
    expect(gpu).to_contain_text("1 + CUDA")
    expect(page.locator('[data-engine="excel"] th small')).to_have_text("Windows · 2026-12-29")
    expect(page.locator("#summary")).to_contain_text("750,000")
    expect(page.locator("#notes")).to_contain_text("RTX 5080")
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-batch.png", full_page=True)
    page.locator("#language").click()
    expect(page.locator("html")).to_have_attribute("lang", "en")
    expect(board).to_have_count(16)
    page.get_by_role("button", name="Host RSS").click()
    expect(board.nth(1)).to_contain_text("CPU + CUDA")
    expect(board.nth(2)).to_contain_text("Microsoft Excel")
    page.get_by_role("button", name="GPU memory").click()
    page.get_by_role("button", name="GPU memory").click()
    expect(board.first).to_contain_text("CPU + CUDA")
    expect(board.nth(8)).to_contain_text("Unavailable")
    expect(board.last).to_contain_text("No batch policy and scenario selector")
    page.locator("#scale").click()
    expect(board).to_have_count(5)
    expect(page.locator("#summary")).to_contain_text("100,000 policies × 100 scenarios")
    expect(page.locator("#summary")).to_contain_text("250,000,000")
    expect(page.locator("#notes")).to_contain_text("25,200")
    expect(board.first).to_contain_text("45.49")
    expect(board.first).to_contain_text("24.21")
    expect(board.nth(1)).to_contain_text("95.89")
    expect(board.nth(1)).to_contain_text("Reference")
    expect(board.nth(2)).to_contain_text("147.52")
    expect(board.nth(3)).to_contain_text("238.93")
    expect(board.last).to_contain_text("Formualizer")
    expect(board.last).to_contain_text("2-run mean")
    expect(board.last).to_contain_text("1,301.33")
    expect(board.last).to_contain_text("5.38")
    page.get_by_role("button", name="One-time deploy").click()
    expect(board.first).to_contain_text("Formualizer")
    expect(board.last).to_contain_text("lifelib")
    page.locator("#language").click()
    expect(page.locator("#scale")).to_have_attribute("aria-current", "page")
    expect(page.locator("#summary")).to_contain_text("100,000 份保单 × 100 个情景")
    expect(board.last).to_contain_text("两轮均值")
    expect(page.get_by_role("button", name="一次性部署")).to_be_visible()
    assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
    if screenshots:
        page.screenshot(path=screenshots / f"{layout}-scale.png", full_page=True)
    page.locator("#language").click()
    page.locator("#board").click()
    expect(board).to_have_count(14)
    expect(gpu.locator("th small")).to_have_text("GPU passed 1/23 · CPU-only 17 Partial GPU 0 · Failed 5")
    expect(page.locator("h1")).to_have_text("Excel benchmarks")
    page.locator("#language").click()
    expect(page.locator("h1")).to_have_text("Excel 实测榜")
    for suffix in ("?view=loops&lang=en", "index.html?view=details&release=2026-12-28.4&lang=en"):
        page.goto(url + suffix)
        expect(page.locator("#board")).to_have_attribute("aria-current", "page")
        expect(board).to_have_count(14)
    assert not errors, errors


def main():
    from playwright.sync_api import expect, sync_playwright

    screenshot_path = os.environ.get("BENCHMARK_SCREENSHOTS")
    screenshots = Path(screenshot_path) if screenshot_path else None
    if screenshots:
        screenshots.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory() as temp:
        root = Path(temp)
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
                        check_page(context, origin + "excel_to_act/", layout, screenshots)
                        context.close()
                    context = browser.new_context(java_script_enabled=False)
                    page = context.new_page()
                    page.goto(origin + "excel_to_act/")
                    link = page.locator("noscript a")
                    version = urlsplit(page.locator("script").get_attribute("src")).query
                    expect(link).to_have_attribute("href", "leaderboard.json?" + version)
                    with page.expect_navigation() as nav:
                        link.click()
                    assert nav.value.json()["checked"] == 750000
                    for retired in ("backends.html", "rust-loops.json", "backend-comparison.json",
                                    "measurements.json", "datasets/2026-12-28.4/benchmarks.json"):
                        assert context.request.get(origin + "excel_to_act/" + retired).status == 404
                    context.close()
                    browser.close()
            finally:
                server.shutdown()
                thread.join()


if __name__ == "__main__":
    main()
