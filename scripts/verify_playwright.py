#!/usr/bin/env python3
"""OfficeAutoPilot v2.0.0 Playwright E2E 验证脚本（无头 Chromium）。

用法:
    PYTHONPATH=src python3 -m office_autopilot.cli.main serve --port 8781 --no-browser &
    PLAYWRIGHT_BROWSERS_PATH=... python3 scripts/verify_playwright.py --base-url http://127.0.0.1:8781

检查项：
- 遍历主导航 8 个视图与 Word/PPT、PDF 工具箱的全部子页签，确认渲染无报错；
- 0 console error、0 page error、0 失败请求、0 外部 CDN / CDN URL；
- 通过 UI 实际执行：PPT 蓝图生成（示例蓝图）与文件夹监控示例规则扫描；
- 保存 4 张干净的桌面截图到 /workspace/projects/office-autopilot-screenshots/v2-*.png。
"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

from playwright.sync_api import sync_playwright

REPO_ROOT = Path(__file__).resolve().parents[1]
SHOT_DIR = REPO_ROOT.parent / "office-autopilot-screenshots"
SAMPLE_DIR = REPO_ROOT / "src" / "office_autopilot" / "resources" / "sample_data"


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--base-url", default="http://127.0.0.1:8781")
    ap.add_argument("--headed", action="store_true")
    ap.add_argument("--no-shots", action="store_true")
    args = ap.parse_args()
    base = args.base_url.rstrip("/")
    SHOT_DIR.mkdir(parents=True, exist_ok=True)

    console_errors: list[str] = []
    page_errors: list[str] = []
    failed_requests: list[str] = []
    external_urls: set[str] = set()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not args.headed)
        context = browser.new_context(viewport={"width": 1440, "height": 960}, device_scale_factor=1)
        page = context.new_page()

        page.on("console", lambda m: console_errors.append(f"{m.type}: {m.text}") if m.type == "error" else None)
        page.on("pageerror", lambda exc: page_errors.append(str(exc)))

        def _on_request(req):
            u = req.url
            if u.startswith(("data:", "blob:", "about:")):
                return
            parsed = urlparse(u)
            host = (parsed.hostname or "").lower()
            if host not in {"127.0.0.1", "localhost", "::1"}:
                external_urls.add(u)

        def _on_response(resp):
            u = resp.url
            if u.startswith(("data:", "blob:")):
                return
            if resp.status >= 400 and not u.endswith("/favicon.ico"):
                failed_requests.append(f"{resp.status} {u}")

        page.on("request", _on_request)
        page.on("response", _on_response)

        page.goto(base + "/", wait_until="networkidle")
        page.wait_for_selector(".nav-item")
        page.wait_for_selector(".stat-card")
        html = page.inner_text("body")
        assert "OfficeWorkbench" not in html and "织办工作台" not in html, "old branding leaked in UI"
        assert "OfficeAutoPilot" in html or "办公自动驾驶" in html

        if not args.no_shots:
            page.screenshot(path=str(SHOT_DIR / "v2-overview.png"), full_page=False)

        # 1) Walk through every top-level view
        views = [
            ("overview", "工作台概览"),
            ("excel", "Excel 批处理"),
            ("template", "模板批量生成"),
            ("docs", "Word & PPT"),
            ("pdf", "PDF 工具箱"),
            ("pipeline", "工作流配方"),
            ("watch", "文件夹监控"),
            ("history", "运行历史"),
        ]
        for view, expect in views:
            page.click(f'.nav-item[data-view="{view}"]')
            page.wait_for_timeout(250)
            crumb = page.inner_text("#topbar-crumb")
            assert expect in crumb or expect in page.inner_text("body"), f"view {view} did not render ({crumb})"
            if view == "excel":
                page.wait_for_selector(".tab-btn")
            if view == "watch":
                page.wait_for_selector("#w-scan")
                page.wait_for_function("document.querySelector('#wr-action') !== null")
                if not args.no_shots:
                    page.screenshot(path=str(SHOT_DIR / "v2-watcher.png"))
            if view == "pdf":
                page.wait_for_selector("#pdf-host .panel")
                if not args.no_shots:
                    page.screenshot(path=str(SHOT_DIR / "v2-pdf-toolbox.png"))

        # 2) All sub-tabs of Docs view
        page.click('.nav-item[data-view="docs"]')
        page.wait_for_selector(".tab-btn")
        doc_tabs = page.eval_on_selector_all(".tab-btn", "els => els.map(e => e.dataset.tab)")
        assert doc_tabs == ["extract", "replace", "merge", "convert", "blueprint", "chart", "images", "outline", "inspect"], doc_tabs
        for tab in doc_tabs:
            page.click(f'.tab-btn[data-tab="{tab}"]')
            page.wait_for_timeout(200)
            assert page.query_selector("#docs-host .panel"), f"docs tab {tab} not rendered"

        # 3) All sub-tabs of PDF view
        page.click('.nav-item[data-view="pdf"]')
        page.wait_for_selector(".tab-btn")
        pdf_tabs = page.eval_on_selector_all(".tab-btn", "els => els.map(e => e.dataset.tab)")
        assert pdf_tabs == ["merge", "split", "watermark", "encrypt", "decrypt", "text", "tables", "inspect"], pdf_tabs
        for tab in pdf_tabs:
            page.click(f'.tab-btn[data-tab="{tab}"]')
            page.wait_for_timeout(150)
            assert page.query_selector("#pdf-host .panel"), f"pdf tab {tab} not rendered"

        # 4) Real UI flow: PDF inspect upload (sync)
        page.click('.nav-item[data-view="pdf"]')
        page.click('.tab-btn[data-tab="inspect"]')
        page.set_input_files("#dz-pdf-insp input[type=file]", str(SAMPLE_DIR / "示例合同.pdf"))
        page.click("#btn-run")
        page.wait_for_selector("#pdf-result .panel", timeout=30000)
        res_text = page.inner_text("#pdf-result")
        assert "检查结果" in res_text and "有效 PDF" in res_text, res_text[:200]

        # 5) Real UI flow: PPT blueprint generation
        page.click('.nav-item[data-view="docs"]')
        page.click('.tab-btn[data-tab="blueprint"]')
        page.click("#bp-sample")
        page.wait_for_function("document.querySelector('#bp-text').value.includes('slides')", timeout=10000)
        page.fill("#bp-out", "e2e_blueprint.pptx")
        page.click("#btn-bp-run")
        page.wait_for_function(
            "document.querySelector('#docs-result') && document.querySelector('#docs-result').innerText.includes('e2e_blueprint.pptx')",
            timeout=30000,
        )
        if not args.no_shots:
            page.screenshot(path=str(SHOT_DIR / "v2-blueprint-tools.png"))

        # 6) Real UI flow: watcher preset + scan
        page.click('.nav-item[data-view="watch"]')
        page.wait_for_selector("#w-preset")
        page.click("#w-preset")
        page.wait_for_function("document.querySelectorAll('.w-rule-del').length >= 2", timeout=15000)
        page.click("#w-scan")
        page.wait_for_function(
            "document.querySelector('.toast') && document.querySelector('.toast').innerText.includes('扫描完成')",
            timeout=30000,
        )
        page.wait_for_timeout(400)
        watch_text = page.inner_text("#view-root")
        assert "示例 · 月度销售 → 图表 PPT" in watch_text
        assert "ok" in watch_text

        # 7) Overview demo pipeline (monthly report end-to-end)
        page.click('.nav-item[data-view="overview"]')
        page.click('.btn-run-demo[data-id="monthly_report_flow"]')
        page.wait_for_function(
            "document.querySelector('#demo-result') && document.querySelector('#demo-result').innerText.includes('monthly_report_flow') && (document.querySelector('#demo-result').innerText.includes('成功') || document.querySelector('#demo-result').innerText.includes('部分成功'))",
            timeout=120000,
        )

        # 8) Run history view shows runs
        page.click('.nav-item[data-view="history"]')
        page.wait_for_timeout(500)
        hist_text = page.inner_text("#view-root")
        assert "monthly_report_flow" in hist_text or "历史" in hist_text

        browser.close()

    # Evaluate assertions
    problems: list[str] = []
    if console_errors:
        problems.append(f"console errors ({len(console_errors)}): " + " | ".join(console_errors[:5]))
    if page_errors:
        problems.append(f"page errors ({len(page_errors)}): " + " | ".join(page_errors[:5]))
    if failed_requests:
        problems.append(f"failed requests ({len(failed_requests)}): " + " | ".join(failed_requests[:5]))
    if external_urls:
        problems.append(f"external URLs ({len(external_urls)}): " + " | ".join(sorted(external_urls)[:5]))

    print(
        f"E2E_DONE views={len(views)} doc_tabs={len(doc_tabs)} pdf_tabs={len(pdf_tabs)} "
        f"console_errors={len(console_errors)} page_errors={len(page_errors)} "
        f"failed_requests={len(failed_requests)} external_urls={len(external_urls)}"
    )
    if problems:
        for p_msg in problems:
            print("PROBLEM:", p_msg, file=sys.stderr)
        return 1
    print("E2E_OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
