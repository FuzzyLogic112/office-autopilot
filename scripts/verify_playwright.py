#!/usr/bin/env python3
"""Playwright 无头 Chromium 端到端界面验证脚本。

用法：
    # 1) 先启动服务（默认 http://127.0.0.1:8791）
    python server.py --port 8791 --no-browser &
    # 2) 运行本脚本（如环境缺少系统库，可设置 LD_LIBRARY_PATH / PLAYWRIGHT_BROWSERS_PATH）
    python scripts/verify_playwright.py --url http://127.0.0.1:8791 \
        --out-dir ../office-autopilot-screenshots

脚本会：
- 验证三合一实时换肤：editorial / hardware / aurora × 浅 / 深 共 6 组 token（纸色、字体、圆角、网格、极光、玻璃拟态、进度线）；
- 验证滑动分段指示器（风格切换、浅深切换、Excel / Word / PPT / PDF 子标签）与滚动进度线 / 粘性顶栏；
- 验证切换后刷新通过 localStorage（oap_style / oap_theme）恢复、无外部 CDN；
- 点击总览「生成并体验示例文件」，验证 13 个示例文件与下载目录；
- 走通 模板批量生成、Excel 合并/汇总、Word 预览/替换/检查、PPT 蓝图与 Excel → 图表 PPT、PDF 工具箱（拆分/水印/提取/检查）、文件夿监控、工作流演练与运行；
- 触发真实文件下载并校验 ZIP / PPTX（含原生图表 chart XML）/ PDF（中文水印可提取）内容；
- 记录桌面端（1440×900）与移动端（390×844）截图（含 v2 三风格对照截图）；
- 校验并输出 3 张新版功能截图到 docs/screenshots/（pdf-tools.png / excel-chart-ppt.png / folder-watch.png）；
- 断言 0 个 console error / 0 个 page error / 0 个失败请求 / 0 个外部请求。
"""
from __future__ import annotations

import argparse
import json
import sys
import tempfile
from pathlib import Path
from urllib.parse import urlparse

from playwright.sync_api import expect, sync_playwright


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default="http://127.0.0.1:8791")
    ap.add_argument("--out-dir", default=str(Path(__file__).resolve().parent.parent.parent / "office-autopilot-screenshots"))
    a = ap.parse_args()

    base = a.url.rstrip("/")
    out_dir = Path(a.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    docs_dir = Path(__file__).resolve().parent.parent / "docs" / "screenshots"
    docs_dir.mkdir(parents=True, exist_ok=True)

    console_errors, page_errors, failed_requests, bad_responses, external_requests = [], [], [], [], []
    shots = []
    checks = []

    def shot(page, name):
        p = out_dir / name
        page.screenshot(path=str(p), full_page=False)
        shots.append(str(p))
        return p

    def shot_tall(page, name, height=1120):
        """临时加高视口拍一张完整功能截图，再恢复 1440×900。"""
        page.set_viewport_size({"width": 1440, "height": height})
        page.wait_for_timeout(350)
        p = shot(page, name)
        page.set_viewport_size({"width": 1440, "height": 900})
        page.wait_for_timeout(250)
        return p

    def publish_doc_shot(src_name, doc_name):
        import shutil

        src = out_dir / src_name
        if src.exists():
            shutil.copy2(src, docs_dir / doc_name)
            print(f"  → 已复制 {src_name} → docs/screenshots/{doc_name}")

    def check(name, cond, extra=""):
        checks.append({"name": name, "ok": bool(cond), "extra": extra})
        if not cond:
            print(f"  ✗ 检查失败：{name} {extra}")
        else:
            print(f"  ✓ {name}")

    def attach(page):
        def on_console(msg):
            if msg.type == "error":
                console_errors.append(msg.text)

        def on_pageerror(err):
            page_errors.append(str(err))

        def on_request(req):
            url = req.url
            if url.startswith("data:") or url.startswith("blob:"):
                return
            if not url.startswith(base) and not url.startswith(urlparse(base).scheme + "://" + urlparse(base).netloc):
                external_requests.append(url)

        def on_requestfailed(req):
            failed_requests.append(f"{req.method} {req.url} :: {req.failure}")

        def on_response(resp):
            if resp.status >= 400:
                bad_responses.append(f"{resp.status} {resp.url}")

        page.on("console", on_console)
        page.on("pageerror", on_pageerror)
        page.on("request", on_request)
        page.on("requestfailed", on_requestfailed)
        page.on("response", on_response)

    def ui_state(page):
        return page.evaluate("""() => {
          const g = (s) => document.querySelector(s);
          const card = g('.panel.active .card') || g('.card');
          const h1 = g('.panel.active h1') || g('.hero h1') || g('h1');
          const btn = g('.panel.active .btn-primary') || g('.btn-primary');
          const badge = g('.panel.active .badge') || g('.badge');
          const prog = g('#scroll-progress');
          const sThumb = g('#style-switcher .seg-thumb');
          const sActive = g('#style-switcher .seg-btn.active');
          const tThumb = g('#theme-switcher .seg-thumb');
          const tActive = g('#theme-switcher .seg-btn.active');
          const sr = sThumb.getBoundingClientRect(), ar = sActive.getBoundingClientRect();
          const tr = tThumb.getBoundingClientRect(), ta = tActive.getBoundingClientRect();
          const meta = document.querySelector('meta[name="theme-color"]');
          const pressed = g('#style-switcher .seg-btn[aria-pressed="true"]');
          const pressedTheme = g('#theme-switcher .seg-btn[aria-pressed="true"]');
          return {
            style: document.documentElement.getAttribute('data-style'),
            dark: document.documentElement.classList.contains('dark'),
            bodyBg: getComputedStyle(document.body).backgroundColor,
            bodyBgImage: getComputedStyle(document.body).backgroundImage,
            bodyBgSize: getComputedStyle(document.body).backgroundSize,
            h1Font: getComputedStyle(h1).fontFamily,
            h1Clip: getComputedStyle(h1).backgroundClip || getComputedStyle(h1).webkitBackgroundClip,
            h1Bg: getComputedStyle(h1).backgroundImage,
            cardRadius: getComputedStyle(card).borderRadius,
            btnRadius: getComputedStyle(btn).borderRadius,
            chipRadius: getComputedStyle(badge).borderRadius,
            cardBackdrop: getComputedStyle(card).backdropFilter || getComputedStyle(card).webkitBackdropFilter,
            cardBg: getComputedStyle(card).backgroundColor,
            progressBg: getComputedStyle(prog).backgroundImage,
            progressColor: getComputedStyle(prog).backgroundColor,
            metaColor: meta ? meta.getAttribute('content') : '',
            lsStyle: localStorage.getItem('oap_style'),
            lsTheme: localStorage.getItem('oap_theme'),
            pressedStyle: pressed ? pressed.dataset.styleOption : '',
            pressedTheme: pressedTheme ? pressedTheme.dataset.themeOption : '',
            styleThumbOk: Math.abs(sr.left - ar.left) <= 1.5 && Math.abs(sr.width - ar.width) <= 1.5,
            themeThumbOk: Math.abs(tr.left - ta.left) <= 1.5 && Math.abs(tr.width - ta.width) <= 1.5,
            styleThumbWidth: sr.width,
            panelOverflow: document.documentElement.scrollWidth - document.documentElement.clientWidth,
          };
        }""")

    def subtab_thumb(page, group):
        return page.evaluate("""(group) => {
          const c = document.querySelector('.subtabs[data-group="' + group + '"]');
          const th = c.querySelector('.subtab-thumb');
          const a = c.querySelector('.subtab.active');
          const tr = th.getBoundingClientRect(), ar = a.getBoundingClientRect();
          return {
            ok: Math.abs(tr.left - ar.left) <= 1.5 && Math.abs(tr.width - ar.width) <= 1.5,
            left: tr.left, w: tr.width, al: ar.left, aw: ar.width,
            active: a.dataset.sub
          };
        }""", group)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)

        # ======================= 桌面端 =======================
        ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="zh-CN")
        page = ctx.new_page()
        attach(page)
        print("→ 打开首页")
        page.goto(base + "/", wait_until="networkidle")
        expect(page).to_have_title(__import__("re").compile("OfficeAutoPilot"))
        page.wait_for_function("document.querySelector('#doctor-verdict').textContent.includes('依赖')")
        check("标题包含 OfficeAutoPilot", "OfficeAutoPilot" in page.title())
        verdict = page.inner_text("#doctor-verdict")
        check("环境自检显示必需依赖就绪", "就绪" in verdict, verdict)
        # ── v1.1.1 开箱即用小白友好总览 ──
        banner = page.inner_text("#ready-banner")
        check("开箱即用绿色横幅可见", "开箱即用 · 无需安装 Python / Office，所有运行环境已内置" in banner, banner[:90])
        details_closed = page.evaluate("() => { const d = document.querySelector('.tech-details'); return !!d && !d.open; }")
        check("技术细节默认折叠", details_closed)
        summary_txt = page.inner_text(".tech-details > summary").strip()
        check("技术细节折叠标题正确", summary_txt == "技术细节 · 内置组件与环境自检（普通用户无需查看）", summary_txt)
        friendly = page.inner_text("#doctor-friendly")
        check("小白友好自检显示内置中文字体", "已内置中文字体（文泉驿正黑）" in friendly, friendly[:140])
        doc_api = page.evaluate("() => fetch('/api/doctor').then(r => r.json())")
        if doc_api["data"]["libreoffice"].get("bundled"):
            ready_sub = page.inner_text("#ready-sub")
            check("完整版显示全部功能均已内置", "全部功能（含 Word/Excel/PPT 转 PDF）均已内置，打开即用" in ready_sub, ready_sub)
            check("小白自检显示内置便携版 LibreOffice", "已内置便携版 LibreOffice" in friendly, friendly[:180])
        page.click(".tech-details > summary")
        page.wait_for_timeout(220)
        pkg_rows = page.locator("#doctor-packages .pkg-row").count()
        check("展开技术细节可查看内置组件清单",
              page.evaluate("() => document.querySelector('.tech-details').open") and pkg_rows >= 10, f"rows={pkg_rows}")
        page.click(".tech-details > summary")
        page.wait_for_timeout(150)
        # 离线声明：页面中没有任何外部链接
        ext_links = page.eval_on_selector_all("a[href]", "els => els.map(e => e.href).filter(h => h.startsWith('http') && !h.startsWith(location.origin))")
        check("页面无外部链接", len(ext_links) == 0, str(ext_links[:3]))
        page.wait_for_timeout(400)

        # ── 三合一实时换肤：3 风格 × 浅 / 深 = 6 组合 ──
        print("→ 三合一实时换肤（3 风格 × 浅 / 深）")
        init_state = ui_state(page)
        check("默认风格为 editorial 浅色", init_state["style"] == "editorial" and not init_state["dark"]
              and init_state["bodyBg"] == "rgb(250, 246, 238)" and init_state["cardRadius"] == "4px",
              str(init_state["style"]) + " / " + str(init_state["bodyBg"]))
        check("首屏滑动指示器就位（风格 + 主题）", init_state["styleThumbOk"] and init_state["themeThumbOk"]
              and init_state["styleThumbWidth"] > 20, str(init_state["styleThumbWidth"]))

        # (style, theme, paper rgb, card radius, btn radius, display font keyword, meta theme-color)
        combos = [
            ("editorial", "light", "rgb(250, 246, 238)", "4px", "4px", "Georgia", "#FAF6EE"),
            ("editorial", "dark", "rgb(18, 16, 14)", "4px", "4px", "Georgia", "#12100E"),
            ("hardware", "light", "rgb(245, 245, 247)", "16px", "9999px", "-apple-system", "#F5F5F7"),
            ("hardware", "dark", "rgb(0, 0, 0)", "16px", "9999px", "-apple-system", "#000000"),
            ("aurora", "light", "rgb(246, 247, 254)", "12px", "10px", "-apple-system", "#F6F7FE"),
            ("aurora", "dark", "rgb(7, 7, 13)", "12px", "10px", "-apple-system", "#07070D"),
        ]
        for st, th, paper, card_r, btn_r, font_key, meta_c in combos:
            page.click(f'[data-style-option="{st}"]')
            page.click(f'[data-theme-option="{th}"]')
            page.wait_for_timeout(650)
            s = ui_state(page)
            check(f"组合 {st}/{th}：根属性与主题", s["style"] == st and s["dark"] == (th == "dark"),
                  f'{s["style"]}/{s["dark"]}')
            check(f"组合 {st}/{th}：纸色 token", s["bodyBg"] == paper, s["bodyBg"])
            check(f"组合 {st}/{th}：卡片 / 按钮圆角", s["cardRadius"] == card_r and s["btnRadius"] == btn_r,
                  f'{s["cardRadius"]} / {s["btnRadius"]}')
            check(f"组合 {st}/{th}：展示字体", font_key.lower() in s["h1Font"].lower(), s["h1Font"][:48])
            check(f"组合 {st}/{th}：持久化与无障碍状态",
                  s["lsStyle"] == st and s["lsTheme"] == th and s["pressedStyle"] == st and s["pressedTheme"] == th
                  and s["metaColor"].upper() == meta_c, f'{s["lsStyle"]}/{s["lsTheme"]} {s["metaColor"]}')
            check(f"组合 {st}/{th}：滑动指示器跟随激活按钮",
                  s["styleThumbOk"] and s["themeThumbOk"], f'w={s["styleThumbWidth"]}')
            if st == "hardware":
                check(f"hardware/{th}：48px 工程坐标网格", "linear-gradient" in s["bodyBgImage"] and "48px 48px" in s["bodyBgSize"],
                      s["bodyBgSize"])
                expect_col = "rgb(255, 77, 0)" if th == "light" else "rgb(255, 90, 31)"
                check(f"hardware/{th}：信号橙进度线", s["progressColor"] == expect_col, s["progressColor"])
            if st == "aurora":
                check(f"aurora/{th}：径向极光背景", "radial-gradient" in s["bodyBgImage"], s["bodyBgImage"][:40])
                check(f"aurora/{th}：渐变展示标题", "text" in s["h1Clip"] and "gradient" in s["h1Bg"],
                      f'{s["h1Clip"]}')
                check(f"aurora/{th}：玻璃拟态卡片 blur(18px)", "blur(18px)" in s["cardBackdrop"], s["cardBackdrop"])
                check(f"aurora/{th}：紫青渐变进度线", "gradient" in s["progressBg"], s["progressBg"][:44])
                if th == "dark":
                    check("aurora/dark：深空玻璃表面 rgba(17,17,27,.75)", s["cardBg"] == "rgba(17, 17, 27, 0.75)", s["cardBg"])
            if st == "editorial":
                check(f"editorial/{th}：古铜金进度线", s["progressColor"] == "rgb(197, 164, 109)", s["progressColor"])

        # 刷新后通过 localStorage 恢复（防闪烁首帧脚本）
        print("→ 刷新恢复风格 / 主题")
        page.reload(wait_until="networkidle")
        page.wait_for_timeout(400)
        r = ui_state(page)
        check("刷新后恢复 aurora/dark（localStorage + 首帧脚本）",
              r["style"] == "aurora" and r["dark"] and r["bodyBg"] == "rgb(7, 7, 13)"
              and r["lsStyle"] == "aurora" and r["lsTheme"] == "dark", f'{r["style"]}/{r["dark"]}')
        # 回到默认 editorial/light 供后续功能走查与对照截图
        page.click('[data-style-option="editorial"]')
        page.click('[data-theme-option="light"]')
        page.wait_for_timeout(500)

        # ── 滚动进度线 + 粘性顶栏滚动响应 ──
        print("→ 滚动进度线与粘性顶栏")
        page.evaluate("window.scrollTo(0, document.documentElement.scrollHeight)")
        page.wait_for_timeout(350)
        sp = page.evaluate("""() => ({
          scale: new DOMMatrixReadOnly(getComputedStyle(document.querySelector('#scroll-progress')).transform).a,
          scrolled: document.querySelector('#topbar').classList.contains('is-scrolled'),
          sticky: getComputedStyle(document.querySelector('#topbar')).position
        })""")
        check("滚动到底部：进度线推进且顶栏出现发丝描边", sp["scale"] >= 0.85 and sp["scrolled"] and sp["sticky"] == "sticky",
              str(sp))
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(300)
        sp0 = page.evaluate("""() => ({
          scale: new DOMMatrixReadOnly(getComputedStyle(document.querySelector('#scroll-progress')).transform).a,
          scrolled: document.querySelector('#topbar').classList.contains('is-scrolled')
        })""")
        check("回到顶部：进度线归零且顶栏恢复", sp0["scale"] <= 0.02 and not sp0["scrolled"], str(sp0))

        # ── 子标签滑动分段器（Excel / Word / PPT） ──
        print("→ 子标签滑动指示器（Excel / Word / PPT）")
        for group, tab, sub in [("excel", "excel", "excel-summary"), ("word", "word", "word-replace"),
                                ("ppt", "ppt", "ppt-blueprint"), ("ppt", "ppt", "ppt-chart"),
                                ("pdf", "pdf", "pdf-extract")]:
            page.click(f'.nav-item[data-tab="{tab}"]')
            page.wait_for_timeout(250)
            page.click(f'.subtabs[data-group="{group}"] .subtab[data-sub="{sub}"]')
            page.wait_for_timeout(650)
            st_thumb = subtab_thumb(page, group)
            check(f"{group} 子标签滑动指示器对齐「{sub}」", st_thumb["ok"] and st_thumb["active"] == sub, str(st_thumb))
            # 还原到每个工具组的第一个子标签，保持后续功能走查的默认状态
            page.locator(f'.subtabs[data-group="{group}"] .subtab').first.click()
            page.wait_for_timeout(500)
        page.click('.nav-item[data-tab="overview"]')
        page.wait_for_timeout(300)

        shot(page, "01-desktop-overview.png")

        print("→ 一键生成示例文件")
        page.click("#btn-generate-samples")
        page.wait_for_selector("#sample-result .sample-item", timeout=20000)
        n_samples = page.locator("#sample-result .sample-item").count()
        check("生成 13 个示例文件", n_samples == 13, f"实际 {n_samples}")
        sr_text = page.inner_text("#sample-result")
        check("示例已复制到本机 downloads 目录",
              "downloads" in sr_text and ("office-autopilot-samples" in sr_text or "本机下载目录" in sr_text),
              sr_text[:120])
        page.wait_for_timeout(300)
        shot(page, "02-desktop-overview-samples.png")

        print("→ 模板批量生成（Word 示例）")
        page.click('.nav-item[data-tab="batch-fill"]')
        expect(page.locator("#panel-batch-fill")).to_be_visible()
        page.click("#bf-preset-word")
        page.wait_for_selector("#bf-preview-card:not([hidden])", timeout=20000)
        rows = page.locator("#bf-mapping-table tbody tr").count()
        check("识别 6 个占位符映射", rows == 6, f"实际 {rows}")
        fname = page.input_value("#bf-filename")
        check("建议文件名规则含 {{姓名}}", "{{姓名}}" in fname, fname)
        page.wait_for_timeout(200)
        shot(page, "03-desktop-batch-fill-preview.png")
        page.click("#btn-bf-run")
        page.wait_for_selector("#bf-result.result.ok", timeout=30000)
        bf_text = page.inner_text("#bf-result")
        check("批量生成 12 份录用通知书", "12 份" in bf_text and "DOCX" in bf_text, bf_text[:80])
        check("结果卡片显示下载 ZIP 按钮", page.locator("#bf-result .dl-btn").count() >= 1)
        # 真实下载并校验 ZIP
        with page.expect_download(timeout=20000) as dl_info:
            page.click("#bf-result .dl-btn")
        dl = dl_info.value
        tmp_zip = Path(tempfile.mkdtemp()) / dl.suggested_filename
        dl.save_as(str(tmp_zip))
        import zipfile

        with zipfile.ZipFile(tmp_zip) as zf:
            znames = zf.namelist()
        check("下载的 ZIP 含 12 个 docx 且文件名按姓名生成", len(znames) == 12 and any("林晓彤" in n for n in znames), str(znames[:2]))
        page.wait_for_timeout(200)
        shot(page, "04-desktop-batch-fill-result.png")

        print("→ Excel 工具：合并 + 分组汇总")
        page.click('.nav-item[data-tab="excel"]')
        expect(page.locator("#sub-excel-merge")).to_be_visible()
        page.click('[data-sample-fill="excel-merge"]')
        page.wait_for_selector("#dz-excel-merge-files .file-chip", timeout=15000)
        page.wait_for_function("document.querySelectorAll('#dz-excel-merge-files .file-chip').length === 3")
        page.click('[data-action="excel-merge"]')
        page.wait_for_selector("#res-excel-merge.result.ok", timeout=20000)
        check("Excel 合并 3 个文件 → 19 行", "19" in page.inner_text("#res-excel-merge"), page.inner_text("#res-excel-merge")[:60])
        shot(page, "05-desktop-excel-merge.png")
        page.click('.subtabs[data-group="excel"] .subtab[data-sub="excel-summary"]')
        page.click('[data-sample-fill="excel-summary"]')
        page.wait_for_selector("#excel-summary-options:not([hidden])", timeout=20000)
        page.wait_for_function("document.querySelectorAll('#excel-summary-metrics .metric-row').length >= 2")
        page.click('[data-action="excel-summary"]')
        page.wait_for_selector("#res-excel-summary.result.ok", timeout=20000)
        check("Excel 分组汇总生成报表", "汇总完成" in page.inner_text("#res-excel-summary"), page.inner_text("#res-excel-summary")[:60])
        shot(page, "06-desktop-excel-summary.png")

        print("→ Word 工具：预览替换 / 执行替换 / 文档检查")
        page.click('.nav-item[data-tab="word"]')
        page.click('.subtabs[data-group="word"] .subtab[data-sub="word-replace"]')
        page.click('[data-sample-fill="word-replace"]')
        page.wait_for_function("document.querySelectorAll('#dz-word-replace-files .file-chip').length === 2", timeout=15000)
        page.fill("#word-replace-find", "2025")
        page.fill("#word-replace-replace", "2026")
        page.click("#btn-word-replace-preview")
        page.wait_for_selector("#res-word-replace.result.ok", timeout=20000)
        check("Word 预览替换 14 处", "14 处" in page.inner_text("#res-word-replace"), page.inner_text("#res-word-replace")[:80])
        shot(page, "07-desktop-word-replace-preview.png")
        page.click("#btn-word-replace-run")
        page.wait_for_function("document.querySelector('#res-word-replace').textContent.includes('替换完成')", timeout=20000)
        check("Word 执行替换并给出 ZIP 下载", page.locator("#res-word-replace .dl-btn").count() >= 1)
        page.click('.subtabs[data-group="word"] .subtab[data-sub="word-inspect"]')
        page.click('[data-sample-fill="word-inspect"]')
        page.wait_for_selector("#dz-word-inspect-files .file-chip", timeout=15000)
        page.click('[data-action="inspect"]')
        page.wait_for_selector("#res-word-inspect.result.ok", timeout=20000)
        check("文档检查识别占位符与问题", "占位符" in page.inner_text("#res-word-inspect") and "未填充占位符" in page.inner_text("#res-word-inspect"))
        shot(page, "08-desktop-word-inspect.png")

        print("→ PPT 工具：JSON 蓝图生成")
        page.click('.nav-item[data-tab="ppt"]')
        page.click('.subtabs[data-group="ppt"] .subtab[data-sub="ppt-blueprint"]')
        page.wait_for_function("document.querySelector('#bp-text').value.includes('2026 年度业务复盘')", timeout=15000)
        page.click("#btn-bp-run")
        page.wait_for_selector("#res-ppt-blueprint.result.ok", timeout=20000)
        bp_text = page.inner_text("#res-ppt-blueprint")
        check("蓝图生成 7 页 PPT", "7 页" in bp_text, bp_text[:80])
        check("蓝图结果有下载按钮", page.locator("#res-ppt-blueprint .dl-btn").count() >= 1)
        with page.expect_download(timeout=20000) as dl_info2:
            page.click("#res-ppt-blueprint .dl-btn")
        dl2 = dl_info2.value
        tmp2 = Path(tempfile.mkdtemp()) / dl2.suggested_filename
        dl2.save_as(str(tmp2))
        check("下载的 PPTX 是合法 ZIP 容器", tmp2.stat().st_size > 5000 and tmp2.read_bytes()[:2] == b"PK", dl2.suggested_filename)
        shot(page, "09-desktop-ppt-blueprint.png")

        print("→ PPT 工具：Excel → 图表 PPT（原生可编辑图表）")
        page.click('.subtabs[data-group="ppt"] .subtab[data-sub="ppt-chart"]')
        page.wait_for_selector("#sub-ppt-chart", state="visible", timeout=10000)
        page.click('[data-sample-fill="ppt-chart"]')
        page.wait_for_selector("#chart-options:not([hidden])", timeout=20000)
        page.wait_for_function("document.querySelectorAll('#chart-values input').length >= 2", timeout=15000)
        check("图表 PPT 自动识别数值列", page.locator("#chart-values input").count() == 3
              and page.locator("#chart-category").input_value() == "月份",
              f"cat={page.locator('#chart-category').input_value()}")
        check("图表 PPT 预览表格显示前 5 行", page.locator("#chart-preview-table tbody tr").count() == 5)
        page.select_option("#chart-category", "区域")
        page.select_option("#chart-aggregate", "sum")
        page.select_option("#chart-type", "bar")
        page.select_option("#chart-theme", "warm")
        page.wait_for_timeout(150)
        page.click("#btn-chart-run")
        page.wait_for_selector("#res-ppt-chart.result.ok", timeout=25000)
        chart_text = page.inner_text("#res-ppt-chart")
        check("图表 PPT 生成 5 页且含条形图", "5 页" in chart_text and "条形图" in chart_text and "3 个" in chart_text,
              chart_text[:100])
        check("图表 PPT 结果含确定性核心发现", "核心发现" in chart_text and "合计" in chart_text)
        check("图表 PPT 结果有下载按钮", page.locator("#res-ppt-chart .dl-btn").count() >= 1)
        page.locator("#chart-options").scroll_into_view_if_needed()
        page.evaluate("window.scrollBy(0, -110)")
        page.wait_for_timeout(3200)  # 等 Toast 淡出，截图更干净
        shot_tall(page, "excel-chart-ppt.png", 1180)
        publish_doc_shot("excel-chart-ppt.png", "excel-chart-ppt.png")
        with page.expect_download(timeout=20000) as dl_chart_info:
            page.click("#res-ppt-chart .dl-btn")
        dl_chart = dl_chart_info.value
        tmp_chart = Path(tempfile.mkdtemp()) / dl_chart.suggested_filename
        dl_chart.save_as(str(tmp_chart))
        import zipfile as _zip

        with _zip.ZipFile(tmp_chart) as zf:
            chart_parts = [n for n in zf.namelist() if n.startswith("ppt/charts/chart") and n.endswith(".xml")]
            chart_xml = zf.read(chart_parts[0]).decode("utf-8") if chart_parts else ""
        check("图表 PPT 内含原生可编辑图表（ppt/charts/chart*.xml）", bool(chart_parts))
        check("图表 XML 含系列名与缓存数值（非静态图片）", "销售额" in chart_xml and "867.4" in chart_xml,
              str(chart_parts[:1]))

        # ── 07 PDF 工具 ──
        print("→ PDF 工具：拆分抽页 / 中文水印 / 提取表格 / 检查 PDF")
        page.click('.nav-item[data-tab="pdf"]')
        expect(page.locator("#panel-pdf")).to_be_visible()
        page.wait_for_timeout(200)
        page.click('.subtabs[data-group="pdf"] .subtab[data-sub="pdf-split"]')
        page.click('[data-sample-fill="pdf-split"]')
        page.wait_for_selector("#dz-pdf-split-files .file-chip", timeout=20000)
        page.select_option("#pdf-split-mode", "ranges")
        page.fill("#pdf-split-ranges", "1-2,3")
        page.click('[data-action="pdf-split"]')
        page.wait_for_selector("#res-pdf-split.result.ok", timeout=25000)
        split_text = page.inner_text("#res-pdf-split")
        check("PDF 按页码拆分 3 页 → 2 个文件并打包 ZIP", "2 个文件" in split_text and "ZIP" in split_text, split_text[:80])

        page.click('.subtabs[data-group="pdf"] .subtab[data-sub="pdf-watermark"]')
        page.click('[data-sample-fill="pdf-watermark"]')
        page.wait_for_selector("#dz-pdf-watermark-files .file-chip", timeout=20000)
        page.fill("#pdf-wm-text", "内部资料 · 仅供内部使用")
        page.click('[data-action="pdf-watermark"]')
        page.wait_for_selector("#res-pdf-watermark.result.ok", timeout=25000)
        wm_text = page.inner_text("#res-pdf-watermark")
        check("PDF 中文水印应用到 3 页", "3 页" in wm_text and "内部资料" in wm_text, wm_text[:80])
        check("PDF 水印中文使用嵌入字体（优先内置）",
              "已嵌入内置中文字体" in wm_text or "已嵌入系统 CJK 字体" in wm_text, wm_text[:140])
        with page.expect_download(timeout=20000) as dl_wm_info:
            page.click("#res-pdf-watermark .dl-btn")
        dl_wm = dl_wm_info.value
        tmp_wm = Path(tempfile.mkdtemp()) / dl_wm.suggested_filename
        dl_wm.save_as(str(tmp_wm))
        from pypdf import PdfReader as _PdfReader

        wm_reader = _PdfReader(str(tmp_wm))
        wm_page_text = wm_reader.pages[0].extract_text()
        check("下载的水印 PDF 共 3 页且中文水印可提取", len(wm_reader.pages) == 3 and "内部资料" in wm_page_text,
              wm_page_text[-60:])
        page.evaluate("window.scrollTo(0, document.querySelector('.subtabs[data-group=\"pdf\"]').getBoundingClientRect().top + window.scrollY - 90)")
        page.wait_for_timeout(3200)  # 等 Toast 淡出
        shot_tall(page, "pdf-tools.png", 1080)
        publish_doc_shot("pdf-tools.png", "pdf-tools.png")

        page.click('.subtabs[data-group="pdf"] .subtab[data-sub="pdf-extract"]')
        page.click('[data-sample-fill="pdf-extract"]')
        page.wait_for_selector("#dz-pdf-extract-files .file-chip", timeout=20000)
        page.select_option("#pdf-extract-kind", "tables")
        page.click('[data-action="pdf-extract"]')
        page.wait_for_selector("#res-pdf-extract.result.ok", timeout=25000)
        ext_text = page.inner_text("#res-pdf-extract")
        check("PDF 提取表格识别到 2 张表并导出 xlsx", "2 张表格" in ext_text and ".xlsx" in ext_text, ext_text[:80])
        with page.expect_download(timeout=20000) as dl_tbl_info:
            page.click("#res-pdf-extract .dl-btn")
        dl_tbl = dl_tbl_info.value
        tmp_tbl = Path(tempfile.mkdtemp()) / dl_tbl.suggested_filename
        dl_tbl.save_as(str(tmp_tbl))
        check("下载的 PDF 表格 xlsx 为合法 Excel 容器", tmp_tbl.read_bytes()[:2] == b"PK" and tmp_tbl.stat().st_size > 3000)
        page.click('[data-action="pdf-inspect"]')
        page.wait_for_selector("#res-pdf-inspect.result.ok", timeout=20000)
        insp_text = page.inner_text("#res-pdf-inspect")
        check("PDF 检查显示页数 / 元数据 / 逐页文字长度", "3" in insp_text and "元数据" in insp_text and "逐页文字长度" in insp_text, insp_text[:80])

        # ── 08 文件夹监控 ──
        print("→ 文件夹监控：一键示例预设 + 立即扫描 + 后台轮询开关")
        page.click('.nav-item[data-tab="watch"]')
        expect(page.locator("#panel-watch")).to_be_visible()
        page.wait_for_timeout(250)
        page.click("#btn-watch-preset")
        page.wait_for_function("document.querySelectorAll('#watch-rules .wf-item').length === 2", timeout=20000)
        page.wait_for_function("document.querySelectorAll('#watch-history-table tbody tr').length >= 2", timeout=35000)
        watch_hist = page.inner_text("#watch-history-table")
        check("文件夹监控预设生成 2 条规则", page.locator("#watch-rules .wf-item").count() == 2)
        check("一键扫描处理 2 个示例文件（PPT + PDF 水印）",
              "月度销售数据_图表.pptx" in watch_hist and "示例合同_水印.pdf" in watch_hist and "ok 成功" in watch_hist,
              watch_hist[:100])
        watch_evts = page.inner_text("#watch-events")
        check("监控扫描结果卡片显示处理 2 个", "处理 2 个" in watch_evts, watch_evts[:80])
        page.evaluate("window.scrollTo(0, 0)")
        page.wait_for_timeout(3200)  # 等 Toast 淡出
        shot_tall(page, "folder-watch.png", 1500)
        publish_doc_shot("folder-watch.png", "folder-watch.png")
        # 手动扫描一次：指纹去重，已归档文件不再重复处理
        page.click("#btn-watch-scan")
        page.wait_for_function("document.querySelector('#watch-events').textContent.includes('处理 0 个')", timeout=15000)
        check("手动再次扫描按指纹去重（处理 0 个）", "处理 0 个" in page.inner_text("#watch-events"))
        # 启动 / 停止后台轮询
        page.click("#btn-watch-toggle")
        page.wait_for_function("document.querySelector('#watch-status-badge').textContent.includes('运行中')", timeout=8000)
        check("启动后台轮询状态变为运行中", "运行中" in page.inner_text("#watch-status-badge"))
        page.click("#btn-watch-toggle")
        page.wait_for_function("document.querySelector('#watch-status-badge').textContent.includes('未运行')", timeout=8000)
        check("停止后台轮询状态变为未运行", "未运行" in page.inner_text("#watch-status-badge"))

        print("→ 批处理工作流：演练 + 运行")
        page.click('.nav-item[data-tab="workflow"]')
        page.wait_for_function("document.querySelector('#wf-text').value.includes('excel.merge')", timeout=15000)
        page.wait_for_timeout(200)
        shot(page, "10-desktop-workflow-editor.png")
        page.click("#btn-wf-dry")
        page.wait_for_selector("#res-workflow.result.ok", timeout=30000)
        check("工作流演练通过", "校验通过" in page.inner_text("#res-workflow"), page.inner_text("#res-workflow")[:80])
        shot(page, "11-desktop-workflow-dryrun.png")
        page.click("#btn-wf-run")
        page.wait_for_function("document.querySelector('#res-workflow').textContent.includes('执行完成')", timeout=60000)
        wf_text = page.inner_text("#res-workflow")
        check("工作流运行完成并产出 19 个文件", "19" in wf_text, wf_text[:90])
        shot(page, "12-desktop-workflow-result.png")

        # ── v2 三风格对照截图（干净的 Overview 首屏） ──
        print("→ v2 三风格对照截图")
        page.reload(wait_until="networkidle")
        page.wait_for_timeout(900)
        page.click('.nav-item[data-tab="overview"]')
        page.wait_for_timeout(500)
        page.evaluate("window.scrollTo(0, 0)")
        page.click('[data-style-option="editorial"]')
        page.click('[data-theme-option="light"]')
        page.wait_for_timeout(700)
        shot(page, "v2-editorial-light.png")
        publish_doc_shot("v2-editorial-light.png", "editorial-light.png")
        page.click('[data-style-option="hardware"]')
        page.wait_for_timeout(700)
        shot(page, "v2-hardware-light.png")
        page.click('[data-style-option="aurora"]')
        page.click('[data-theme-option="dark"]')
        page.wait_for_timeout(700)
        shot(page, "v2-aurora-dark.png")

        # ── v2 工程手册风 × 模板批量生成结果（胶囊按钮 + 滑动分段器） ──
        print("→ v2 工程手册风批量生成结果截图")
        page.click('[data-style-option="hardware"]')
        page.click('[data-theme-option="light"]')
        page.wait_for_timeout(500)
        page.click('.nav-item[data-tab="batch-fill"]')
        page.wait_for_timeout(250)
        page.click("#bf-preset-word")
        page.wait_for_selector("#bf-preview-card:not([hidden])", timeout=20000)
        page.click("#btn-bf-run")
        page.wait_for_selector("#bf-result.result.ok", timeout=30000)
        page.wait_for_timeout(3200)  # 等 Toast 淡出，截图更干净
        page.locator("#bf-result").scroll_into_view_if_needed()
        page.wait_for_timeout(400)
        shot(page, "v2-batch-fill-hardware.png")
        ctx.close()

        # ======================= 移动端 =======================
        print("→ 移动端（390×844）")
        mctx = browser.new_context(viewport={"width": 390, "height": 844}, device_scale_factor=2, is_mobile=True, has_touch=True, locale="zh-CN")
        mpage = mctx.new_page()
        attach(mpage)
        mpage.goto(base + "/", wait_until="networkidle")
        mpage.wait_for_function("document.querySelector('#doctor-verdict').textContent.includes('依赖')")
        mpage.wait_for_timeout(400)
        shot(mpage, "13-mobile-overview.png")
        shot(mpage, "v2-mobile-editorial.png")
        overflow = mpage.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
        check("移动端首页无横向溢出", overflow <= 1, f"overflow={overflow}px")
        # 移动端同样验证三风格切换与无横向溢出
        for st in ("hardware", "aurora"):
            mpage.click(f'[data-style-option="{st}"]')
            mpage.wait_for_timeout(550)
            ov = mpage.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
            st_ok = mpage.evaluate("document.documentElement.getAttribute('data-style')")
            check(f"移动端切换 {st} 后无横向溢出", ov <= 1 and st_ok == st, f"overflow={ov}px")
        mpage.click('[data-theme-option="dark"]')
        mpage.wait_for_timeout(350)
        m_check = mpage.evaluate("""() => {
          const th = document.querySelector('#style-switcher .seg-thumb').getBoundingClientRect();
          const ac = document.querySelector('#style-switcher .seg-btn.active').getBoundingClientRect();
          return {dark: document.documentElement.classList.contains('dark'),
                  thumbOk: Math.abs(th.left - ac.left) <= 1.5 && Math.abs(th.width - ac.width) <= 1.5};
        }""")
        check("移动端主题切换与滑动指示器生效", m_check["dark"] and m_check["thumbOk"], str(m_check))
        mpage.click('[data-style-option="editorial"]')
        mpage.click('[data-theme-option="light"]')
        mpage.wait_for_timeout(450)

        mpage.click('.nav-item[data-tab="batch-fill"]')
        mpage.click("#bf-preset-word")
        mpage.wait_for_selector("#bf-preview-card:not([hidden])", timeout=20000)
        mpage.wait_for_timeout(300)
        shot(mpage, "14-mobile-batch-fill.png")
        overflow2 = mpage.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
        check("移动端模板生成页无横向溢出", overflow2 <= 1, f"overflow={overflow2}px")
        mpage.click('.nav-item[data-tab="workflow"]')
        mpage.wait_for_function("document.querySelector('#wf-text').value.includes('excel.merge')", timeout=15000)
        mpage.wait_for_timeout(300)
        shot(mpage, "15-mobile-workflow.png")
        for mtab in ("pdf", "watch"):
            mpage.click(f'.nav-item[data-tab="{mtab}"]')
            mpage.wait_for_timeout(450)
            ov = mpage.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
            check(f"移动端 {mtab} 页无横向溢出", ov <= 1, f"overflow={ov}px")
            shot(mpage, f"16-mobile-{mtab}.png")
        mpage.click('.nav-item[data-tab="ppt"]')
        mpage.click('.subtabs[data-group="ppt"] .subtab[data-sub="ppt-chart"]')
        mpage.wait_for_timeout(450)
        ov = mpage.evaluate("document.documentElement.scrollWidth - document.documentElement.clientWidth")
        check("移动端 PPT 图表子标签无横向溢出", ov <= 1, f"overflow={ov}px")
        mctx.close()
        browser.close()

    # ---------------- 汇总 ----------------
    summary = {
        "url": base,
        "checks_total": len(checks),
        "checks_passed": sum(1 for c in checks if c["ok"]),
        "failed_checks": [c for c in checks if not c["ok"]],
        "console_errors": console_errors,
        "page_errors": page_errors,
        "failed_requests": failed_requests,
        "bad_responses": bad_responses,
        "external_requests": external_requests,
        "screenshots": shots,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    out_json = out_dir / "verify-report.json"
    out_json.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    ok = (not summary["failed_checks"] and not console_errors and not page_errors
          and not failed_requests and not bad_responses and not external_requests)
    print("\n结果：" + ("全部通过 ✓" if ok else "存在失败 ✗"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
