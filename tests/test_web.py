import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

from server import create_app


def _post_json(client, url, body):
    return client.post(url, json=body)


# ---------------------------------------------------------------------------
# 页面与静态资源（离线、无外部链接）
# ---------------------------------------------------------------------------
def test_index_and_static_assets_no_external_links(app_env):
    c = app_env["client"]
    r = c.get("/")
    assert r.status_code == 200
    html = r.get_data(as_text=True)
    assert "OfficeAutoPilot" in html and "办公自动驾驶" in html
    for bad in ["http://", "https://", "googleapis", "cdn.jsdelivr", "unpkg", "cdnjs", "fonts.googleapis"]:
        assert bad not in html, f"页面不应引用外部资源: {bad}"
    assert "/static/styles.css" in html and "/static/app.js" in html

    css = c.get("/static/styles.css")
    assert css.status_code == 200
    css_text = css.get_data(as_text=True)
    assert "@import" not in css_text and "http://" not in css_text and "https://" not in css_text
    assert "#1B4332" in css_text and "#F7F6F2" in css_text

    js = c.get("/static/app.js")
    assert js.status_code == 200
    js_text = js.get_data(as_text=True)
    assert "fetch(" in js_text and "http://" not in js_text and "https://" not in js_text


def test_ui_design_system_switcher_assets(app_env):
    """三合一实时换肤（3 风格 × 浅 / 深）的静态资产与无障碍结构。"""
    c = app_env["client"]
    html = c.get("/").get_data(as_text=True)
    # 根属性与首帧恢复脚本（localStorage 持久化，防闪烁）
    assert '<html lang="zh-CN" data-style="editorial">' in html
    assert 'oap_style' in html and 'oap_theme' in html
    assert 'localStorage.getItem' in html and 'meta name="theme-color"' in html
    assert 'viewport-fit=cover' in html
    # 滚动进度线 + 粘性顶栏 + 三风格切换器 + 浅深切换
    assert 'id="scroll-progress"' in html and 'id="topbar"' in html
    assert 'id="style-switcher"' in html and 'aria-label="设计风格切换"' in html
    for style in ("editorial", "hardware", "aurora"):
        assert f'data-style-option="{style}"' in html
    assert 'data-theme-option="light"' in html and 'data-theme-option="dark"' in html
    assert html.count('class="subtab-thumb"') == 4  # Excel / Word / PPT / PDF 子标签滑动指示器
    assert 'class="cta-arrow"' in html

    css = c.get("/static/styles.css").get_data(as_text=True)
    # 6 组风格 × 主题 token
    for token in [
        "#FAF6EE", "#FFFDF9", "#1B4332", "#C5A46D", "#12100E", "#1B1815", "#52B788",
        "#F5F5F7", "#FFFFFF", "#FF4D00", "#000000", "#1D1D1F", "#FF5A1F", "#30D158",
        "#07070D", "#11111B", "#7C3AED", "#F6F7FE", "#8B5CF6", "#22D3EE",
        'html[data-style="editorial"]', 'html[data-style="hardware"]', 'html[data-style="aurora"]',
        "--radius-card", "--radius-btn", "--font-display", "--ease", "cubic-bezier(0.22, 1, 0.36, 1)",
        "backdrop-filter", "blur(18px)", "prefers-reduced-motion",
        "inset 0 1px 0 rgba(255,255,255,0.45)", "scale(0.97)", "translateX(4px)", "scaleX(0)",
        "48px 48px", "background-clip: text", ".seg-thumb", ".subtab-thumb", ".scroll-progress-bar",
    ]:
        assert token in css, f"CSS 缺少设计 token / 规则: {token}"
    assert "@import" not in css and "http://" not in css and "https://" not in css

    js = c.get("/static/app.js").get_data(as_text=True)
    for token in ["oap_style", "oap_theme", "data-style-option", "data-theme-option",
                  "positionThumb", "getBoundingClientRect", "scroll-progress", "is-scrolled",
                  "refreshThumbs", "aria-pressed"]:
        assert token in js, f"JS 缺少换肤 / 滑动指示器逻辑: {token}"
    assert "http://" not in js and "https://" not in js


def test_health_doctor_and_404(app_env):
    c = app_env["client"]
    h = c.get("/api/health").get_json()
    assert h["ok"] is True and h["data"]["zero_ai"] is True and h["data"]["offline"] is True
    d = c.get("/api/doctor").get_json()
    assert d["ok"] is True and d["data"]["all_required_ok"] is True
    nf = c.get("/api/nope")
    assert nf.status_code == 404 and nf.get_json()["ok"] is False


def test_overview_open_box_friendly_doctor_ui(app_env):
    """v1.1.1：开箱即用绿色横幅 + 技术细节折叠区 + 小白友好自检。"""
    c = app_env["client"]
    html = c.get("/").get_data(as_text=True)
    assert "开箱即用 · 无需安装 Python / Office，所有运行环境已内置" in html
    assert "技术细节 · 内置组件与环境自检（普通用户无需查看）" in html
    assert "<details" in html and "<summary>" in html
    assert 'class="ready-banner"' in html and 'id="doctor-friendly"' in html
    assert "已内置中文字体" in html or "内置中文字体" in html
    assert "v1.1.2" in html
    js = c.get("/static/app.js").get_data(as_text=True)
    assert "全部功能（含 Word/Excel/PPT 转 PDF）均已内置，打开即用" in js
    assert "已内置中文字体" in js and "已内置便携版 LibreOffice" in js
    css = c.get("/static/styles.css").get_data(as_text=True)
    assert ".ready-banner" in css and ".tech-details" in css and ".friendly-row" in css
    d = c.get("/api/doctor").get_json()["data"]
    assert d["pdf"]["watermark_font"]["bundled"] is True
    assert d["pdf"]["font_bundled"] is True
    assert "bundled" in d["libreoffice"]
    assert d["libreoffice"]["source"] in (None, "bundled", "system", "env")


# ---------------------------------------------------------------------------
# 示例与上传
# ---------------------------------------------------------------------------
def test_samples_generate_and_download(app_env):
    c = app_env["client"]
    r = c.get("/api/samples").get_json()
    assert r["ok"] is True and r["data"]["count"] == 0
    # 下载不存在的示例
    assert c.get("/api/sample-download/不存在.xlsx").status_code == 400

    g = c.post("/api/samples/generate").get_json()
    assert g["ok"] is True
    data = g["data"]
    assert data["count"] == 13 and data["job_id"]
    assert data["downloads_dir"] == str(app_env["downloads"])
    assert (app_env["downloads"] / "员工名单.xlsx").exists()
    assert (app_env["downloads"] / "录用通知书模板.docx").exists()
    assert len(list(app_env["downloads"].glob("*"))) == 13

    g2 = c.get("/api/samples").get_json()["data"]
    assert g2["job_id"] == data["job_id"] and g2["count"] == 13
    d = c.get("/api/sample-download/员工名单.xlsx")
    assert d.status_code == 200 and len(d.data) > 1000
    assert c.get("/api/sample-download/..%2Fsecret.txt").status_code in (400, 404)

    # 示例任务里的文件可直接用于后续接口
    sj = data["job_id"]
    p = c.post("/api/batch-fill/preview", json={"template_job_id": sj, "data_job_id": sj,
                                               "template": "录用通知书模板.docx", "data": "员工名单.xlsx"})
    pj = p.get_json()
    assert pj["ok"] is True
    assert pj["data"]["template"]["count"] == 6
    assert pj["data"]["unmapped"] == []
    assert pj["data"]["filename_pattern"].endswith(".docx")
    assert "{{姓名}}" in pj["data"]["filename_pattern"]

    bp = c.get("/api/ppt/blueprint/sample").get_json()["data"]
    assert bp["blueprint"]["title"] == "2026 年度业务复盘"
    assert set(bp["themes"].keys()) == {"slate", "warm", "mono"}


def test_upload_append_and_validation(app_env, samples):
    c = app_env["client"]
    with open(samples / "员工名单.xlsx", "rb") as f:
        r = c.post("/api/upload", data={"files": (f, "员工名单.xlsx")}, content_type="multipart/form-data")
    assert r.status_code == 200
    j = r.get_json()["data"]
    job_id = j["job_id"]
    assert j["files"][0]["name"] == "员工名单.xlsx" and j["files"][0]["kind"] == "xlsx"

    with open(samples / "多部门月报_A.xlsx", "rb") as f1, open(samples / "员工名单.xlsx", "rb") as f2:
        r2 = c.post("/api/upload", data={"job_id": job_id, "files": [(f1, "多部门月报_A.xlsx"), (f2, "员工名单.xlsx")]},
                    content_type="multipart/form-data")
    assert r2.status_code == 200
    names = sorted(f["name"] for f in r2.get_json()["data"]["files"])
    assert names == sorted(["多部门月报_A.xlsx", "员工名单.xlsx"])
    assert r2.get_json()["data"]["job_id"] == job_id

    # 不支持的类型
    r3 = c.post("/api/upload", data={"files": (io.BytesIO(b"x"), "evil.exe")}, content_type="multipart/form-data")
    assert r3.status_code == 400 and r3.get_json()["error"]["code"] == "unsupported_file_type"
    # 没文件
    r4 = c.post("/api/upload", data={}, content_type="multipart/form-data")
    assert r4.status_code == 400
    # 非法 job_id
    r5 = c.post("/api/upload", data={"job_id": "../evil", "files": (io.BytesIO(b"x"), "a.csv")},
                content_type="multipart/form-data")
    assert r5.status_code == 400
    # 引用不存在的文件
    r6 = c.post("/api/inspect", json={"job_id": job_id, "file": "nope.docx"})
    assert r6.status_code == 400 and r6.get_json()["error"]["code"] == "file_not_found"
    r7 = c.post("/api/inspect", json={"job_id": "../x", "file": "a.csv"})
    assert r7.status_code == 400


# ---------------------------------------------------------------------------
# 表格预览 / 检查
# ---------------------------------------------------------------------------
def test_table_preview_and_inspect(app_env, sample_job):
    c = app_env["client"]
    sj, _files = sample_job
    r = c.post("/api/table/preview", json={"job_id": sj, "file": "员工名单.xlsx"}).get_json()["data"]
    assert r["columns"][1] == "姓名" and r["total_rows"] == 12 and len(r["preview"]) == 5

    info = c.post("/api/inspect", json={"job_id": sj, "file": "录用通知书模板.docx"}).get_json()["data"]
    assert info["valid"] is True and "姓名" in info["placeholders"]["names"]
    assert info["name"] == "录用通知书模板.docx"


# ---------------------------------------------------------------------------
# 模板批量生成
# ---------------------------------------------------------------------------
def test_batch_fill_run_and_download(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    r = c.post("/api/batch-fill/run", json={
        "template_job_id": sj, "data_job_id": sj, "template": "录用通知书模板.docx", "data": "员工名单.xlsx",
        "filename_pattern": "录用通知书_{{姓名}}.docx", "limit": 3, "mapping": {"姓名": "姓名", "入职日期": "入职日期"},
    })
    assert r.status_code == 200
    d = r.get_json()["data"]
    assert d["generated"] == 3 and d["filler"] == "docxtpl"
    assert d["files"][0]["name"] == "录用通知书_林晓彤.docx"
    url = d["downloads"][0]["url"]
    dl = c.get(url)
    assert dl.status_code == 200 and dl.data[:2] == b"PK"
    zf = zipfile.ZipFile(io.BytesIO(dl.data))
    assert len(zf.namelist()) == 3
    # 单个文件也可下载
    one = c.get(d["files"][0]["url"])
    assert one.status_code == 200 and one.data[:2] == b"PK"
    jobs = c.get("/api/jobs").get_json()["data"]["jobs"]
    assert jobs[0]["kind"] == "batch_fill"

    # 手工取消映射：占位符保留，给出告警
    r2 = c.post("/api/batch-fill/run", json={
        "template_job_id": sj, "data_job_id": sj, "template": "录用通知书模板.docx", "data": "员工名单.xlsx",
        "mapping": {"姓名": ""}, "limit": 1, "filename_pattern": "x_{{序号}}.docx",
    }).get_json()["data"]
    assert "姓名" in r2["unmapped_placeholders"]
    assert any("姓名" in w for w in r2["warnings"])


def test_batch_fill_errors(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    r = c.post("/api/batch-fill/preview", json={"template_job_id": sj, "data_job_id": sj,
                                               "template": "员工手册_2025版.docx", "data": "员工名单.xlsx"})
    assert r.status_code == 400 and r.get_json()["error"]["code"] == "no_placeholders"
    r2 = c.post("/api/batch-fill/run", json={"template_job_id": sj, "data_job_id": sj,
                                            "template": "录用通知书模板.docx", "data": "员工名单.xlsx",
                                            "mapping": {"姓名": "错误列"}})
    assert r2.status_code == 400 and r2.get_json()["error"]["code"] == "invalid_mapping"
    r3 = c.post("/api/batch-fill/preview", json={"template_job_id": sj, "data_job_id": sj})
    assert r3.status_code == 400 and r3.get_json()["error"]["code"] == "missing_field"
    r4 = c.post("/api/batch-fill/run", data="not json", content_type="application/json")
    assert r4.status_code == 400 and r4.get_json()["error"]["code"] == "invalid_json"


# ---------------------------------------------------------------------------
# Excel / Word / PPT 接口
# ---------------------------------------------------------------------------
def test_excel_endpoints(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    refs = [{"job_id": sj, "file": n} for n in ["多部门月报_A.xlsx", "多部门月报_B.xlsx", "客户回款_C.csv"]]

    m = c.post("/api/excel/merge", json={"inputs": refs, "mode": "vertical"}).get_json()["data"]
    assert m["rows"] == 19 and c.get(m["downloads"][0]["url"]).status_code == 200
    m2 = c.post("/api/excel/merge", json={"inputs": refs[:2], "mode": "sheets"}).get_json()["data"]
    assert len(m2["sheets"]) == 2

    merged_path = Path(app_env["data"]) / "outputs" / sj / "excel_merge" / "合并结果.xlsx"
    assert merged_path.exists()
    clean = c.post("/api/excel/clean", json={"job_id": sj, "file": "多部门月报_A.xlsx",
                                             "dedupe_keys": ["记录编号"], "normalize_dates": True,
                                             "normalize_numbers": True}).get_json()["data"]
    assert clean["rows_before"] == 9 and clean["rows_after"] == 7 and clean["removed_duplicates"] == 1
    assert clean["downloads"][0]["name"] == "清洗结果.xlsx"

    summ = c.post("/api/excel/summary", json={"inputs": refs, "group_by": "部门",
                                              "metrics": [{"column": "收入", "agg": "sum"}]}).get_json()["data"]
    assert summ["groups"] >= 5 and c.get(summ["downloads"][0]["url"]).status_code == 200

    split = c.post("/api/excel/split", json={"job_id": sj, "file": "多部门月报_A.xlsx", "column": "部门"}).get_json()["data"]
    assert len(split["groups"]) == 5 and c.get(split["downloads"][0]["url"]).data[:2] == b"PK"

    bad = c.post("/api/excel/split", json={"job_id": sj, "file": "多部门月报_A.xlsx", "column": "无此列"})
    assert bad.status_code == 400 and bad.get_json()["error"]["code"] == "column_not_found"
    bad2 = c.post("/api/excel/summary", json={"inputs": refs})
    assert bad2.status_code == 400
    bad3 = c.post("/api/excel/merge", json={"inputs": []})
    assert bad3.status_code == 400


def test_word_endpoints(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    refs = [{"job_id": sj, "file": n} for n in ["员工手册_2025版.docx", "培训通知_2025版.docx"]]

    dry = c.post("/api/word/replace", json={"inputs": refs, "find": "2025", "replace": "2026", "dry_run": True}).get_json()["data"]
    assert dry["dry_run"] is True and dry["total_replacements"] == 14 and dry["downloads"] == []
    res = c.post("/api/word/replace", json={"inputs": refs, "find": "2025", "replace": "2026"}).get_json()["data"]
    assert res["total_replacements"] == 14 and res["downloads"][0]["name"].endswith(".zip")
    assert c.get(res["downloads"][0]["url"]).data[:2] == b"PK"

    m = c.post("/api/word/merge", json={"inputs": refs, "page_break": False}).get_json()["data"]
    assert m["merged"] == 2 and m["page_break"] is False
    assert c.get(m["downloads"][0]["url"]).status_code == 200

    t = c.post("/api/word/extract-tables", json={"inputs": [{"job_id": sj, "file": "录用通知书模板.docx"}]}).get_json()["data"]
    assert t["count"] == 1 and t["downloads"][0]["name"] == "Word表格提取.xlsx"

    im = c.post("/api/word/extract-images", json={"job_id": sj, "file": "录用通知书模板.docx"}).get_json()["data"]
    assert im["count"] == 1 and im["downloads"][0]["name"].endswith(".zip")
    assert c.get(im["downloads"][0]["url"]).data[:2] == b"PK"

    bad = c.post("/api/word/replace", json={"inputs": refs, "find": "", "replace": "x"})
    assert bad.status_code == 400 and bad.get_json()["error"]["code"] == "empty_find"
    bad2 = c.post("/api/word/replace", json={"inputs": refs, "find": "(", "replace": "x", "regex": True})
    assert bad2.status_code == 400 and bad2.get_json()["error"]["code"] == "invalid_regex"
    bad3 = c.post("/api/word/merge", json={"inputs": [{"job_id": sj, "file": "员工名单.xlsx"}]})
    assert bad3.status_code == 400


def test_ppt_endpoints(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    ref = {"job_id": sj, "file": "季度汇报模板.pptx"}

    rep = c.post("/api/ppt/replace", json={"inputs": [ref], "find": "经营汇报", "replace": "业务汇报"}).get_json()["data"]
    assert rep["total_replacements"] == 1 and c.get(rep["downloads"][0]["url"]).data[:2] == b"PK"

    ext = c.post("/api/ppt/extract", json={"inputs": [ref], "format": "both"}).get_json()["data"]
    assert ext["slides_count"] == 4
    zf = zipfile.ZipFile(io.BytesIO(c.get(ext["downloads"][0]["url"]).data))
    assert sorted(zf.namelist()) == ["PPT大纲.md", "PPT大纲.xlsx"]
    ext_md = c.post("/api/ppt/extract", json={"inputs": [ref], "format": "md"}).get_json()["data"]
    assert c.get(ext_md["downloads"][0]["url"]).data.decode("utf-8").startswith("# 演示文稿大纲")

    m = c.post("/api/ppt/merge", json={"inputs": [ref, ref]}).get_json()["data"]
    assert m["slides"] == 8 and c.get(m["downloads"][0]["url"]).status_code == 200

    bp = {"title": "接口测试演示", "theme": "mono", "slides": [
        {"type": "cover", "title": "接口测试演示", "subtitle": "API 冒烟"},
        {"type": "kpi", "title": "指标", "items": [{"label": "营收", "value": "¥100 万", "delta": "+10%"}]},
        {"type": "table", "title": "明细", "columns": ["项", "值"], "rows": [["A", "1"]]},
        {"type": "closing", "title": "谢谢"},
    ]}
    b = c.post("/api/ppt/blueprint", json={"blueprint": bp, "theme": "warm"}).get_json()["data"]
    assert b["slides"] == 4 and b["theme"] == "warm"
    dl = c.get(b["downloads"][0]["url"])
    assert dl.status_code == 200 and dl.data[:2] == b"PK"

    bad = c.post("/api/ppt/blueprint", json={"blueprint_text": "{not json"})
    assert bad.status_code == 400 and bad.get_json()["error"]["code"] == "invalid_blueprint"
    bad2 = c.post("/api/ppt/blueprint", json={"blueprint": {"title": "", "slides": []}})
    assert bad2.status_code == 400 and bad2.get_json()["error"]["code"] == "invalid_blueprint"
    bad3 = c.post("/api/ppt/blueprint", json={})
    assert bad3.status_code == 400


# ---------------------------------------------------------------------------
# 工作流 / PDF / 下载安全
# ---------------------------------------------------------------------------
def test_workflows_crud_and_run(app_env, sample_job):
    c = app_env["client"]
    w = c.get("/api/workflows").get_json()["data"]
    assert len(w["builtin"]) == 1 and w["user"] == []
    builtin_recipe = w["builtin"][0]["recipe"]

    # 校验并演练（不落盘）
    dry = c.post("/api/workflow/run", json={"id": "builtin-sample", "use_samples": True, "dry_run": True}).get_json()["data"]
    assert dry["dry_run"] is True and len(dry["steps"]) == 6 and dry["downloads"] == []
    assert not list((Path(app_env["data"]) / "outputs").rglob("06_季度汇报.pptx"))

    # 真正运行内置示例
    run = c.post("/api/workflow/run", json={"recipe": builtin_recipe, "use_samples": True}).get_json()["data"]
    assert len(run["steps"]) == 6 and len(run["downloads"]) == 19
    first = run["downloads"][0]
    assert c.get(first["url"]).status_code == 200
    wf_files = [d for d in run["downloads"] if d["name"].endswith(".pptx")]
    assert wf_files and c.get(wf_files[0]["url"]).data[:2] == b"PK"

    # 保存 / 列出 / 删除
    save = c.post("/api/workflows", json={"name": "我的流程", "recipe": {"name": "x", "steps": [{"op": "inspect", "inputs": ["员工名单.xlsx"]}]}})
    assert save.status_code == 200
    wid = save.get_json()["data"]["saved"]["id"]
    assert save.get_json()["data"]["saved"]["name"] == "我的流程"
    user = c.get("/api/workflows").get_json()["data"]["user"]
    assert len(user) == 1 and user[0]["id"] == wid
    # 保存非法配方
    assert c.post("/api/workflows", json={"name": "bad", "recipe": {"steps": [{"op": "rm -rf"}]}}).status_code == 400
    assert c.post("/api/workflows", json={"name": "", "recipe": {"steps": []}}).status_code == 400

    # 用上传的文件运行自定义流程
    sj, _ = sample_job
    custom = {"name": "自定义", "steps": [
        {"op": "word.merge", "inputs": ["员工手册_2025版.docx", "培训通知_2025版.docx"], "output": "out/合并.docx"},
        {"op": "inspect", "inputs": ["out/合并.docx"]},
    ]}
    r = c.post("/api/workflow/run", json={"recipe": custom, "job_id": sj, "use_samples": False}).get_json()["data"]
    assert len(r["steps"]) == 2 and r["steps"][1]["summary"] == "检查 1 个文件"
    assert r["downloads"][0]["name"] == "合并.docx"
    assert c.get(r["downloads"][0]["url"]).status_code == 200

    # 失败流程返回 400 并说明是哪一步
    failing = {"name": "失败", "steps": [
        {"op": "excel.merge", "inputs": ["多部门月报_A.xlsx"], "output": "out/a.xlsx"},
        {"op": "word.merge", "inputs": ["没有这个.docx"], "output": "out/b.docx"},
    ]}
    rf = c.post("/api/workflow/run", json={"recipe": failing, "job_id": sj})
    assert rf.status_code == 400
    err = rf.get_json()["error"]
    assert err["code"] == "workflow_failed" and "第 2 步" in err["message"]

    d = c.delete("/api/workflows/" + wid)
    assert d.status_code == 200 and c.get("/api/workflows").get_json()["data"]["user"] == []
    assert c.delete("/api/workflows/builtin-sample").status_code == 400
    assert c.delete("/api/workflows/nonexistent").status_code == 400


def test_convert_pdf_endpoint_honest_message(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    from engine.convert import get_libreoffice_status

    r = c.post("/api/convert/pdf", json={"inputs": [{"job_id": sj, "file": "员工名单.xlsx"}]})
    if get_libreoffice_status()["available"]:
        assert r.status_code == 200
        j = r.get_json()["data"]
        assert j["converted"] == 1 and j["downloads"][0]["name"].endswith(".pdf")
    else:
        assert r.status_code == 400
        err = r.get_json()["error"]
        assert err["code"] == "libreoffice_not_found" and "LibreOffice" in err["message"]


def test_download_security_and_outputs(app_env, sample_job):
    c = app_env["client"]
    sj, _ = sample_job
    c.post("/api/batch-fill/run", json={"template_job_id": sj, "data_job_id": sj,
                                        "template": "录用通知书模板.docx", "data": "员工名单.xlsx", "limit": 1})
    assert c.get(f"/api/download/{sj}/../../server.py").status_code in (400, 404)
    assert c.get(f"/api/download/{sj}/nope/none.xlsx").status_code == 404
    assert c.get("/api/download/../server.py").status_code in (400, 404)
    logs = c.get("/api/jobs").get_json()["data"]["jobs"]
    assert logs and logs[0]["kind"] == "batch_fill"
    assert logs[0]["downloads"][0]["url"].startswith("/api/download/")


def test_app_factory_separate_data_dirs(tmp_path):
    a = create_app(data_dir=tmp_path / "a", downloads_dir=tmp_path / "dl_a", testing=True).test_client()
    b = create_app(data_dir=tmp_path / "b", downloads_dir=None, testing=True).test_client()
    a.post("/api/workflows", json={"name": "A", "recipe": {"steps": [{"op": "inspect", "inputs": ["x"]}]}})
    assert len(a.get("/api/workflows").get_json()["data"]["user"]) == 1
    assert b.get("/api/workflows").get_json()["data"]["user"] == []
