from __future__ import annotations

import io
import json
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pytest
from docx.shared import Inches as DocxInches
from fastapi.testclient import TestClient
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from office_autopilot import runtime
from office_autopilot.config import AppConfig
from office_autopilot.core import converter, fonts
from office_autopilot.core import word_template
from office_autopilot.core.doc_tools import merge_ppt_decks, merge_word_docs
from office_autopilot.core.excel_ops import aggregate_excel, clean_excel, preview_excel
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.docs import ConvertParams, MergePptParams, MergeWordParams
from office_autopilot.models.excel import AggregationSpec, ExcelAggregateParams, ExcelCleanParams
from office_autopilot.models.template import WordRenderParams
from office_autopilot.web.app import create_app

REPO_ROOT = Path(__file__).resolve().parents[1]
RECIPES_DIR = REPO_ROOT / "src" / "office_autopilot" / "resources" / "recipes"


def _client(tmp_path: Path) -> TestClient:
    cfg = AppConfig(
        base_dir=tmp_path,
        runs_dir=tmp_path / "runs",
        recipes_dir=RECIPES_DIR,
        user_recipes_dir=tmp_path / "user_recipes",
        watcher_dir=tmp_path / "watcher_data",
    )
    return TestClient(create_app(cfg))


def _make_chart_pptx(path: Path, title: str) -> Path:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(6), Inches(0.6))
    box.text_frame.text = title
    cdata = CategoryChartData()
    cdata.categories = ["Q1", "Q2", "Q3"]
    cdata.add_series("销售额", [10, 20, 30])
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(6), Inches(4), cdata)
    prs.save(path)
    return path


def _poll(client: TestClient, run_id: str, timeout: float = 20.0) -> dict:
    import time

    deadline = time.time() + timeout
    while time.time() < deadline:
        d = client.get(f"/api/runs/{run_id}").json()
        if d["status"] not in {"queued", "running"}:
            return d
        time.sleep(0.05)
    raise TimeoutError("run did not finish")


# ===========================================================================
# Bug #1 — PPT merge with native charts must not leave dangling rIds
# ===========================================================================
def test_bug1_merge_ppt_with_native_charts_no_dangling_rid(tmp_path: Path):
    p1 = _make_chart_pptx(tmp_path / "a.pptx", "Deck A")
    p2 = _make_chart_pptx(tmp_path / "b.pptx", "Deck B")
    sb = RunSandbox.create(tmp_path / "runs", "docs.merge_ppt")
    rep = merge_ppt_decks([p1, p2], MergePptParams(), sb)
    assert rep.status == "success", rep
    assert any(w.code == "PPT_MERGE_SKIPPED" and "图表" in w.message for w in rep.warnings)
    out = Path(rep.primary_output)

    # python-pptx must reopen the merged deck without KeyError on dangling relationships
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    # Every r:id / r:embed / r:link on every slide must resolve to a real relationship
    for slide in prs.slides:
        rel_ids = set(slide.part.rels.keys())
        for node in slide._element.iter():
            for attr_name, val in node.attrib.items():
                if attr_name.endswith("}embed") or attr_name.endswith("}link") or attr_name.endswith("}id"):
                    assert val in rel_ids, f"dangling {attr_name}={val} on slide"
    # The first deck's native chart stays intact; the second deck's chart was skipped with a warning
    assert any(sh.has_chart for sh in prs.slides[0].shapes)
    assert not any(sh.has_chart for sh in prs.slides[1].shapes)

    # XML check: no <c:chart r:id=...> left in slide2.xml without rels entry
    with zipfile.ZipFile(out) as zf:
        s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "<c:chart" not in s2
        rels2 = zf.read("ppt/slides/_rels/slide2.xml.rels").decode("utf-8")
        assert "chart" not in rels2


# ===========================================================================
# Bug #2 — wheel contains static/recipes/fonts and works after non-editable install
# ===========================================================================
def test_bug2_wheel_packaging_and_non_editable_install(tmp_path: Path):
    dist = tmp_path / "dist"
    proc = subprocess.run(
        [sys.executable, "-m", "pip", "wheel", "--no-deps", "--no-build-isolation", "-w", str(dist), str(REPO_ROOT)],
        capture_output=True, text=True, timeout=240,
    )
    assert proc.returncode == 0, proc.stderr[-2000:]
    wheels = list(dist.glob("office_autopilot-2.0.0-*.whl"))
    assert wheels, "wheel not built"
    with zipfile.ZipFile(wheels[0]) as zf:
        names = zf.namelist()
        for required in (
            "office_autopilot/resources/static/index.html",
            "office_autopilot/resources/static/css/app.css",
            "office_autopilot/resources/static/js/app.js",
            "office_autopilot/resources/static/js/views/pdf.js",
            "office_autopilot/resources/static/js/views/watch.js",
            "office_autopilot/resources/recipes/monthly_report_flow.yaml",
            "office_autopilot/resources/recipes/hr_batch_docs_flow.yaml",
            "office_autopilot/resources/recipes/form_collect_flow.yaml",
            "office_autopilot/resources/fonts/wqy-zenhei.ttc",
            "office_autopilot/resources/sample_data/示例合同.pdf",
            "office_autopilot/_vendor/officekit/core.py",
            "office_autopilot/_vendor/officekit/LICENSE",
        ):
            assert required in names, f"missing in wheel: {required}"

    # Install the wheel (no deps) into an isolated target dir and import it in a fresh interpreter
    site = tmp_path / "site"
    proc2 = subprocess.run(
        [sys.executable, "-m", "pip", "install", "--no-deps", "--target", str(site), str(wheels[0])],
        capture_output=True, text=True, timeout=120,
    )
    assert proc2.returncode == 0, proc2.stderr[-2000:]

    probe = """
import json, sys
from pathlib import Path
from fastapi.testclient import TestClient
from office_autopilot.config import AppConfig
from office_autopilot.core.pipeline_engine import list_recipes
from office_autopilot import runtime
from office_autopilot.web.app import create_app

tmp = Path(sys.argv[1])
cfg = AppConfig(base_dir=tmp, runs_dir=tmp / "runs", user_recipes_dir=tmp / "user_recipes", watcher_dir=tmp / "watch")
recipes = list_recipes(cfg)
client = TestClient(create_app(cfg))
r_home = client.get("/")
r_caps = client.get("/api/system/capabilities")
print(json.dumps({
    "version": __import__("office_autopilot").__version__,
    "home": r_home.status_code,
    "recipes": sorted(x["id"] for x in recipes),
    "caps": r_caps.status_code,
    "cjk_font_bundled": r_caps.json().get("cjk_font_bundled"),
    "static_dir": str(runtime.get_static_dir()),
}))
"""
    env = dict(os.environ)
    env["PYTHONPATH"] = str(site)
    # Run from an unrelated cwd so nothing resolves via the repo src tree
    proc3 = subprocess.run(
        [sys.executable, "-c", probe, str(tmp_path / "data")],
        capture_output=True, text=True, timeout=60, cwd=str(tmp_path), env=env,
    )
    assert proc3.returncode == 0, proc3.stderr[-2000:]
    data = json.loads(proc3.stdout.strip().splitlines()[-1])
    assert data["version"] == "2.0.0"
    assert data["home"] == 200 and data["caps"] == 200
    assert data["recipes"] == ["form_collect_flow", "hr_batch_docs_flow", "monthly_report_flow"]
    assert str(site) in data["static_dir"]
    assert data["cjk_font_bundled"] is True


# ===========================================================================
# Bug #3 — CSV embedded newlines and delimiter sniffing
# ===========================================================================
def test_bug3_csv_embedded_newline_and_delimiters(tmp_path: Path):
    csv_p = tmp_path / "notes.csv"
    for newline in ("\n", "\r\n"):
        note = f"line1{newline}line2"
        csv_p.write_text(f'id,note{newline}1,"{note}"{newline}2,ok{newline}', encoding="utf-8", newline="")
        prev = preview_excel(csv_p)
        assert prev["columns"] == ["id", "note"]
        assert prev["sample_rows"][0]["note"] == note

    semi = tmp_path / "semi.csv"
    semi.write_text("部门;姓名;金额\n华东;张三;1200\n华北;李四;1800\n", encoding="utf-8")
    prev2 = preview_excel(semi)
    assert prev2["columns"] == ["部门", "姓名", "金额"]
    assert prev2["total_rows"] == 2

    tsv = tmp_path / "tab.csv"
    tsv.write_text("a\tb\n1\t2\n", encoding="utf-8")
    assert preview_excel(tsv)["columns"] == ["a", "b"]

    # GB18030 fallback still works
    gbk = tmp_path / "gbk.csv"
    gbk.write_bytes("部门,姓名\n华东,张三\n".encode("gb18030"))
    assert preview_excel(gbk)["columns"] == ["部门", "姓名"]


# ===========================================================================
# Bug #4 — Word export_pdf failure must not double-count rows
# ===========================================================================
def test_bug4_word_export_pdf_failure_isolated(tmp_path: Path, monkeypatch):
    from office_autopilot.core import word_template as wt

    # Build a tiny docx template with a Jinja variable
    tpl = docx.Document()
    tpl.add_paragraph("姓名：{{姓名}}")
    tpl_path = tmp_path / "tpl.docx"
    tpl.save(tpl_path)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["姓名"])
    ws.append(["张三"])
    ws.append(["李四"])
    xlsx_path = tmp_path / "data.xlsx"
    wb.save(xlsx_path)

    monkeypatch.setattr(wt, "detect_libreoffice", lambda: Path("/fake/soffice"))

    def _boom(*args, **kwargs):
        raise RuntimeError("LibreOffice 转换失败（模拟）")

    monkeypatch.setattr(wt, "convert_to_pdf_via_libreoffice", _boom)

    sb = RunSandbox.create(tmp_path / "runs", "template.render_word")
    rep = wt.render_word_batch(
        tpl_path, xlsx_path,
        WordRenderParams(filename_pattern="row_{_row_index}", export_pdf=True, bundle_zip=False),
        sb,
    )
    assert rep.status == "success"
    assert all(f.status == "success" for f in rep.files)
    assert len([f for f in rep.files if f.status == "failed"]) == 0
    assert {w.code for w in rep.warnings} == {"EXPORT_FAILED"}
    assert len(rep.warnings) == 2
    docx_outputs = [p for p in rep.outputs if p.endswith(".docx")]
    assert len(docx_outputs) == 2 and all(Path(p).is_file() for p in docx_outputs)


# ===========================================================================
# Bug #5 — Word merge via docxcompose keeps subsequent-doc images; fallback warns
# ===========================================================================
def _doc_with_image(path: Path, text: str) -> Path:
    d = docx.Document()
    d.add_paragraph(text)
    buf = io.BytesIO()
    Image.new("RGB", (60, 40), color=(200, 40, 40)).save(buf, format="PNG")
    buf.seek(0)
    d.add_picture(buf, width=DocxInches(1.0))
    d.save(path)
    return path


def test_bug5_merge_word_uses_docxcompose_and_preserves_images(tmp_path: Path, monkeypatch):
    d1 = docx.Document()
    d1.add_paragraph("第一份文档")
    p1 = tmp_path / "a.docx"
    d1.save(p1)
    p2 = _doc_with_image(tmp_path / "b.docx", "第二份文档含图片")
    p3 = _doc_with_image(tmp_path / "c.docx", "第三份文档含图片")

    sb = RunSandbox.create(tmp_path / "runs", "docs.merge_word")
    rep = merge_word_docs([p1, p2, p3], MergeWordParams(page_break_between=True), sb)
    assert rep.status == "success"
    assert rep.metrics["method"] == "docxcompose"
    merged = docx.Document(rep.primary_output)
    text = "\n".join(p.text for p in merged.paragraphs)
    assert "第一份文档" in text and "第二份文档含图片" in text and "第三份文档含图片" in text
    # images from subsequent documents must survive the merge
    assert len(merged.inline_shapes) == 2

    # Fallback path: when docxcompose import fails, basic merge runs and emits a warning
    monkeypatch.setitem(sys.modules, "docxcompose.composer", None)
    sb2 = RunSandbox.create(tmp_path / "runs", "docs.merge_word")
    rep2 = merge_word_docs([p1, p2], MergeWordParams(page_break_between=False), sb2)
    assert rep2.status == "success"
    assert rep2.metrics["method"] == "basic"
    assert any(w.code == "DOCXCOMPOSE_FALLBACK" for w in rep2.warnings)
    assert Path(rep2.primary_output).is_file()


# ===========================================================================
# Bug #6 — merged header cells forward-filled (no 未命名列_2)
# ===========================================================================
def test_bug6_merged_header_forward_fill(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "人员信息"
    ws.merge_cells("A1:B1")
    ws["C1"] = "金额"
    ws["A2"], ws["B2"], ws["C2"] = "张三", "研发部", 100
    xlsx = tmp_path / "merged_header.xlsx"
    wb.save(xlsx)

    prev = preview_excel(xlsx)
    assert prev["columns"][2] == "金额"
    assert prev["columns"][0] == "人员信息"
    assert "未命名列" not in " ".join(prev["columns"])
    assert prev["columns"][1].startswith("人员信息")
    assert any(w["code"] == "MERGED_HEADER" for w in prev["warnings"])


# ===========================================================================
# Bug #7 — bundled LibreOffice detection + font/env config on all platforms
# ===========================================================================
def test_bug7_bundled_libreoffice_vendor_layout_and_caps(tmp_path: Path, monkeypatch):
    fake_lo = tmp_path / "vendor" / "libreoffice" / "program" / "soffice"
    fake_lo.parent.mkdir(parents=True, exist_ok=True)
    fake_lo.write_text("fake", encoding="utf-8")
    monkeypatch.delenv("OFFICEAUTOPILOT_SOFFICE_PATH", raising=False)
    monkeypatch.delenv("OAP_SOFFICE", raising=False)
    monkeypatch.setattr(runtime, "get_app_dir", lambda: tmp_path)
    monkeypatch.setattr(runtime, "get_bundle_dir", lambda: tmp_path)
    detected = converter.detect_libreoffice()
    assert detected == fake_lo
    caps = converter.get_capabilities(AppConfig(base_dir=tmp_path, recipes_dir=RECIPES_DIR))
    assert caps["libreoffice_available"] is True and caps["libreoffice_bundled"] is True
    assert caps["libreoffice_source"] == "bundled"

    # macOS .app bundle layout is also recognized
    mac_lo = tmp_path / "vendor" / "LibreOffice.app" / "Contents" / "MacOS" / "soffice"
    mac_lo.parent.mkdir(parents=True, exist_ok=True)
    mac_lo.write_text("fake", encoding="utf-8")
    fake_lo.unlink()
    assert converter.detect_libreoffice() == mac_lo


def test_bug7_soffice_env_and_macos_font_profile(tmp_path: Path, monkeypatch):
    # Linux-style LO env adds LD_LIBRARY_PATH and bundled font dirs
    lo_dir = tmp_path / "vendor" / "libreoffice"
    (lo_dir / "program").mkdir(parents=True)
    (lo_dir / "lib").mkdir(parents=True)
    exe = lo_dir / "program" / "soffice"
    exe.write_text("fake", encoding="utf-8")
    env = converter._soffice_env(str(exe))
    if sys.platform.startswith("linux"):
        assert str(lo_dir / "lib") in env.get("LD_LIBRARY_PATH", "")
    sal_paths = [x for x in env.get("SAL_FONTPATH", "").split(os.pathsep) if x]
    assert any((Path(x) / "wqy-zenhei.ttc").is_file() for x in sal_paths)

    # macOS profile writes registrymodifications.xcu + fonts.conf with font substitution
    profile = tmp_path / "profile"
    profile.mkdir()
    mac_exe = tmp_path / "vendor" / "LibreOffice.app" / "Contents" / "MacOS" / "soffice"
    mac_exe.parent.mkdir(parents=True)
    mac_exe.write_text("fake", encoding="utf-8")
    monkeypatch.setattr(converter.sys, "platform", "darwin")
    menv = converter._soffice_env(str(mac_exe))
    converter._prepare_lo_font_profile(profile, menv, str(mac_exe))
    xcu = (profile / "user" / "registrymodifications.xcu").read_text(encoding="utf-8")
    assert "Microsoft YaHei" in xcu and "WenQuanYi Zen Hei" in xcu
    conf = (profile / "fonts.conf").read_text(encoding="utf-8")
    assert "fontconfig" in conf and "WenQuanYi Zen Hei" in conf
    assert menv.get("FONTCONFIG_FILE")


def test_bug7_bundled_cjk_font_is_detected_and_configured():
    font = fonts.get_bundled_font_path()
    assert font is not None and font.is_file()
    name = fonts.detect_cjk_font()
    assert name, "bundled CJK font should yield a usable font family"
    assert fonts.configure_matplotlib_cjk() == name
    info = fonts.cjk_font_info()
    assert info["bundled"] is True


# ===========================================================================
# Low fixes
# ===========================================================================
def test_low_pdf_to_pdf_works_without_libreoffice(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: None)
    # minimal one-page PDF
    from reportlab.pdfgen import canvas

    src = tmp_path / "doc.pdf"
    c = canvas.Canvas(str(src))
    c.drawString(72, 720, "hello pdf")
    c.showPage()
    c.save()

    sb = RunSandbox.create(tmp_path / "runs", "docs.convert")
    rep = converter.convert_documents([src], ConvertParams(target_format="pdf"), sb)
    assert rep.status == "success"
    assert any(w.code == "PDF_PASSTHROUGH" for w in rep.warnings)
    out = Path(rep.primary_output)
    assert out.is_file() and out.read_bytes()[:4] == b"%PDF"
    assert out.name == "doc.pdf"


def test_low_excel_clean_preserves_leading_zeros_and_options(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["工号", "姓名", "日期", "金额", "备注"])
    ws.append(["00123", " 张三 ", "2026/1/5", "¥1,200.50", "x"])
    ws.append(["00456", "李四", "2026年2月6日", "12.5%", "y"])
    src = tmp_path / "raw.xlsx"
    wb.save(src)

    sb = RunSandbox.create(tmp_path / "runs", "excel.clean")
    params = ExcelCleanParams(
        numeric_columns=["工号"],
        normalize_dates=True,
        normalize_numbers=True,
        keep_columns=["工号", "姓名", "日期", "金额"],
        rename_columns={"金额": "费用"},
        output_name="cleaned.xlsx",
    )
    rep = clean_excel(src, params, sb)
    assert rep.status == "success", rep
    out = openpyxl.load_workbook(rep.primary_output)
    ws2 = out["清洗后数据"]
    headers = [c.value for c in ws2[1]]
    assert headers == ["工号", "姓名", "日期", "费用"]
    # leading-zero code preserved as text
    assert ws2["A2"].value == "00123" and ws2["A3"].value == "00456"
    assert ws2["B2"].value == "张三"
    assert ws2["C2"].value == "2026-01-05" and ws2["C3"].value == "2026-02-06"
    assert ws2["D2"].value == 1200.5
    assert abs(ws2["D3"].value - 0.125) < 1e-9
    assert ws2["D3"].number_format == "0.00%"
    assert rep.metrics["dates_normalized"] == 2 and rep.metrics["numbers_normalized"] == 2


def test_low_excel_aggregate_ratio_mean_precision(tmp_path: Path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["部门", "完成率"])
    ws.append(["华东", 0.85])
    ws.append(["华东", 0.9])
    ws.append(["华南", 0.5])
    src = tmp_path / "rate.xlsx"
    wb.save(src)
    sb = RunSandbox.create(tmp_path / "runs", "excel.aggregate")
    rep = aggregate_excel(
        src,
        ExcelAggregateParams(group_by=["部门"], aggregations=[AggregationSpec(column="完成率", func="mean")]),
        sb,
    )
    assert rep.status == "success"
    out = openpyxl.load_workbook(rep.primary_output)
    ws2 = out["分组汇总"]
    assert abs(ws2["B2"].value - 0.875) < 1e-9
    assert ws2["B2"].number_format == "0.00%"


def test_low_api_run_sample_validates_before_sandbox(tmp_path: Path):
    client = _client(tmp_path)
    r = client.post("/api/samples/run/not_a_recipe")
    assert r.status_code == 400
    runs_dir = tmp_path / "runs"
    assert not runs_dir.exists() or list(runs_dir.iterdir()) == []


def test_low_origin_host_guard_blocks_cross_site(tmp_path: Path):
    client = _client(tmp_path)
    # cross-site Origin on mutating API → 403
    r = client.post("/api/samples/run/form_collect_flow", headers={"Origin": "http://evil.example"})
    assert r.status_code == 403
    # Sec-Fetch-Site cross-site → 403
    r = client.post("/api/samples/run/form_collect_flow", headers={"Sec-Fetch-Site": "cross-site"})
    assert r.status_code == 403
    # same-origin localhost Origin is allowed through the guard (reaches recipe logic)
    r = client.post("/api/samples/run/not_a_recipe", headers={"Origin": "http://testserver"})
    assert r.status_code == 400
    # DNS-rebinding Host header → 403
    r = client.get("/api/system/capabilities", headers={"Host": "evil.example"})
    assert r.status_code == 403


def test_low_start_scripts_bootstrap_checks_exist():
    sh = (REPO_ROOT / "start.sh").read_text(encoding="utf-8")
    bat = (REPO_ROOT / "start.bat").read_text(encoding="utf-8")
    assert "PYTHONPATH" in sh and "pip install -e ." in sh and "office_autopilot.cli.main serve" in sh
    assert "pip install -e ." in bat and "office_autopilot.cli.main serve" in bat


# ===========================================================================
# New web endpoints: blueprint / extract outline / extract images / unified inspect
# ===========================================================================
def test_new_web_endpoints_blueprint_outline_images_inspect(samples: Path, tmp_path: Path):
    client = _client(tmp_path)

    # blueprint sample + generate
    r = client.get("/api/ppt/blueprint/sample")
    assert r.status_code == 200
    sample = r.json()
    assert "blueprint" in sample and set(sample["themes"]) == {"slate", "warm", "mono"}
    r = client.post("/api/ppt/blueprint", json={"blueprint": sample["blueprint"], "theme": "warm", "output_name": "bp.pptx"})
    assert r.status_code == 200, r.text
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["slides"] == 7 and rep["metrics"]["theme"] == "warm"
    dl = client.get(f"/api/runs/{rep['run_id']}/download/bp.pptx")
    assert dl.status_code == 200 and dl.content[:2] == b"PK"
    assert len(Presentation(io.BytesIO(dl.content)).slides) == 7

    # ppt extract outline (xlsx + md)
    r = client.post(
        "/api/ppt/extract-outline",
        files=[("files", ("季度汇报模板.pptx", (samples / "季度汇报模板.pptx").read_bytes(), "application/vnd.openxmlformats-officedocument.presentationml.presentation"))],
        data={"params_json": '{"format": "both", "output_name": "outline"}'},
    )
    assert r.status_code == 200, r.text
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["slides"] == 4
    assert any(p.endswith(".zip") for p in rep["outputs"])
    zname = next(Path(p).name for p in rep["outputs"] if p.endswith(".zip"))
    zbytes = client.get(f"/api/runs/{rep['run_id']}/download/{zname}").content
    with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
        assert any(n.endswith(".xlsx") for n in zf.namelist()) and any(n.endswith(".md") for n in zf.namelist())

    # docs extract images
    r = client.post(
        "/api/docs/extract-images",
        files={"file": ("录用通知书模板.docx", (samples / "录用通知书模板.docx").read_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
        data={"params_json": "{}"},
    )
    assert r.status_code == 200, r.text
    rep = _poll(client, r.json()["run_id"])
    assert rep["status"] == "success" and rep["metrics"]["images"] == 1
    zname = Path(rep["primary_output"]).name
    zbytes = client.get(f"/api/runs/{rep['run_id']}/download/{zname}").content
    with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
        assert "manifest.json" in zf.namelist() and any(n.endswith(".png") for n in zf.namelist())

    # unified inspect (sync)
    r = client.post(
        "/api/docs/inspect",
        files={"file": ("录用通知书模板.docx", (samples / "录用通知书模板.docx").read_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
    )
    assert r.status_code == 200, r.text
    info = r.json()
    assert info["kind"] == "docx" and info["valid"] is True
    assert "姓名" in info["placeholders"]["names"]

    # docs inspect CLI action writes JSON report
    from office_autopilot.core.ported_actions import run_docs_inspect

    sb = RunSandbox.create(tmp_path / "runs", "docs.inspect")
    rep = run_docs_inspect({"file": str(samples / "录用通知书模板.docx")}, sb, None, False)
    assert rep.status == "success"
    assert Path(rep.primary_output).is_file()
    assert json.loads(Path(rep.primary_output).read_text(encoding="utf-8"))["kind"] == "docx"


def test_new_docs_extract_images_cli_and_blueprint_cli(samples: Path, tmp_path: Path):
    from click.testing import CliRunner

    from office_autopilot.cli.main import cli

    runner = CliRunner()
    res = runner.invoke(cli, ["docs", "extract-images", str(samples / "录用通知书模板.docx"), "--runs-dir", str(tmp_path / "runs"), "--json"])
    assert res.exit_code == 0, res.output
    rep = json.loads(res.output)
    assert rep["status"] == "success" and rep["metrics"]["images"] == 1

    res = runner.invoke(cli, ["docs", "inspect", str(samples / "录用通知书模板.docx"), "--runs-dir", str(tmp_path / "runs"), "--json"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["metrics"]["kind"] == "docx"

    res = runner.invoke(cli, ["ppt", "blueprint", str(samples / "演示蓝图.json"), "--runs-dir", str(tmp_path / "runs"), "--json"])
    assert res.exit_code == 0, res.output
    rep = json.loads(res.output)
    assert rep["status"] == "success" and rep["metrics"]["slides"] >= 2

    res = runner.invoke(cli, ["ppt", "extract-outline", str(samples / "季度汇报模板.pptx"), "--format", "md", "--runs-dir", str(tmp_path / "runs"), "--json"])
    assert res.exit_code == 0, res.output
    assert json.loads(res.output)["metrics"]["slides"] == 4


def test_packaging_spec_and_release_workflow_template_cover_v2_requirements():
    spec = (REPO_ROOT / "packaging" / "office-autopilot.spec").read_text(encoding="utf-8")
    for needle in (
        "packaging\", \"launcher.py",
        "office_autopilot",
        "resources",
        "docxcompose",
        "pdfminer",
        "reportlab",
        "collect_data_files",
        "QUICKSTART-zh-CN.txt",
    ):
        assert needle in spec, needle
    launcher = (REPO_ROOT / "packaging" / "launcher.py").read_text(encoding="utf-8")
    assert "office_autopilot.launcher" in launcher

    workflow = (REPO_ROOT / "packaging" / "github-workflows" / "release.yml").read_text(encoding="utf-8")
    for needle in (
        "name: Pytest suite",
        "python -m pytest -q",
        "LO_VERSION: \"26.2.7\"",
        "curl.exe -fSL --retry 5",
        "wqy-zenhei.ttc",
        "ci_smoke_check.py doctor",
        "docs convert --to pdf --json",
        "needs: [test]",
        "OfficeAutoPilot-Windows-x64.zip",
        "OfficeAutoPilot-macOS-arm64.dmg",
        "OfficeAutoPilot-Linux-x64.tar.gz",
    ):
        assert needle in workflow, needle

    smoke = (REPO_ROOT / "scripts" / "ci_smoke_check.py").read_text(encoding="utf-8")
    assert "def _normalize_ws" in smoke and "libreoffice_bundled" in smoke and "cjk_font_bundled" in smoke
