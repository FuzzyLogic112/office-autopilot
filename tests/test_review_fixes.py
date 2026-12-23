from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

import docx
import openpyxl
from fastapi.testclient import TestClient
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from office_autopilot.config import ALLOWED_EXTENSIONS, AppConfig
from office_autopilot.core import converter
from office_autopilot.core.doc_tools import extract_word_tables, merge_ppt_decks
from office_autopilot.core.excel_ops import (
    _is_empty,
    _try_parse_numeric,
    clean_excel,
    diff_excels,
    merge_excels,
    split_excel,
)
from office_autopilot.core.pipeline_engine import (
    list_recipes,
    run_pipeline,
    save_user_recipe,
)
from office_autopilot.core.ppt_template import inspect_ppt_template, render_ppt_batch
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import _render_filename
from office_autopilot.models.docs import ConvertParams, MergePptParams, WordExtractTablesParams
from office_autopilot.models.excel import ExcelCleanParams, ExcelDiffParams, ExcelMergeParams, ExcelSplitParams
from office_autopilot.models.pipeline import RecipeInputSpec, RecipeSpec, RecipeStepSpec
from office_autopilot.models.template import ChartBinding, PptRenderParams
from office_autopilot.web.app import create_app


def _make_png_bytes(color: tuple[int, int, int]) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (60, 40), color=color).save(buf, format="PNG")
    return buf.getvalue()


def _make_xlsx(path: Path, rows: list[list]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def _build_client(tmp_path: Path) -> tuple[TestClient, AppConfig]:
    repo_root = Path(__file__).resolve().parents[1]
    cfg = AppConfig(
        base_dir=repo_root,
        runs_dir=tmp_path / "runs",
        recipes_dir=repo_root / "src" / "office_autopilot" / "resources" / "recipes",
        user_recipes_dir=tmp_path / "user_recipes",
    )
    return TestClient(create_app(cfg)), cfg


# --- C1: Web Pipeline Sandbox Bypass ---
def test_c1_web_pipeline_blocks_host_paths_in_inputs_and_custom_recipe(tmp_path: Path):
    client, _ = _build_client(tmp_path)
    secret = _make_xlsx(tmp_path / "host_secret.xlsx", [["机密"], ["TOP_SECRET"]])

    # 1. Passing string host path into a file_list input slot must be rejected with 400
    r1 = client.post(
        "/api/pipelines/form_collect_flow/run",
        data={"string_inputs_json": json.dumps({"word_forms": [str(secret)]})},
    )
    assert r1.status_code == 400

    # 2. Custom recipe hardcoding a host file path must fail sandbox enforcement
    evil_spec = {
        "version": "1.0",
        "id": "evil_exfil",
        "name": "越权测试",
        "inputs": {},
        "steps": [
            {
                "id": "s1",
                "action": "excel.clean",
                "params": {"file": str(secret)},
            }
        ],
    }
    r_save = client.post("/api/pipelines", json=evil_spec)
    assert r_save.status_code == 200
    r_run = client.post("/api/pipelines/evil_exfil/run")
    assert r_run.status_code == 200
    run_id = r_run.json()["run_id"]
    import time
    for _ in range(100):
        rep = client.get(f"/api/runs/{run_id}").json()
        if rep["status"] not in {"queued", "running"}:
            break
        time.sleep(0.05)
    assert rep["status"] == "failed"
    assert "沙箱" in (rep.get("error") or "") or "允许" in (rep.get("error") or "")


# --- C2: Cross-package PPT merge with images ---
def test_c2_merge_ppt_decks_with_images_has_no_duplicate_zip_media(tmp_path: Path):
    img1 = tmp_path / "red.png"
    img2 = tmp_path / "blue.png"
    img1.write_bytes(_make_png_bytes((220, 20, 20)))
    img2.write_bytes(_make_png_bytes((20, 80, 220)))

    p1 = tmp_path / "d1.pptx"
    prs1 = Presentation()
    s1 = prs1.slides.add_slide(prs1.slide_layouts[6])
    s1.shapes.add_picture(str(img1), Inches(1), Inches(1), width=Inches(2))
    prs1.save(p1)

    p2 = tmp_path / "d2.pptx"
    prs2 = Presentation()
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    s2.shapes.add_picture(str(img2), Inches(1), Inches(1), width=Inches(2))
    prs2.save(p2)

    sb = RunSandbox.create(tmp_path / "runs", "docs.merge_ppt")
    rep = merge_ppt_decks([p1, p2], MergePptParams(), sb)
    assert rep.status == "success"
    with zipfile.ZipFile(rep.primary_output, "r") as zf:
        names = zf.namelist()
        assert len(names) == len(set(names)), f"Duplicate ZIP entries found: {names}"
        media_files = [n for n in names if n.startswith("ppt/media/")]
        assert len(media_files) == 2


# --- C3: Frontend renders files/metrics + merge_excels emits warning ---
def test_c3_merge_excels_warns_on_corrupt_file_and_app_js_renders_files_metrics(tmp_path: Path):
    good = _make_xlsx(tmp_path / "ok.xlsx", [["A"], [1]])
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"corrupt")
    sb = RunSandbox.create(tmp_path / "runs", "excel.merge")
    rep = merge_excels([good, bad], ExcelMergeParams(), sb)
    assert rep.status == "partial_success"
    assert any(w.code == "XLSX_READ_FAILED" for w in rep.warnings)

    app_js = (
        Path(__file__).resolve().parents[1]
        / "src"
        / "office_autopilot"
        / "resources"
        / "static"
        / "js"
        / "app.js"
    ).read_text(encoding="utf-8")
    assert "report.files" in app_js
    assert "report.metrics" in app_js


# --- C4: diff_excels currency/leading-zero & nan/inf rejection ---
def test_c4_diff_detects_currency_and_leading_zero_changes_and_rejects_nan_inf(tmp_path: Path):
    assert _try_parse_numeric("nan")[0] is False
    assert _try_parse_numeric("NaN")[0] is False
    assert _try_parse_numeric("inf")[0] is False
    assert _try_parse_numeric("-Infinity")[0] is False

    old_f = _make_xlsx(tmp_path / "old.xlsx", [["编号", "价格", "编码"], ["1", "¥100", "00123"]])
    new_f = _make_xlsx(tmp_path / "new.xlsx", [["编号", "价格", "编码"], ["1", "$100", "123"]])
    sb = RunSandbox.create(tmp_path / "runs", "excel.diff")
    rep = diff_excels(old_f, new_f, ExcelDiffParams(key_columns=["编号"]), sb)
    assert rep.status == "success"
    assert rep.metrics["modified"] == 1
    assert rep.metrics["field_changes"] == 2


# --- C5: JobManager does not clobber in-memory running state from disk ---
def test_c5_job_manager_list_all_does_not_clobber_running_state(tmp_path: Path):
    _, cfg = _build_client(tmp_path)
    from office_autopilot.models.common import RunReport
    from office_autopilot.web.jobs import JobManager

    jm = JobManager(cfg)
    sb = jm.create_sandbox("test.race")
    queued = RunReport(run_id=sb.run_id, action="test.race", status="queued")
    sb.save_report(queued)
    # Simulate in-memory transition to running while disk still had queued
    jm._reports[sb.run_id] = queued.model_copy(update={"status": "running"})
    jm.list_all()
    assert jm.get(sb.run_id).status == "running"


# --- I1: Dirty Excel edge cases ---
def test_i1_dirty_excel_sheet_brackets_dup_col_collision_nat_and_row_numbers(tmp_path: Path):
    import pandas as pd

    assert _is_empty(pd.NaT) is True
    assert _is_empty(pd.NA) is True

    # Bracket in group name must not crash openpyxl sheet title
    src = _make_xlsx(tmp_path / "br.xlsx", [["部门", "值"], ["[华东]研发部", 10]])
    sb = RunSandbox.create(tmp_path / "runs_sp", "excel.split")
    rep = split_excel(src, ExcelSplitParams(split_column="部门", bundle_zip=False), sb)
    assert rep.status == "success"

    # Duplicate column collision: ['备注', '备注_2', '备注'] must produce 3 unique headers
    dup_src = _make_xlsx(tmp_path / "dupcol.xlsx", [["备注", "备注_2", "备注"], ["a", "b", "c"]])
    sb_m = RunSandbox.create(tmp_path / "runs_m", "excel.merge")
    rep_m = merge_excels([dup_src], ExcelMergeParams(add_source_cols=False), sb_m)
    assert rep_m.status == "success"
    wb_m = openpyxl.load_workbook(rep_m.primary_output)
    hdrs = [c.value for c in wb_m.active[1]]
    assert len(hdrs) == len(set(hdrs)) == 3

    # Re-merging already merged file with _来源文件 must not duplicate source cols
    sb_m2 = RunSandbox.create(tmp_path / "runs_m2", "excel.merge")
    rep_m1 = merge_excels([src], ExcelMergeParams(add_source_cols=True), sb_m2)
    sb_m3 = RunSandbox.create(tmp_path / "runs_m3", "excel.merge")
    rep_m2 = merge_excels([Path(rep_m1.primary_output)], ExcelMergeParams(add_source_cols=True), sb_m3)
    assert rep_m2.status == "success"
    hdrs2 = [c.value for c in openpyxl.load_workbook(rep_m2.primary_output).active[1]]
    assert hdrs2.count("_来源文件") == 1

    # Original Excel row number preserved after blank separator row in clean_excel
    blank_src = _make_xlsx(
        tmp_path / "blank_row.xlsx",
        [
            ["姓名", "日期"],
            ["张三", "2026-01-01"],
            [None, None],  # Excel row 3 blank
            ["李四", "无效日期"],  # Excel row 4!
        ],
    )
    sb_c = RunSandbox.create(tmp_path / "runs_c", "excel.clean")
    rep_c = clean_excel(blank_src, ExcelCleanParams(date_columns=["日期"]), sb_c)
    ws_err = openpyxl.load_workbook(rep_c.primary_output)["校验异常行"]
    assert ws_err["A2"].value == 4


# --- I2: PPT anomaly count, inspect shape.name, & no leaked PDF when export_pdf=False ---
def test_i2_ppt_tracks_missing_var_anomalies_and_hides_intermediate_pdf(tmp_path: Path, monkeypatch):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "缺：{{不存在}}"
    box = s.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1))
    box.name = "{{img:封面}}"
    tpl = tmp_path / "t.pptx"
    prs.save(tpl)

    xlsx = _make_xlsx(tmp_path / "d.xlsx", [["部门", "销售额"], ["华东", 100]])
    pf = inspect_ppt_template(tpl, xlsx)
    assert "封面" in pf.ppt_targets.img_placeholders

    # Mock LibreOffice PDF + pypdfium2 to verify intermediate PDF stays out of outputs/
    def fake_lo(src, out_dir, soffice_path=None):
        p = Path(out_dir) / f"{Path(src).stem}.pdf"
        p.write_bytes(b"%PDF-1.4")
        return p

    def fake_pngs(pdf_path, out_dir, **kwargs):
        out = Path(out_dir) / "p1.png"
        out.write_bytes(_make_png_bytes((0, 0, 0)))
        return [out]

    from office_autopilot.core import ppt_template

    monkeypatch.setattr(ppt_template, "detect_libreoffice", lambda: Path("soffice"))
    monkeypatch.setattr(ppt_template, "convert_to_pdf_via_libreoffice", fake_lo)
    monkeypatch.setattr(ppt_template, "render_pdf_to_pngs", fake_pngs)

    sb = RunSandbox.create(tmp_path / "runs", "template.render_ppt")
    rep = render_ppt_batch(
        tpl,
        xlsx,
        PptRenderParams(mode="dashboard_refresh", export_pdf=False, export_images=True, bundle_zip=False),
        sb,
    )
    assert rep.metrics["anomaly_count"] >= 1
    assert not any(p.endswith(".pdf") for p in rep.outputs)
    assert not list(sb.outputs_dir.glob("*.pdf"))


# --- I3: assets_dir no fallthrough + safe filename rendering ---
def test_i3_resolve_asset_image_with_assets_dir_does_not_fallthrough_and_safe_filename(tmp_path: Path):
    sb = RunSandbox.create(tmp_path / "runs", "test")
    assets = tmp_path / "allowed_assets"
    assets.mkdir()
    outside = tmp_path / "outside.png"
    outside.write_bytes(_make_png_bytes((1, 2, 3)))

    # When assets_dir is explicitly specified, must NOT fall through to host path even if allow_local_image_paths=True
    assert sb.resolve_asset_image(str(outside), assets_dir=assets, allow_local_image_paths=True) is None
    # Safe filename rendering must not expose attribute traversal or crash on stray braces
    fname = _render_filename("{姓名.__class__}_{部门}_ok{unclosed", {"姓名": "张三", "部门": "研发"}, 1, ".docx")
    assert "class" not in fname and "研发" in fname


# --- I4: CJK URI encoding & same-stem PNG conversion no overwrite ---
def test_i4_libreoffice_uri_encodes_spaces_cjk_and_same_stem_png_no_overwrite(tmp_path: Path, monkeypatch):
    cjk_dir = tmp_path / "用户 张三"
    cjk_dir.mkdir()
    uri = converter._path_to_file_uri(cjk_dir)
    assert " " not in uri
    assert "%20" in uri

    f1 = tmp_path / "report.docx"
    f2 = tmp_path / "report.pptx"
    docx.Document().save(f1)
    Presentation().save(f2)

    monkeypatch.setattr(converter, "detect_libreoffice", lambda configured=None: Path("soffice"))
    monkeypatch.setattr(
        converter,
        "convert_to_pdf_via_libreoffice",
        lambda src, out_dir, soffice_path=None: (Path(out_dir) / f"{Path(src).stem}_{Path(src).suffix[1:]}.pdf")
        if (Path(out_dir) / f"{Path(src).stem}_{Path(src).suffix[1:]}.pdf").write_bytes(b"%PDF")
        else Path(),
    )
    monkeypatch.setattr(
        converter,
        "render_pdf_to_pngs",
        lambda pdf_path, out_dir, dpi=200, stitch_long_image=False, prefix=None: [
            (Path(out_dir) / f"{prefix}_page_001.png")
            if (Path(out_dir) / f"{prefix}_page_001.png").write_bytes(_make_png_bytes((9, 9, 9)))
            else Path()
        ],
    )
    sb = RunSandbox.create(tmp_path / "runs", "docs.convert")
    rep = converter.convert_documents([f1, f2], ConvertParams(target_format="png", bundle_zip=False), sb)
    assert rep.status == "success"
    png_names = [Path(p).name for p in rep.outputs if p.endswith(".png")]
    assert len(png_names) == 2 and len(set(png_names)) == 2


# --- I5: Builtin recipe shadowing rejected & .pdf allowed ---
def test_i5_reject_builtin_recipe_id_shadowing_and_allow_pdf_extension(tmp_path: Path):
    assert ".pdf" in ALLOWED_EXTENSIONS
    client, cfg = _build_client(tmp_path)
    shadow = {
        "version": "1.0",
        "id": "form_collect_flow",
        "name": "冒充内置",
        "inputs": {},
        "steps": [],
    }
    r = client.post("/api/pipelines", json=shadow)
    assert r.status_code == 400


# --- I6: Stateless preview/inspect do not leave orphan dirs in runs/ ---
def test_i6_preview_and_inspect_leave_zero_orphan_run_dirs(tmp_path: Path):
    client, cfg = _build_client(tmp_path)
    wb = openpyxl.Workbook()
    wb.active.append(["姓名"])
    wb.active.append(["张三"])
    buf = io.BytesIO()
    wb.save(buf)

    r = client.post(
        "/api/excel/preview",
        files=[("file", ("a.xlsx", buf.getvalue(), "application/octet-stream"))],
    )
    assert r.status_code == 200
    assert list(cfg.runs_dir.iterdir()) == []


# --- I7: Word irregular table below-direction & duplicate headers ---
def test_i7_word_extract_irregular_table_and_duplicate_headers(tmp_path: Path):
    f1 = tmp_path / "irreg.docx"
    d = docx.Document()
    tbl = d.add_table(rows=2, cols=3)
    tbl.cell(0, 2).text = "备注"
    # Remove last cell in row 1 XML to create a jagged/irregular row
    tr1 = tbl.rows[1]._tr
    tr1.remove(tr1.tc_lst[-1])
    d.save(f1)

    sb1 = RunSandbox.create(tmp_path / "runs1", "docs.extract_word_tables")
    rep1 = extract_word_tables(
        [f1],
        WordExtractTablesParams(mode="kv_form", field_labels=["备注"], label_direction="below"),
        sb1,
    )
    assert rep1.status == "success"

    f2 = tmp_path / "duphdr.docx"
    d2 = docx.Document()
    t2 = d2.add_table(rows=2, cols=3)
    for i, h in enumerate(["项目", "备注", "备注"]):
        t2.cell(0, i).text = h
    for i, v in enumerate(["P1", "首条", "次条"]):
        t2.cell(1, i).text = v
    d2.save(f2)

    sb2 = RunSandbox.create(tmp_path / "runs2", "docs.extract_word_tables")
    rep2 = extract_word_tables([f2], WordExtractTablesParams(mode="row_table"), sb2)
    assert rep2.status == "success"
    ws = openpyxl.load_workbook(rep2.primary_output)["汇总数据"]
    hdrs = [c.value for c in ws[1]]
    assert "备注" in hdrs and "备注_2" in hdrs
    assert ws["D2"].value == "次条"
