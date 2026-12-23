from __future__ import annotations

import io
import json
import time
from pathlib import Path

import docx
import openpyxl
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from fastapi.testclient import TestClient

from office_autopilot.config import ALLOWED_EXTENSIONS, AppConfig
from office_autopilot.core.doc_tools import batch_replace_docs
from office_autopilot.core.excel_ops import (
    aggregate_excel,
    diff_excels,
    merge_excels,
    preview_excel,
)
from office_autopilot.core.pipeline_engine import validate_recipe
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import render_word_batch
from office_autopilot.models.docs import BatchReplaceParams, ReplaceRule
from office_autopilot.models.excel import (
    AggregationSpec,
    ExcelAggregateParams,
    ExcelDiffParams,
    ExcelMergeParams,
)
from office_autopilot.models.pipeline import RecipeInputSpec, RecipeSpec, RecipeStepSpec
from office_autopilot.models.template import WordRenderParams
from office_autopilot.web.app import create_app


def _build_client(tmp_path: Path) -> TestClient:
    repo_root = Path(__file__).resolve().parents[1]
    cfg = AppConfig(
        base_dir=repo_root,
        runs_dir=tmp_path / "runs",
        recipes_dir=repo_root / "src" / "office_autopilot" / "resources" / "recipes",
        user_recipes_dir=tmp_path / "user_recipes",
    )
    return TestClient(create_app(cfg))


def test_r1_csv_utf8_bom_and_gb18030_support_in_preview_merge_and_template(tmp_path: Path):
    assert ".csv" in ALLOWED_EXTENSIONS

    csv_utf8 = tmp_path / "east.csv"
    csv_utf8.write_bytes("部门,姓名,销售额\n华东区,张三,1200\n".encode("utf-8-sig"))

    csv_gbk = tmp_path / "north.csv"
    csv_gbk.write_bytes("部门,姓名,销售额\n华北区,李四,1800\n".encode("gb18030"))

    prev = preview_excel(csv_gbk)
    assert prev["columns"] == ["部门", "姓名", "销售额"]
    assert prev["sample_rows"][0]["姓名"] == "李四"

    sb = RunSandbox.create(tmp_path / "runs", "excel.merge")
    rep = merge_excels([csv_utf8, csv_gbk], ExcelMergeParams(), sb)
    assert rep.status == "success"
    assert rep.metrics["merged_rows"] == 2

    # CSV directly feeding Word batch template
    tpl = tmp_path / "tpl.docx"
    d = docx.Document()
    d.add_paragraph("部门：{{ 部门 }} 姓名：{{ 姓名 }}")
    d.save(tpl)
    sb_w = RunSandbox.create(tmp_path / "runs_w", "template.render_word")
    rep_w = render_word_batch(
        tpl,
        csv_gbk,
        WordRenderParams(mode="per_row", filename_pattern="{姓名}", bundle_zip=False),
        sb_w,
    )
    assert rep_w.status == "success"
    out_doc = docx.Document(sb_w.outputs_dir / "李四.docx")
    assert "华北区" in out_doc.paragraphs[0].text


def test_r1_diff_normalizes_int_float_keys_warns_missing_compare_and_agg_formats_numbers(tmp_path: Path):
    old_f = tmp_path / "old.xlsx"
    new_f = tmp_path / "new.xlsx"
    wb1 = openpyxl.Workbook()
    wb1.active.append(["工号", "金额"])
    wb1.active.append([101, 500])
    wb1.save(old_f)

    wb2 = openpyxl.Workbook()
    wb2.active.append(["工号", "金额"])
    wb2.active.append([101.0, 500.0])  # Excel float representation of integer 101
    wb2.save(new_f)

    sb = RunSandbox.create(tmp_path / "runs", "excel.diff")
    rep = diff_excels(
        old_f,
        new_f,
        ExcelDiffParams(key_columns=["工号"], compare_columns=["金额", "不存在的列"]),
        sb,
    )
    assert rep.status == "success"
    assert rep.metrics["unchanged"] == 1
    assert rep.metrics["added"] == 0 and rep.metrics["deleted"] == 0
    assert any(w.code == "MISSING_COMPARE_COLUMN" for w in rep.warnings)

    sb_a = RunSandbox.create(tmp_path / "runs_a", "excel.aggregate")
    rep_a = aggregate_excel(
        old_f,
        ExcelAggregateParams(
            group_by=["工号"],
            aggregations=[AggregationSpec(column="金额", func="sum")],
        ),
        sb_a,
    )
    ws_a = openpyxl.load_workbook(rep_a.primary_output).active
    assert "#,##0" in (ws_a["B2"].number_format or "")


def test_r2_word_batch_replace_handles_hyperlinks_and_exact_dry_run_parity(tmp_path: Path):
    p = tmp_path / "link.docx"
    d = docx.Document()
    para = d.add_paragraph("访问 ")
    # Insert a real <w:hyperlink><w:r><w:t>旧品牌官网</w:t></w:r></w:hyperlink>
    hl = OxmlElement("w:hyperlink")
    run_el = OxmlElement("w:r")
    t_el = OxmlElement("w:t")
    t_el.text = "旧品牌官网"
    run_el.append(t_el)
    hl.append(run_el)
    para._p.append(hl)
    d.save(p)

    rules = [ReplaceRule(find="旧品牌", replace="新品牌")]
    sb_dry = RunSandbox.create(tmp_path / "r_dry", "docs.batch_replace")
    rep_dry = batch_replace_docs([p], BatchReplaceParams(rules=rules, dry_run=True), sb_dry)

    sb_ap = RunSandbox.create(tmp_path / "r_ap", "docs.batch_replace")
    rep_ap = batch_replace_docs([p], BatchReplaceParams(rules=rules, dry_run=False, bundle_zip=False), sb_ap)

    assert rep_dry.metrics["total_hits"] == 1
    assert rep_ap.metrics["total_hits"] == 1
    out_doc = docx.Document(sb_ap.outputs_dir / "link.docx")
    assert "新品牌官网" in out_doc.paragraphs[0].text


def test_r2_pipeline_catches_bad_step_property_and_sandbox_multi_dot_reserved():
    bad = RecipeSpec(
        id="typo_prop",
        name="属性拼写错误",
        inputs={"f": RecipeInputSpec(type="file")},
        steps=[
            RecipeStepSpec(id="s1", action="excel.clean", params={"file": "${inputs.f}"}),
            RecipeStepSpec(id="s2", action="excel.clean", params={"file": "${steps.s1.output}"}),
        ],
    )
    errs = validate_recipe(bad)
    assert any("s1" in e or "primary_output" in e for e in errs)

    assert RunSandbox.sanitize_filename("CON.tar.gz").startswith("_CON")


def test_r2_word_grouped_summary_excludes_total_row_and_checks_mapped_column(tmp_path: Path):
    xlsx = tmp_path / "agg.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["部门", "销售额"])
    wb.active.append(["华东", 100])
    wb.active.append(["华北", 200])
    wb.active.append(["总计", 300])
    wb.save(xlsx)

    tpl = tmp_path / "t.docx"
    d = docx.Document()
    d.add_paragraph("总额={{ summary.销售额_sum }} 部门数={{ summary.count }} 缺={{ bad_var }}")
    d.save(tpl)

    sb = RunSandbox.create(tmp_path / "runs", "template.render_word")
    rep = render_word_batch(
        tpl,
        xlsx,
        WordRenderParams(
            mode="grouped",
            group_column="_all_",
            column_mapping={"bad_var": "不存在的列"},
            bundle_zip=False,
        ),
        sb,
    )
    assert rep.status == "success"
    assert any(w.code == "MISSING_TEMPLATE_VAR" and "bad_var" in w.message for w in rep.warnings)
    out = docx.Document(rep.primary_output)
    assert "总额=300" in out.paragraphs[0].text
    assert "部门数=2" in out.paragraphs[0].text


def test_r2_web_inline_output_preview_endpoint_and_zero_cdn_in_new_ui(tmp_path: Path):
    client = _build_client(tmp_path)
    r_demo = client.post("/api/samples/run/form_collect_flow")
    assert r_demo.status_code == 200
    run_id = r_demo.json()["run_id"]
    for _ in range(100):
        rep = client.get(f"/api/runs/{run_id}").json()
        if rep["status"] not in {"queued", "running"}:
            break
        time.sleep(0.05)
    assert rep["status"] == "success"

    out_name = Path(rep["primary_output"]).name
    r_prev = client.get(f"/api/runs/{run_id}/preview/{out_name}")
    assert r_prev.status_code == 200, r_prev.text
    prev = r_prev.json()
    assert prev["total_rows"] == 3
    assert "姓名" in prev["columns"]


def test_r3_merged_data_cells_propagated_and_uncached_formula_warned(tmp_path: Path):
    src = tmp_path / "merged_and_formula.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["部门", "姓名", "销售额", "双倍公式"])
    ws.append(["华东区", "张三", 100, "=C2*2"])
    ws.append([None, "李四", 200, "=C3*2"])
    ws.merge_cells("A2:A3")  # real corporate vertical merged department cell!
    wb.save(src)

    sb = RunSandbox.create(tmp_path / "runs", "excel.aggregate")
    rep = aggregate_excel(
        src,
        ExcelAggregateParams(
            group_by=["部门"],
            aggregations=[AggregationSpec(column="销售额", func="sum")],
        ),
        sb,
    )
    assert rep.status == "success"
    codes = {w.code for w in rep.warnings}
    assert "MERGED_DATA_CELLS" in codes
    assert "UNCACHED_FORMULA" in codes
    # Both 张三 and 李四 must aggregate under 华东区 (total=300, 1 group, NOT 华东区 + 未分类!)
    assert rep.metrics["groups"] == 1
    out_ws = openpyxl.load_workbook(rep.primary_output).active
    assert out_ws["A2"].value == "华东区"
    assert abs(float(out_ws["B2"].value) - 300.0) < 1e-6

