from __future__ import annotations

from pathlib import Path

import docx
import openpyxl
from PIL import Image

from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.core.word_template import inspect_word_template, render_word_batch
from office_autopilot.models.template import ImageColumnSpec, WordRenderParams


def _make_png(path: Path, color: tuple[int, int, int] = (30, 58, 95)) -> Path:
    im = Image.new("RGB", (120, 80), color=color)
    im.save(path, format="PNG")
    return path


def _make_excel(path: Path, rows: list[list]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def test_inspect_word_template_reports_matched_missing_and_empty_cells(tmp_path: Path):
    tpl = tmp_path / "notice.docx"
    d = docx.Document()
    d.sections[0].header.paragraphs[0].text = "部门：{{ 部门 }}"
    d.add_paragraph("姓名：{{ 姓名 }}，补充：{{ 缺失字段 }}")
    d.save(tpl)

    xlsx = _make_excel(
        tmp_path / "data.xlsx",
        [
            ["姓名", "部门"],
            ["张三", "研发部"],
            ["李四", ""],
        ],
    )

    pf = inspect_word_template(tpl, xlsx, filename_pattern="{部门}_{姓名}_通知")
    assert pf.template_type == "docx"
    assert set(pf.matched_vars) == {"姓名", "部门"}
    assert pf.missing_vars == ["缺失字段"]
    assert "部门" in pf.empty_cell_warnings
    assert pf.total_rows == 2
    assert pf.estimated_outputs == 2
    assert pf.preview_filenames[0] == "研发部_张三_通知.docx"


def test_render_word_per_row_with_mapping_and_sandboxed_image(tmp_path: Path):
    tpl = tmp_path / "offer.docx"
    d = docx.Document()
    d.add_paragraph("员工：{{ emp_name }} / 部门：{{ 部门 }} / 薪资：{{ 薪资 }} / 备注：{{ 备注 }}")
    d.add_paragraph("徽章：{{ 徽章 }}")
    d.save(tpl)

    host_secret = _make_png(tmp_path / "host_secret.png", color=(200, 0, 0))
    xlsx = _make_excel(
        tmp_path / "roster.xlsx",
        [
            ["姓名", "部门", "薪资", "备注", "徽章"],
            ["张三", "研发部", 15000, None, "badge.png"],
            ["李四", "市场部", 12000, "优秀", str(host_secret)],
        ],
    )

    sb = RunSandbox.create(tmp_path / "runs", "template.render_word")
    _make_png(sb.assets_dir / "badge.png")

    report = render_word_batch(
        tpl,
        xlsx,
        WordRenderParams(
            mode="per_row",
            column_mapping={"emp_name": "姓名"},
            filename_pattern="{部门}_{emp_name}_通知",
            empty_value_fallback="无",
            number_formats={"薪资": ",.2f"},
            image_columns=[ImageColumnSpec(column="徽章", width_mm=20)],
            bundle_zip=True,
        ),
        sb,
        allow_local_image_paths=False,
    )

    assert report.status == "success"
    assert any(w.code == "IMAGE_NOT_FOUND_OR_BLOCKED" for w in report.warnings)

    doc1 = docx.Document(sb.outputs_dir / "研发部_张三_通知.docx")
    text1 = "\n".join(p.text for p in doc1.paragraphs)
    assert "张三" in text1
    assert "15,000.00" in text1
    assert "备注：无" in text1
    assert len(doc1.inline_shapes) == 1

    doc2 = docx.Document(sb.outputs_dir / "市场部_李四_通知.docx")
    assert len(doc2.inline_shapes) == 0  # host path blocked!


def test_render_word_grouped_mode_renders_table_loop_and_summary(tmp_path: Path):
    tpl = tmp_path / "report.docx"
    d = docx.Document()
    d.add_paragraph("月份：{{ 汇报月份 }}｜分组：{{ _group_ }}｜人数：{{ summary.count }}｜总额：{{ summary.销售额_sum }}")
    tbl = d.add_table(rows=4, cols=2)
    tbl.cell(0, 0).text = "姓名"
    tbl.cell(0, 1).text = "销售额"
    tbl.cell(1, 0).text = "{%tr for r in rows %}"
    tbl.cell(2, 0).text = "{{ r.姓名 }}"
    tbl.cell(2, 1).text = "{{ r.销售额 }}"
    tbl.cell(3, 0).text = "{%tr endfor %}"
    d.save(tpl)

    xlsx = _make_excel(
        tmp_path / "sales.xlsx",
        [
            ["部门", "姓名", "销售额"],
            ["华东区", "张三", 1000],
            ["华东区", "李四", 2500],
            ["华北区", "王五", 1800],
        ],
    )

    sb = RunSandbox.create(tmp_path / "runs", "template.render_word")
    report = render_word_batch(
        tpl,
        xlsx,
        WordRenderParams(
            mode="grouped",
            group_column="部门",
            extra_context={"汇报月份": "2026年12月"},
            filename_pattern="{_group_}_月报",
            bundle_zip=False,
        ),
        sb,
    )
    assert report.status == "success"
    east_doc = docx.Document(sb.outputs_dir / "华东区_月报.docx")
    body_text = "\n".join(p.text for p in east_doc.paragraphs)
    assert "2026年12月" in body_text
    assert "人数：2" in body_text
    assert "3500" in body_text
    table_cells = [c.text for row in east_doc.tables[0].rows for c in row.cells]
    assert "张三" in table_cells and "李四" in table_cells
