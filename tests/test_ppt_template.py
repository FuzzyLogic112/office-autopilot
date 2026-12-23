from __future__ import annotations

from pathlib import Path

import openpyxl
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from office_autopilot.core.ppt_template import (
    inspect_ppt_template,
    render_ppt_batch,
    replace_runs_preserve_style,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.template import ChartBinding, PptRenderParams, TableBinding


def _make_png(path: Path, size: tuple[int, int] = (200, 100), color: tuple[int, int, int] = (30, 58, 95)) -> Path:
    im = Image.new("RGB", size, color=color)
    im.save(path, format="PNG")
    return path


def _make_workbook(path: Path, sheets: dict[str, list[list]]) -> Path:
    wb = openpyxl.Workbook()
    first = True
    for name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(name)
        ws.title = name
        first = False
        for r in rows:
            ws.append(r)
    wb.save(path)
    return path


def test_split_run_replacement_preserves_font_size_color_and_bold(tmp_path: Path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    p = tb.text_frame.paragraphs[0]
    r1 = p.add_run()
    r1.text = "获奖人：{{"
    r1.font.bold = True
    r1.font.size = Pt(24)
    r1.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    r2 = p.add_run()
    r2.text = "姓名"
    r3 = p.add_run()
    r3.text = "}}（优秀员工）"

    tpl = tmp_path / "split.pptx"
    prs.save(tpl)

    xlsx = _make_workbook(tmp_path / "d.xlsx", {"Sheet1": [["姓名"], ["张三"]]})
    sb = RunSandbox.create(tmp_path / "runs", "template.render_ppt")
    report = render_ppt_batch(
        tpl,
        xlsx,
        PptRenderParams(mode="per_row_files", filename_pattern="{姓名}", bundle_zip=False),
        sb,
    )
    assert report.status == "success"
    out_prs = Presentation(sb.outputs_dir / "张三.pptx")
    out_p = out_prs.slides[0].shapes[0].text_frame.paragraphs[0]
    assert out_p.text == "获奖人：张三（优秀员工）"
    assert out_p.runs[0].font.bold is True
    assert out_p.runs[0].font.size == Pt(24)
    assert out_p.runs[0].font.color.rgb == RGBColor(0x1F, 0x4E, 0x79)


def test_inspect_ppt_detects_vars_img_chart_native_table_and_native_chart(tmp_path: Path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(5), Inches(0.6)).text_frame.text = "月份：{{汇报月份}}"
    slide.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(2), Inches(2)).text_frame.text = "{{img:照片}}"
    slide.shapes.add_textbox(Inches(3.0), Inches(1.0), Inches(4), Inches(2.5)).text_frame.text = "{{chart:dept_sales}}"
    slide.shapes.add_table(2, 2, Inches(0.5), Inches(4), Inches(4), Inches(1.2))
    cdata = CategoryChartData()
    cdata.categories = ["A", "B"]
    cdata.add_series("S1", (1, 2))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5), Inches(4), Inches(4), Inches(2.5), cdata)
    tpl = tmp_path / "inspect.pptx"
    prs.save(tpl)

    xlsx = _make_workbook(tmp_path / "d.xlsx", {"Sheet1": [["汇报月份", "照片"], ["2026年12月", "a.png"]]})
    pf = inspect_ppt_template(tpl, xlsx)
    assert pf.template_type == "pptx"
    assert "汇报月份" in pf.matched_vars
    assert pf.ppt_targets is not None
    assert "照片" in pf.ppt_targets.img_placeholders
    assert "dept_sales" in pf.ppt_targets.chart_placeholders
    assert len(pf.ppt_targets.native_tables) == 1
    assert len(pf.ppt_targets.native_charts) == 1


def test_render_ppt_per_row_slides_clones_template_and_fits_images_aspect_ratio(tmp_path: Path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(0.5), Inches(6), Inches(0.8)).text_frame.text = "荣誉证书：{{姓名}}（{{部门}}）"
    box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(2))  # square 2x2 in box
    box.text_frame.text = "{{img:徽章}}"
    tpl = tmp_path / "cert.pptx"
    prs.save(tpl)

    host_secret = _make_png(tmp_path / "secret.png", size=(100, 100))
    xlsx = _make_workbook(
        tmp_path / "winners.xlsx",
        {
            "Sheet1": [
                ["姓名", "部门", "徽章"],
                ["张三", "研发部", "wide_badge.png"],
                ["李四", "运营部", str(host_secret)],
                ["王五", "财务部", "wide_badge.png"],
            ]
        },
    )
    sb = RunSandbox.create(tmp_path / "runs", "template.render_ppt")
    _make_png(sb.assets_dir / "wide_badge.png", size=(400, 200))  # 2:1 aspect ratio

    report = render_ppt_batch(
        tpl,
        xlsx,
        PptRenderParams(mode="per_row_slides", output_name="certs.pptx", bundle_zip=False),
        sb,
        allow_local_image_paths=False,
    )
    assert report.status == "success"
    assert any(w.code == "IMAGE_NOT_FOUND_OR_BLOCKED" for w in report.warnings)

    out_prs = Presentation(sb.outputs_dir / "certs.pptx")
    assert len(out_prs.slides) == 3
    s0_texts = [sh.text_frame.text for sh in out_prs.slides[0].shapes if sh.has_text_frame]
    assert any("张三" in t and "研发部" in t for t in s0_texts)
    pics_s0 = [sh for sh in out_prs.slides[0].shapes if sh.shape_type == 13]  # PICTURE
    assert len(pics_s0) == 1
    # 2:1 image fitted inside 2x2 inch box => width ~2in, height ~1in (ratio ~2.0)
    assert abs((pics_s0[0].width / pics_s0[0].height) - 2.0) < 0.05
    # Slide 2 (host path) must NOT have inserted host secret image
    pics_s1 = [sh for sh in out_prs.slides[1].shapes if sh.shape_type == 13]
    assert len(pics_s1) == 0


def test_render_ppt_dashboard_refresh_updates_scalars_table_native_and_placeholder_charts(tmp_path: Path):
    prs = Presentation()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(8), Inches(0.8)).text_frame.text = (
        "{{汇报月份}} 总额：{{销售额_合计}} / 主题：{{年度主题}}"
    )
    tbl_shape = s1.shapes.add_table(2, 2, Inches(0.5), Inches(1.2), Inches(4), Inches(1.5))
    tbl_shape.table.cell(0, 0).text = "部门名称"
    tbl_shape.table.cell(0, 1).text = "销售额（元）"
    tbl_shape.table.cell(1, 0).text = "占位"
    tbl_shape.table.cell(1, 1).text = "0"

    cdata = CategoryChartData()
    cdata.categories = ["旧A", "旧B"]
    cdata.add_series("销售额", (10, 20))
    s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5), Inches(1.2), Inches(4), Inches(2.5), cdata)

    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(8), Inches(4.5)).text_frame.text = "{{chart:dept_bar}}"

    tpl = tmp_path / "dashboard.pptx"
    prs.save(tpl)

    xlsx = _make_workbook(
        tmp_path / "metrics.xlsx",
        {
            "汇总": [
                ["部门", "销售额"],
                ["华东区", 3000],
                ["华北区", 2000],
                ["华南区", 1500],
            ],
            "KPI": [
                ["指标名", "指标值"],
                ["年度主题", "稳健增长"],
            ],
        },
    )

    sb = RunSandbox.create(tmp_path / "runs", "template.render_ppt")
    report = render_ppt_batch(
        tpl,
        xlsx,
        PptRenderParams(
            mode="dashboard_refresh",
            sheet_name="汇总",
            extra_context={"汇报月份": "2026年12月"},
            table_bindings=[TableBinding(slide_index=1, shape_name_or_index=0, sheet_name="汇总", include_header=False)],
            chart_bindings=[
                ChartBinding(
                    target_type="native_chart",
                    slide_index=1,
                    shape_name_or_index=0,
                    sheet_name="汇总",
                    category_column="部门",
                    series_columns=["销售额"],
                ),
                ChartBinding(
                    target_type="placeholder_chart",
                    placeholder_name="dept_bar",
                    sheet_name="汇总",
                    category_column="部门",
                    series_columns=["销售额"],
                    chart_type="bar",
                    title="各部门销售额",
                ),
            ],
            output_name="monthly_deck.pptx",
            bundle_zip=False,
        ),
        sb,
    )
    assert report.status == "success"
    out_prs = Presentation(sb.outputs_dir / "monthly_deck.pptx")

    # Verify scalar replacement
    title_text = out_prs.slides[0].shapes[0].text_frame.text
    assert "2026年12月" in title_text
    assert "6500" in title_text
    assert "稳健增长" in title_text

    # Verify table preserved header row 0 and expanded to 4 rows (header + 3 data rows)
    out_tbl = [sh for sh in out_prs.slides[0].shapes if sh.has_table][0].table
    assert out_tbl.cell(0, 0).text == "部门名称"
    assert len(out_tbl.rows) == 4
    assert out_tbl.cell(3, 0).text == "华南区"

    # Verify native chart updated
    out_chart = [sh for sh in out_prs.slides[0].shapes if sh.has_chart][0].chart
    cats = [c.label for c in out_chart.plots[0].categories]
    assert cats == ["华东区", "华北区", "华南区"]

    # Verify placeholder chart rendered PNG inserted on slide 2
    s2_pics = [sh for sh in out_prs.slides[1].shapes if sh.shape_type == 13]
    assert len(s2_pics) == 1
