from __future__ import annotations

from pathlib import Path
from typing import Any

import docx
import openpyxl
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


def _save_xlsx(path: Path, rows: list[list], sheet_name: str = "Sheet1") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def _make_badge_png(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    im = Image.new("RGB", (240, 140), color=(30, 58, 95))
    draw = ImageDraw.Draw(im)
    draw.rectangle([10, 10, 230, 130], outline=(217, 119, 6), width=5)
    draw.ellipse([90, 35, 150, 95], fill=(217, 119, 6))
    im.save(path, format="PNG")
    return path


def generate_all_samples(out_dir: Path) -> dict[str, list[Path]]:
    """Generate realistic Chinese demo Excel/Word/PPT/PNG fixtures for all 3 built-in recipes."""
    out_dir = Path(out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    # --- Scenario 1: Monthly report flow ---
    s1_dir = out_dir / "01_月度经营汇报"
    dept_a = _save_xlsx(
        s1_dir / "华东区_销售数据.xlsx",
        [
            ["部门", "负责人", "销售额", "完成率"],
            ["华东区", "林晓明", 420, 1.08],
            ["华东区", "陈思雨", 380, 1.02],
        ],
    )
    dept_b = _save_xlsx(
        s1_dir / "华北区_销售数据.xlsx",
        [
            ["部门", "负责人", "销售额", "完成率"],
            ["华北区", "周志强", 310, 0.96],
            ["华北区", "吴敏", 290, 1.04],
        ],
    )
    dept_c = _save_xlsx(
        s1_dir / "华南区_销售数据.xlsx",
        [
            ["部门", "负责人", "销售额", "完成率"],
            ["华南区", "赵航", 460, 1.15],
        ],
    )

    word_tpl = s1_dir / "经营月报模板.docx"
    wdoc = docx.Document()
    wdoc.add_heading("{{ 汇报月份 }} 区域经营汇总月报", level=1)
    wdoc.add_paragraph("统计部门数：{{ summary.count }}｜销售额总计：{{ summary.销售额_sum_sum }} 万元")
    tbl = wdoc.add_table(rows=4, cols=3)
    tbl.cell(0, 0).text = "部门"
    tbl.cell(0, 1).text = "销售额合计（万元）"
    tbl.cell(0, 2).text = "平均完成率"
    tbl.cell(1, 0).text = "{%tr for r in rows %}"
    tbl.cell(2, 0).text = "{{ r.部门 }}"
    tbl.cell(2, 1).text = "{{ r.销售额_sum }}"
    tbl.cell(2, 2).text = "{{ r.完成率_mean }}"
    tbl.cell(3, 0).text = "{%tr endfor %}"
    wdoc.save(word_tpl)

    ppt_tpl = s1_dir / "经营月报母版.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])
    t1 = slide1.shapes.add_textbox(Inches(0.9), Inches(1.8), Inches(11.5), Inches(1.2))
    p1 = t1.text_frame.paragraphs[0]
    r1 = p1.add_run()
    r1.text = "{{汇报月份}} 经营分析汇报"
    r1.font.size = Pt(36)
    r1.font.bold = True
    r1.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
    sub = slide1.shapes.add_textbox(Inches(0.9), Inches(3.2), Inches(11.5), Inches(0.8))
    sub.text_frame.text = "覆盖区域数：{{总行数}} ｜ 总额合计：{{销售额_sum_合计}} 万元"

    slide2 = prs.slides.add_slide(prs.slide_layouts[6])
    slide2.shapes.add_textbox(Inches(0.7), Inches(0.4), Inches(10), Inches(0.6)).text_frame.text = (
        "{{汇报月份}} 各大区业绩明细与图表"
    )
    tbl_sh = slide2.shapes.add_table(2, 3, Inches(0.7), Inches(1.3), Inches(5.4), Inches(2.2))
    tbl_sh.table.cell(0, 0).text = "部门"
    tbl_sh.table.cell(0, 1).text = "销售额（万元）"
    tbl_sh.table.cell(0, 2).text = "平均完成率"
    tbl_sh.table.cell(1, 0).text = "-"
    tbl_sh.table.cell(1, 1).text = "0"
    tbl_sh.table.cell(1, 2).text = "0"
    chart_box = slide2.shapes.add_textbox(Inches(6.4), Inches(1.3), Inches(6.2), Inches(4.5))
    chart_box.text_frame.text = "{{chart:dept_sales}}"
    prs.save(ppt_tpl)

    # --- Scenario 2: HR batch docs flow ---
    s2_dir = out_dir / "02_人事批量发函制证"
    assets_dir = s2_dir / "assets"
    badge_png = _make_badge_png(assets_dir / "award_badge.png")
    hr_roster = _save_xlsx(
        s2_dir / "优秀员工名单.xlsx",
        [
            ["工号", "姓名", "部门", "入职日期", "奖项名称", "徽章"],
            ["E101", "  张明  ", "研发中心", "2024/03/15", "年度创新之星", "award_badge.png"],
            ["E102", "李婷", "运营部", "2023-08-01", "卓越服务奖", "award_badge.png"],
            ["E103", "", "财务部", "2025-01-10", "敬业标兵", "award_badge.png"],  # intentionally missing required name
        ],
    )
    notice_tpl = s2_dir / "表彰通知书模板.docx"
    ndoc = docx.Document()
    ndoc.add_heading("年度优秀员工表彰通知书", level=1)
    ndoc.add_paragraph("{{ 部门 }} {{ 姓名 }} 同事（工号：{{ 工号 }}，入职日期：{{ 入职日期 }}）：")
    ndoc.add_paragraph("经公司评审，特授予您「{{ 奖项名称 }}」荣誉称号，特发此函以资鼓励。")
    ndoc.save(notice_tpl)

    cert_tpl = s2_dir / "荣誉证书模板.pptx"
    cprs = Presentation()
    cprs.slide_width = Inches(13.333)
    cprs.slide_height = Inches(7.5)
    cs = cprs.slides.add_slide(cprs.slide_layouts[6])
    ct = cs.shapes.add_textbox(Inches(1.2), Inches(1.0), Inches(10.8), Inches(1.0))
    cp = ct.text_frame.paragraphs[0]
    cr = cp.add_run()
    cr.text = "荣 誉 证 书"
    cr.font.size = Pt(40)
    cr.font.bold = True
    cr.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
    cs.shapes.add_textbox(Inches(1.2), Inches(2.6), Inches(10.8), Inches(1.5)).text_frame.text = (
        "兹授予 {{部门}} {{姓名}} 同志「{{奖项名称}}」称号！"
    )
    cs.shapes.add_textbox(Inches(9.5), Inches(4.8), Inches(2.4), Inches(1.5)).text_frame.text = "{{img:徽章}}"
    cprs.save(cert_tpl)

    # --- Scenario 3: Reverse Word form collection ---
    s3_dir = out_dir / "03_登记表反向汇总"
    s3_dir.mkdir(parents=True, exist_ok=True)
    form_files: list[Path] = []
    form_data = [
        ("王磊_登记表.docx", [("姓名", "王磊"), ("部门", "研发中心"), ("岗位", "后端工程师"), ("入职日期", "2026-09-01"), ("联系电话", "13800138001")]),
        ("刘洋_登记表.docx", [("姓名", "刘洋"), ("部门", "产品部"), ("岗位", "产品经理"), ("入职日期", "2026-10-12"), ("联系电话", "")]),  # missing phone
        ("陈雪_登记表.docx", [("姓名", "陈雪"), ("部门", "财务部"), ("岗位", "会计"), ("入职日期", "2026-11-03"), ("联系电话", "13900139003")]),
    ]
    for fname, pairs in form_data:
        fp = s3_dir / fname
        fd = docx.Document()
        fd.add_heading("员工基础信息登记表", level=1)
        ft = fd.add_table(rows=len(pairs), cols=2)
        for idx, (k, v) in enumerate(pairs):
            ft.cell(idx, 0).text = k
            ft.cell(idx, 1).text = v
        fd.save(fp)
        form_files.append(fp)

    return {
        "monthly_dept_excels": [dept_a, dept_b, dept_c],
        "monthly_word_template": [word_tpl],
        "monthly_ppt_template": [ppt_tpl],
        "hr_roster": [hr_roster],
        "hr_notice_template": [notice_tpl],
        "hr_cert_template": [cert_tpl],
        "hr_assets_dir": [assets_dir],
        "hr_badge_png": [badge_png],
        "form_word_files": form_files,
    }


def default_blueprint() -> dict[str, Any]:
    return {
        "title": "2026 年度业务复盘",
        "subtitle": "增长、效率与下一步布局",
        "theme": "slate",
        "footer": "战略与运营部 · 内部资料",
        "slides": [
            {"type": "cover", "title": "2026 年度业务复盘", "subtitle": "增长、效率与下一步布局",
             "meta": "2026 年 12 月 · 战略与运营部", "notes": "开场：用 1 分钟说明本次复盘的范围与数据口径。"},
            {"type": "kpi", "title": "Q4 核心指标", "subtitle": "同比口径，财务快报复核", "items": [
                {"label": "季度营收", "value": "¥1,280 万", "delta": "+18.2%", "note": "同比"},
                {"label": "毛利率", "value": "42.6%", "delta": "+2.4 pct", "note": "环比提升"},
                {"label": "新增客户", "value": "36 家", "delta": "+9 家", "note": "其中大客户 5 家"},
                {"label": "交付项目", "value": "28 个", "delta": "-2 个", "note": "聚焦高质量交付"},
            ]},
            {"type": "bullets", "title": "本季度三件大事", "subtitle": "聚焦交付质量与组织效率", "bullets": [
                "数据中台二期上线，报表产出时间由 3 天缩短至 4 小时",
                "新客增长计划完成首批交付，续约意向率达到 82%",
                {"text": "组织效率持续改善", "level": 0},
                {"text": "研发交付周期缩短 15%，线上缺陷率下降 22%", "level": 1},
                {"text": "财务共享中心上线，报销平均处理时长降至 1.5 天", "level": 1},
            ], "notes": "重点讲第二件：续约意向率是下一季度收入的基本盘。"},
            {"type": "table", "title": "区域业绩概览", "subtitle": "单位：万元", "columns": ["区域", "Q3 实际", "Q4 目标", "Q4 实际", "完成率"],
             "rows": [
                 ["华东", "520", "560", "588", "105%"],
                 ["华南", "310", "340", "356", "105%"],
                 ["华北", "260", "280", "262", "94%"],
                 ["西南", "180", "205", "198", "97%"],
                 ["合计", "1,270", "1,385", "1,404", "101%"],
             ], "note": "数据来源：财务快报（未经审计）"},
            {"type": "section", "title": "下一步计划", "subtitle": "2027 年 Q1 三大重点"},
            {"type": "bullets", "title": "2027 Q1 重点行动", "bullets": [
                "完成华北区域渠道调整，目标 Q1 完成率回到 100% 以上",
                "把数据中台的自动化报表能力推广到全部 6 个部门",
                "上线会员体系 2.0，首批覆盖 3 万存量会员",
                "建立季度客户回访机制，重点客户回访覆盖率 100%",
            ]},
            {"type": "closing", "title": "谢谢", "subtitle": "让每一份文档自动就位",
             "meta": "OfficeAutoPilot · 本地零 AI 确定性生成"},
        ],
    }


