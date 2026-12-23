"""中文业务示例文件生成器：一键生成可立即体验全部功能的示例数据。"""
from __future__ import annotations

import csv
import datetime as _dt
import json
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import Workbook

from .excel_tools import BODY_FONT, CELL_BORDER, _autofit, _style_header
from .util import human_size, write_json
from .workflow import default_workflow_recipe

FONT = "Microsoft YaHei"

SAMPLE_DESCRIPTIONS: Dict[str, Dict[str, str]] = {
    "员工名单.xlsx": {"kind": "xlsx", "desc": "12 名员工数据（批量生成录用通知书的数据源）", "use": "模板批量生成 / 数据源"},
    "录用通知书模板.docx": {"kind": "docx", "desc": "带 {{姓名}} 等占位符的 Word 模板（含表格、页眉页脚、Logo）", "use": "模板批量生成 / Word 工具"},
    "季度汇报模板.pptx": {"kind": "pptx", "desc": "带 {{公司}} {{季度}} 等占位符的 PPT 模板（4 页）", "use": "模板批量生成"},
    "季度数据.xlsx": {"kind": "xlsx", "desc": "2 家公司的季度数据（PPT 模板批量生成的数据源）", "use": "模板批量生成 / 数据源"},
    "多部门月报_A.xlsx": {"kind": "xlsx", "desc": "部门月报 A：含多余空格、文本日期、千分位数字、重复行与空行", "use": "Excel 合并 / 清洗 / 汇总"},
    "多部门月报_B.xlsx": {"kind": "xlsx", "desc": "部门月报 B：与 A 表头一致，含与 A 表重复的记录", "use": "Excel 合并 / 清洗 / 汇总"},
    "客户回款_C.csv": {"kind": "csv", "desc": "CSV 格式回款记录（UTF-8 BOM，中文表头）", "use": "Excel 合并 / CSV 数据源"},
    "员工手册_2025版.docx": {"kind": "docx", "desc": "含多处「2025」字样的制度文档", "use": "Word 批量替换 / 合并"},
    "培训通知_2025版.docx": {"kind": "docx", "desc": "含多处「2025」字样的通知文档", "use": "Word 批量替换 / 合并"},
    "演示蓝图.json": {"kind": "json", "desc": "7 页中文经营汇报蓝图（cover/kpi/bullets/table/section/closing）", "use": "PPT 蓝图生成"},
    "示例工作流.json": {"kind": "json", "desc": "可直接运行的 6 步自动化流水线配方", "use": "批处理工作流"},
    "示例合同.pdf": {"kind": "pdf", "desc": "3 页中文技术服务合同（含费用明细表格，可直接测试 PDF 合并 / 拆分 / 水印 / 加密 / 提取）", "use": "PDF 工具箱 / 文件夹监控"},
    "月度销售数据.xlsx": {"kind": "xlsx", "desc": "6 个月 × 3 个区域的销售数据（销售额 / 订单数 / 成本，可直接生成图表 PPT）", "use": "Excel → 图表 PPT / 文件夹监控"},
}


# ---------------------------------------------------------------------------
# 示例数据：员工名单
# ---------------------------------------------------------------------------
EMPLOYEES = [
    ("E001", "林晓彤", "产品部", "产品经理", 18500, _dt.date(2023, 3, 6), "lin.xiaotong@example.com", "13800001001"),
    ("E002", "陈志远", "研发部", "高级工程师", 26000, _dt.date(2021, 7, 12), "chen.zhiyuan@example.com", "13800001002"),
    ("E003", "王思雨", "市场部", "市场专员", 12000, _dt.date(2024, 2, 19), "wang.siyu@example.com", "13800001003"),
    ("E004", "赵子涵", "财务部", "财务主管", 21000, _dt.date(2020, 11, 2), "zhao.zihan@example.com", "13800001004"),
    ("E005", "周明轩", "研发部", "前端工程师", 22000, _dt.date(2022, 5, 16), "zhou.mingxuan@example.com", "13800001005"),
    ("E006", "吴佳怡", "人力资源部", "HRBP", 16000, _dt.date(2023, 9, 1), "wu.jiayi@example.com", "13800001006"),
    ("E007", "郑浩然", "产品部", "交互设计师", 17000, _dt.date(2023, 1, 9), "zheng.haoran@example.com", "13800001007"),
    ("E008", "孙婉清", "市场部", "品牌经理", 19500, _dt.date(2022, 8, 22), "sun.wanqing@example.com", "13800001008"),
    ("E009", "刘子墨", "研发部", "测试工程师", 18000, _dt.date(2024, 4, 8), "liu.zimo@example.com", "13800001009"),
    ("E010", "何静怡", "财务部", "会计", 13000, _dt.date(2024, 6, 17), "he.jingyi@example.com", "13800001010"),
    ("E011", "高远航", "研发部", "数据工程师", 24000, _dt.date(2022, 11, 28), "gao.yuanhang@example.com", "13800001011"),
    ("E012", "徐若溪", "产品部", "产品助理", 11000, _dt.date(2025, 1, 6), "xu.ruoxi@example.com", "13800001012"),
]


def make_employee_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "员工名单"
    headers = ["工号", "姓名", "部门", "职位", "月薪", "入职日期", "邮箱", "手机"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(headers))
    for r, emp in enumerate(EMPLOYEES, 2):
        for c, v in enumerate(emp, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if c == 6:
                cell.number_format = "yyyy-mm-dd"
            if c == 5:
                cell.number_format = "#,##0"
            if c == 8:
                cell.number_format = "@"
            if r % 2 == 1:
                from openpyxl.styles import PatternFill
                cell.fill = PatternFill("solid", fgColor="F5F7F5")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{1 + len(EMPLOYEES)}"
    _autofit(ws, skip_rows=(1,))
    wb.save(str(path))


def make_quarterly_data_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "季度数据"
    headers = ["公司", "季度", "汇报人", "营收", "客户数", "人数", "区域1", "目标1", "完成1", "区域2", "目标2", "完成2"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(headers))
    rows = [
        ("星辰科技有限公司", "2026 年第四季度", "林晓彤", "¥1,280 万", 36, 58, "华东", 500, 560, "华南", 300, 340),
        ("云帆数据服务有限公司", "2026 年第三季度", "陈志远", "¥860 万", 21, 42, "华北", 260, 248, "西南", 180, 205),
    ]
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
    ws.freeze_panes = "A2"
    _autofit(ws, skip_rows=(1,))
    wb.save(str(path))


# ---------------------------------------------------------------------------
# 示例数据：多部门月报 A / B 与 CSV
# ---------------------------------------------------------------------------
MONTHLY_HEADERS = ["记录编号", "日期", "部门", "负责人", "项目", "收入", "支出", "工时", "备注"]
MONTHLY_A = [
    ["M001", "2026/1/5", " 产品部 ", "林晓彤", "新客增长计划", 120000, 45000, 320, "  首批交付 "],
    ["M002", "2026/1/8", "研发部", "陈志远", "数据中台升级", "85,000", 30000, 260, ""],
    ["M003", _dt.date(2026, 1, 12), "市场部", "王思雨", "品牌焕新活动", 64000, "21,500", 180, "含外包设计"],
    ["M003", _dt.date(2026, 1, 12), "市场部", "王思雨", "品牌焕新活动", 64000, "21,500", 180, "含外包设计"],
    [None, None, None, None, None, None, None, None, None],
    ["M004", "2026年1月15日", "人力资源部 ", "吴佳怡", "春季校招", 0, 12000, 96, "3 月启动"],
    ["M005", "2026.1.18", "财务部", "赵子涵", "财务共享中心", "¥48,000", 15000, 140, "系统上线"],
    ["M006", "2026-01-21", "研发部", "周明轩", "官网改版", "56,000", 18000, 210, ""],
    ["M007", "2026/1/26", "产品部", "郑浩然", "会员体系 2.0", "92,000", 38000, 300, "验收通过"],
]
MONTHLY_B = [
    ["M008", "2026/2/2", "研发部", "陈志远", "数据中台升级（二期）", 78000, 26000, 240, ""],
    ["M009", "2026/2/5", " 市场部", "孙婉清", "行业峰会", 45000, "32,000", 160, "2 天活动"],
    ["M010", "2026/2/9", "财务部", "何静怡", "年度审计配合", 0, 8000, 88, ""],
    ["M008", "2026/2/2", "研发部", "陈志远", "数据中台升级（二期）", 78000, 26000, 240, "重复录入"],
    ["M011", "2026-2-14", "产品部", "林晓彤", "新客增长计划（二期）", "110,000", 41000, 290, ""],
    ["M012", "2026/2/20", "研发部", "高远航", "指标体系重构", "66,000", 22000, 230, "  "],
    ["M013", "2026/2/25", "人力资源部", "吴佳怡", "员工培训体系", 0, "9,000", 72, "线上课程"],
]
MONTHLY_C_CSV = [
    ["M014", "2026/3/3", "市场部", "王思雨", "春季推广", 52000, 16000, 120, "回款到账"],
    ["M015", "2026年3月8日", "产品部", "郑浩然", "会员体系 2.0", 38000, 9000, 80, "尾款"],
    ["M016", "2026/3/15", "研发部", "陈志远", "官网改版", 26000, 6000, 60, ""],
    ["M017", "2026/3/22", "财务部", "赵子涵", "财务共享中心", 18000, 4000, 50, "咨询服务"],
]


def make_monthly_xlsx(path: Path, rows: List[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "部门月报"
    for c, h in enumerate(MONTHLY_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(MONTHLY_HEADERS))
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if isinstance(v, _dt.date):
                cell.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"
    _autofit(ws, skip_rows=(1,))
    wb.save(str(path))


def make_monthly_csv(path: Path) -> None:
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(MONTHLY_HEADERS)
        for row in MONTHLY_C_CSV:
            writer.writerow(row)


# ---------------------------------------------------------------------------
# 示例模板 / 文档
# ---------------------------------------------------------------------------
def _make_logo_png(path: Path) -> Path:
    """用 Pillow 画一个简洁的绿色图标（避免依赖外部资源）。"""
    from PIL import Image, ImageDraw

    img = Image.new("RGBA", (180, 180), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([6, 6, 174, 174], radius=34, fill=(27, 67, 50, 255))
    # 三根柱状条 + 一条斜向上的折线（工程/增长意象）
    bars = [((38, 124), (62, 146)), ((78, 96), (102, 146)), ((118, 62), (142, 146))]
    for (x0, y0), (x1, y1) in bars:
        d.rounded_rectangle([x0, y0, x1, y1], radius=6, fill=(247, 246, 242, 255))
    d.line([(40, 100), (86, 72), (136, 40)], fill=(217, 164, 65, 255), width=8)
    d.ellipse([124, 28, 148, 52], fill=(217, 164, 65, 255))
    img.save(str(path))
    return path


def _set_cn_font(run, name: str = FONT, size=None, bold=None, color=None) -> None:
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn

    run.font.name = name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = rPr.makeelement(qn("w:rFonts"), {})
        rPr.append(rFonts)
    rFonts.set(qn("w:eastAsia"), name)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def make_offer_template(path: Path) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.95)
        section.right_margin = Inches(0.95)

    # 页眉（含占位符，用来验证页眉也能被填充）
    header_p = doc.sections[0].header.paragraphs[0]
    header_p.text = ""
    hr = header_p.add_run("示例科技有限公司  ·  人力资源部")
    _set_cn_font(hr, size=9, color="6B6A63")
    header_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    footer_p = doc.sections[0].footer.paragraphs[0]
    footer_p.text = ""
    fr = footer_p.add_run("候选人编号：{{工号}} ｜ 本文件由 OfficeAutoPilot 模板自动生成")
    _set_cn_font(fr, size=8.5, color="8A8880")
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Logo
    logo_path = Path(tempfile.mkdtemp(prefix="oap_logo_")) / "logo.png"
    _make_logo_png(logo_path)
    p_logo = doc.add_paragraph()
    p_logo.add_run().add_picture(str(logo_path), width=Inches(0.62))

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = title.add_run("录 用 通 知 书")
    _set_cn_font(tr, size=22, bold=True, color="1B4332")

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    sr = sub.add_run("编号：{{工号}}")
    _set_cn_font(sr, size=9.5, color="6B6A63")

    p = doc.add_paragraph()
    r = p.add_run("尊敬的 ")
    _set_cn_font(r, size=11)
    r2 = p.add_run("{{姓名}}")
    _set_cn_font(r2, size=11, bold=True)
    r3 = p.add_run(" 先生 / 女士：")
    _set_cn_font(r3, size=11)

    p = doc.add_paragraph()
    r = p.add_run("感谢您对示例科技有限公司的关注与信任！经过综合评估，我们很高兴地通知您：您已被正式录用，具体安排如下：")
    _set_cn_font(r, size=10.5)

    info = [
        ("职位", "{{职位}}"),
        ("所属部门", "{{部门}}"),
        ("月薪（税前）", "{{月薪}} 元"),
        ("入职日期", "{{入职日期}}"),
        ("工作地点", "上海市浦东新区张江路 88 号"),
        ("试用期", "3 个月"),
    ]
    table = doc.add_table(rows=len(info), cols=2)
    table.style = "Table Grid"
    for i, (k, v) in enumerate(info):
        c0, c1 = table.rows[i].cells
        c0.width = Inches(1.5)
        c1.width = Inches(4.6)
        p0 = c0.paragraphs[0]
        r0 = p0.add_run(k)
        _set_cn_font(r0, size=10, bold=True, color="1B4332")
        p1 = c1.paragraphs[0]
        r1 = p1.add_run(v)
        _set_cn_font(r1, size=10)
        # 给标签列加浅色底纹
        from docx.oxml import OxmlElement
        tcPr = c0._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "E7EFEA")
        tcPr.append(shd)

    p = doc.add_paragraph()
    r = p.add_run("请您于入职当日携带以下材料到人力资源部办理报到手续：")
    _set_cn_font(r, size=10.5)

    for line in [
        "1. 身份证原件及复印件；",
        "2. 学历、学位证书原件及复印件；",
        "3. 最近一份工作的离职证明；",
        "4. 一寸免冠照片 2 张。",
    ]:
        p = doc.add_paragraph(line, style="List Bullet")
        for run in p.runs:
            _set_cn_font(run, size=10.5)

    p = doc.add_paragraph()
    r = p.add_run("如对以上安排有任何疑问，请提前与我们联系。期待您的加入，一起做出更好的产品！")
    _set_cn_font(r, size=10.5)

    for _ in range(2):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run("示例科技有限公司  人力资源部")
    _set_cn_font(r, size=10.5, bold=True)
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r2 = p2.add_run("{{入职日期}}")
    _set_cn_font(r2, size=10.5)

    doc.save(str(path))
    try:
        logo_path.unlink()
        logo_path.parent.rmdir()
    except OSError:
        pass


def _sample_pptx_helpers():
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Inches, Pt

    def rgb(h):
        return RGBColor.from_string(h)

    def textbox(slide, x, y, w, h, text, size, color, bold=False, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = text
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)
        r.font.name = FONT
        rPr = r._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = rPr.makeelement(qn(tag), {})
                rPr.append(el)
            el.set("typeface", FONT)
        return tb

    def rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(color)
        s.line.fill.background()
        try:
            s.shadow.inherit = False
        except Exception:
            pass
        return s

    def bg(slide, color):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = rgb(color)

    return rgb, textbox, rect, bg, MSO_SHAPE, PP_ALIGN, MSO_ANCHOR


def make_quarter_template(path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt

    rgb, textbox, rect, bg, MSO_SHAPE, PP_ALIGN, _anchor = _sample_pptx_helpers()
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    green = "1B4332"
    paper = "F7F6F2"
    muted = "6B6A63"

    # 1) 封面
    s = prs.slides.add_slide(blank)
    bg(s, green)
    rect(s, 0, 0, 0.2, 7.5, "2D6A4F")
    textbox(s, 0.95, 2.3, 11.0, 0.9, "{{公司}}", 40, "F7F6F2", bold=True)
    rect(s, 0.98, 3.35, 1.1, 0.065, "D9A441")
    textbox(s, 0.98, 3.6, 11.0, 0.6, "{{季度}} 经营汇报", 24, "C3D3CA")
    textbox(s, 0.98, 6.5, 8.0, 0.4, "汇报人：{{汇报人}}", 13, "C3D3CA")

    # 2) 核心数据
    s = prs.slides.add_slide(blank)
    bg(s, paper)
    rect(s, 0.7, 0.55, 0.42, 0.07, green)
    textbox(s, 0.7, 0.9, 11.8, 0.7, "核心数据一览", 28, "1F2421", bold=True)
    rect(s, 0.7, 1.75, 11.9, 0.012, "E1DDD3")
    lines = [
        "本季度营业收入：{{营收}}",
        "新增合作客户：{{客户数}} 家",
        "团队在岗人数：{{人数}} 人",
        "重点区域：{{区域1}}、{{区域2}}",
    ]
    for i, line in enumerate(lines):
        y = 2.3 + i * 0.95
        rect(s, 0.85, y + 0.16, 0.1, 0.1, green)
        textbox(s, 1.15, y, 11.0, 0.6, line, 20, "1F2421")

    # 3) 区域业绩表格
    s = prs.slides.add_slide(blank)
    bg(s, paper)
    rect(s, 0.7, 0.55, 0.42, 0.07, green)
    textbox(s, 0.7, 0.9, 11.8, 0.7, "区域业绩", 28, "1F2421", bold=True)
    textbox(s, 0.7, 1.55, 11.8, 0.4, "单位：万元", 13, muted)
    rows, cols = 3, 3
    shape = s.shapes.add_table(rows, cols, Inches(0.7), Inches(2.15), Inches(11.9), Inches(1.8))
    table = shape.table
    data = [["区域", "目标（万元）", "完成（万元）"], ["{{区域1}}", "{{目标1}}", "{{完成1}}"], ["{{区域2}}", "{{目标2}}", "{{完成2}}"]]
    for r_i in range(rows):
        for c_i in range(cols):
            cell = table.cell(r_i, c_i)
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = data[r_i][c_i]
            run.font.name = FONT
            run.font.size = Pt(14)
            run.font.bold = r_i == 0
            run.font.color.rgb = rgb("F7F6F2" if r_i == 0 else "1F2421")
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(green if r_i == 0 else ("FFFFFF" if r_i % 2 == 1 else "F1F4F1"))
    textbox(s, 0.7, 4.3, 11.8, 0.4, "注：数据为示例演示用途", 11, muted)

    # 4) 结尾
    s = prs.slides.add_slide(blank)
    bg(s, green)
    textbox(s, 0.9, 2.7, 11.5, 1.0, "谢谢聆听", 40, "F7F6F2", bold=True, align=PP_ALIGN.CENTER)
    rect(s, 6.11, 3.95, 1.1, 0.065, "D9A441")
    textbox(s, 0.9, 4.2, 11.5, 0.6, "{{公司}} · {{季度}}", 17, "C3D3CA", align=PP_ALIGN.CENTER)
    prs.save(str(path))


def make_policy_docx(path: Path, title: str, paragraphs: List[str]) -> None:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    hr = h.add_run(title)
    _set_cn_font(hr, size=18, bold=True, color="1B4332")
    for text in paragraphs:
        p = doc.add_paragraph()
        r = p.add_run(text)
        _set_cn_font(r, size=10.5)
    doc.save(str(path))


# ---------------------------------------------------------------------------
# 蓝图与工作流
# ---------------------------------------------------------------------------
def default_blueprint() -> Dict[str, Any]:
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


# ---------------------------------------------------------------------------
# 示例数据：月度销售数据（Excel → 图表 PPT / 文件夹监控）
# ---------------------------------------------------------------------------
MONTHLY_SALES_HEADERS = ["月份", "区域", "产品线", "销售额", "订单数", "成本"]
MONTHLY_SALES_ROWS = [
    ("1月", "华东", "云平台", 128.5, 320, 54.2),
    ("1月", "华南", "数据服务", 86.0, 214, 39.8),
    ("1月", "华北", "智能硬件", 64.5, 158, 41.6),
    ("2月", "华东", "云平台", 116.0, 298, 49.3),
    ("2月", "华南", "数据服务", 92.4, 226, 42.1),
    ("2月", "华北", "智能硬件", 58.8, 142, 37.9),
    ("3月", "华东", "云平台", 142.3, 356, 59.4),
    ("3月", "华南", "数据服务", 101.6, 248, 46.5),
    ("3月", "华北", "智能硬件", 71.2, 171, 45.0),
    ("4月", "华东", "云平台", 150.8, 372, 62.1),
    ("4月", "华南", "数据服务", 98.2, 239, 44.8),
    ("4月", "华北", "智能硬件", 69.5, 166, 43.7),
    ("5月", "华东", "云平台", 158.6, 389, 65.0),
    ("5月", "华南", "数据服务", 110.3, 265, 50.2),
    ("5月", "华北", "智能硬件", 76.4, 182, 47.8),
    ("6月", "华东", "云平台", 171.2, 415, 69.3),
    ("6月", "华南", "数据服务", 118.9, 281, 53.6),
    ("6月", "华北", "智能硬件", 82.0, 195, 51.1),
]


def make_monthly_sales_xlsx(path: Path) -> None:
    from openpyxl.styles import PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "月度销售"
    for c, h in enumerate(MONTHLY_SALES_HEADERS, 1):
        ws.cell(row=1, column=c, value=h)
    _style_header(ws, 1, len(MONTHLY_SALES_HEADERS))
    for r, row in enumerate(MONTHLY_SALES_ROWS, 2):
        for c, v in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = CELL_BORDER
            if c in (4, 6):
                cell.number_format = "#,##0.0"
            elif c == 5:
                cell.number_format = "#,##0"
            if r % 2 == 1:
                cell.fill = PatternFill("solid", fgColor="F5F7F5")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{1 + len(MONTHLY_SALES_ROWS)}"
    _autofit(ws, skip_rows=(1,))
    wb.save(str(path))


# ---------------------------------------------------------------------------
# 示例数据：中文技术服务合同 PDF（含可提取表格，供 PDF 工具箱一键体验）
# ---------------------------------------------------------------------------
def make_contract_pdf(path: Path) -> None:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    from .pdf_tools import register_watermark_font

    font_name = register_watermark_font()["name"]
    title_style = ParagraphStyle("t", fontName=font_name, fontSize=20, leading=28,
                                 alignment=TA_CENTER, textColor=colors.HexColor("#1B4332"))
    sub_style = ParagraphStyle("sub", fontName=font_name, fontSize=10.5, leading=16,
                               alignment=TA_CENTER, textColor=colors.HexColor("#6B6A63"))
    h_style = ParagraphStyle("h", fontName=font_name, fontSize=12.5, leading=20,
                             alignment=TA_LEFT, textColor=colors.HexColor("#1B4332"))
    body = ParagraphStyle("b", fontName=font_name, fontSize=10.5, leading=17.5,
                          alignment=TA_LEFT, textColor=colors.HexColor("#1F2421"))
    small = ParagraphStyle("s", fontName=font_name, fontSize=9.5, leading=15,
                           alignment=TA_LEFT, textColor=colors.HexColor("#6B6A63"))

    def _table(data, widths, header=True, right_cols=()):
        rows = [[Paragraph(str(c), ParagraphStyle("c", fontName=font_name, fontSize=10, leading=14.5,
                                                   textColor=colors.white if (header and ri == 0) else colors.HexColor("#1F2421")))
                 for c in row] for ri, row in enumerate(data)]
        tb = Table(rows, colWidths=widths, hAlign="LEFT")
        style = [
            ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#B9B4A7")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F7F5")]),
        ]
        if header:
            style.append(("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1B4332")))
        tb.setStyle(TableStyle(style))
        return tb

    content_w = A4[0] - 2 * 56
    doc = SimpleDocTemplate(str(path), pagesize=A4, leftMargin=56, rightMargin=56,
                            topMargin=60, bottomMargin=56,
                            title="技术服务合同", author="OfficeAutoPilot 示例",
                            subject="中文技术服务合同示例（含费用明细表）")
    story: List[Any] = []
    # ---- 第 1 页：封面与双方信息 ----
    story.append(Spacer(1, 30 * mm))
    story.append(Paragraph("技术服务合同", title_style))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("合同编号：HT-2026-0128　　签订地点：上海市浦东新区", sub_style))
    story.append(Spacer(1, 14 * mm))
    parties = [
        ["甲方（委托方）", "星辰科技有限公司"],
        ["统一社会信用代码", "91310115MA1H8K2X7Q"],
        ["地址", "上海市浦东新区张江路 88 号 12 层"],
        ["法定代表人", "林晓彤"],
        ["乙方（服务方）", "云帆数据服务有限公司"],
        ["统一社会信用代码", "91310112MA1G5T9L2W"],
        ["地址", "上海市闵行区申长路 168 号 6 层"],
        ["法定代表人", "陈志远"],
    ]
    story.append(_table(parties, [content_w * 0.32, content_w * 0.68], header=True))
    story.append(Spacer(1, 10 * mm))
    story.append(Paragraph(
        "鉴于甲方拟升级企业数据中台并建设自动化报表体系，乙方具备相应的技术能力与服务经验，"
        "双方本着平等自愿、诚实信用的原则，经友好协商，就甲方委托乙方提供技术服务事宜达成如下协议，以资共同遵守。", body))
    story.append(PageBreak())
    # ---- 第 2 页：服务条款 ----
    story.append(Paragraph("第一条　服务内容", h_style))
    story.append(Paragraph(
        "1.1 乙方为甲方提供企业数据中台（二期）的方案设计、系统开发、部署上线与数据迁移服务。\n"
        "1.2 乙方负责完成月度经营报表自动化流程建设，覆盖财务、销售、运营三个业务域。\n"
        "1.3 乙方应在项目实施过程中提供必要的技术文档、操作手册与培训材料。", body))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("第二条　服务期限", h_style))
    story.append(Paragraph(
        "2.1 本项目的服务期限为 2026 年 2 月 1 日至 2026 年 6 月 30 日，共计 5 个月。\n"
        "2.2 如因甲方原因导致项目延期，双方应另行签署书面补充协议确认顺延期限。", body))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("第三条　双方权利与义务", h_style))
    story.append(Paragraph(
        "3.1 甲方应按约定提供项目所需的业务资料、测试环境与对接人员，并按时组织阶段验收。\n"
        "3.2 乙方应按项目计划保质保量完成服务内容，并指派项目经理陈志远全程负责沟通协调。\n"
        "3.3 任何一方变更项目联系人，应提前三个工作日书面通知对方。", body))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("第四条　保密条款", h_style))
    story.append(Paragraph(
        "4.1 双方对在履行本合同过程中知悉的对方商业秘密、技术资料及客户信息负有保密义务。\n"
        "4.2 保密义务不因本合同的终止或解除而失效，保密期限为合同终止后三年。", body))
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("第五条　违约责任", h_style))
    story.append(Paragraph(
        "5.1 任一方违反本合同约定，应在收到对方书面通知后十个工作日内完成整改。\n"
        "5.2 因违约给对方造成直接经济损失的，违约方应承担相应的赔偿责任。", body))
    story.append(PageBreak())
    # ---- 第 3 页：费用明细表 + 签署 ----
    story.append(Paragraph("第六条　服务费用及支付方式", h_style))
    story.append(Paragraph(
        "6.1 本合同服务费用总额为人民币 68,000 元（含税），分两期支付：合同签订后 10 个工作日内支付 40%，"
        "项目验收合格后 15 个工作日内支付剩余 60%。\n"
        "6.2 乙方应在收到款项后 5 个工作日内向甲方开具等额增值税专用发票。", body))
    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph("附表：费用明细", h_style))
    story.append(Spacer(1, 2 * mm))
    fee_rows = [
        ["项目", "数量", "单价（元）", "金额（元）"],
        ["需求调研与方案设计", "1", "12,000", "12,000"],
        ["系统开发与部署实施", "1", "44,000", "44,000"],
        ["数据迁移与接口联调", "1", "8,000", "8,000"],
        ["培训与售后支持", "1", "4,000", "4,000"],
        ["合计", "—", "—", "68,000"],
    ]
    story.append(_table(fee_rows, [content_w * 0.40, content_w * 0.12, content_w * 0.24, content_w * 0.24]))
    story.append(Spacer(1, 16 * mm))
    story.append(Paragraph("甲方（盖章）：星辰科技有限公司　　　　乙方（盖章）：云帆数据服务有限公司", body))
    story.append(Spacer(1, 6 * mm))
    story.append(Paragraph("授权代表签字：__________________　　　　　　授权代表签字：__________________", body))
    story.append(Spacer(1, 5 * mm))
    story.append(Paragraph("签订日期：2026 年 1 月 28 日", body))
    story.append(Spacer(1, 10 * mm))
    story.append(Paragraph("本示例文件由 OfficeAutoPilot 本地生成，仅用于演示 PDF 工具功能。", small))
    doc.build(story)


def make_all_samples(out_dir: "str | Path") -> Dict[str, Any]:
    """生成全部示例文件到 out_dir。可重复运行（会覆盖旧示例）。"""
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)

    make_employee_xlsx(out / "员工名单.xlsx")
    make_offer_template(out / "录用通知书模板.docx")
    make_quarter_template(out / "季度汇报模板.pptx")
    make_quarterly_data_xlsx(out / "季度数据.xlsx")
    make_monthly_xlsx(out / "多部门月报_A.xlsx", MONTHLY_A)
    make_monthly_xlsx(out / "多部门月报_B.xlsx", MONTHLY_B)
    make_monthly_csv(out / "客户回款_C.csv")
    make_policy_docx(out / "员工手册_2025版.docx", "员工手册（2025 版）", [
        "第一条  本手册自 2025 年 1 月 1 日起施行，适用于公司全体正式员工。",
        "第二条  2025 年度考勤制度：工作时间为周一至周五 9:00—18:00，午休 1 小时。",
        "第三条  2025 年度休假安排：员工依法享有法定节假日、年假、病假与婚假。",
        "第四条  2025 年度绩效评估每半年进行一次，评估结果与年度调薪挂钩。",
        "第五条  本手册由人力资源部负责解释，2025 年内如有修订将另行通知。",
    ])
    make_policy_docx(out / "培训通知_2025版.docx", "关于开展 2025 年度专业技能培训的通知", [
        "各部门：为进一步提升团队专业能力，公司计划于 2025 年 4 月开展 2025 年度专业技能培训。",
        "一、培训对象：2025 年 3 月 31 日前入职的全体员工。",
        "二、培训时间：2025 年 4 月 10 日至 2025 年 4 月 24 日，每周三、周五下午。",
        "三、考核方式：培训结束后进行在线测评，成绩计入 2025 年度个人发展记录。",
        "请各部门负责人于 2025 年 4 月 3 日前将参训名单报人力资源部。",
    ])
    write_json(out / "演示蓝图.json", default_blueprint())
    write_json(out / "示例工作流.json", default_workflow_recipe())
    make_contract_pdf(out / "示例合同.pdf")
    make_monthly_sales_xlsx(out / "月度销售数据.xlsx")

    files: List[Dict[str, Any]] = []
    for name, meta in SAMPLE_DESCRIPTIONS.items():
        p = out / name
        if p.exists():
            files.append({
                "name": name, "kind": meta["kind"], "description": meta["desc"],
                "use_for": meta["use"], "size": p.stat().st_size,
                "size_human": human_size(p.stat().st_size), "path": str(p),
            })
    return {"out_dir": str(out), "count": len(files), "files": files}
