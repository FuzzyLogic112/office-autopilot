from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches

from engine.inspect import detect_kind, inspect_file, scan_placeholders
from engine.util import ValidationError


def test_detect_kind(tmp_path):
    for name, kind in [("a.docx", "docx"), ("a.XLSX", "xlsx"), ("a.pptx", "pptx"), ("a.csv", "csv"), ("a.json", "json")]:
        p = tmp_path / name
        p.write_text("x")
        assert detect_kind(p) == kind
    with pytest.raises(ValidationError):
        detect_kind(tmp_path / "a.txt")


def test_inspect_docx_sample(samples):
    info = inspect_file(samples / "录用通知书模板.docx")
    assert info["kind"] == "docx"
    assert info["valid"] is True
    assert info["stats"]["tables"] == 1
    assert info["stats"]["images"] == 1
    ph = info["placeholders"]
    assert set(ph["names"]) == {"工号", "姓名", "职位", "部门", "月薪", "入职日期"}
    assert ph["counts"]["工号"] == 2  # 正文编号 + 页脚
    assert ph["counts"]["入职日期"] == 2  # 表格 + 落款
    codes = [i["code"] for i in info["issues"]]
    assert "unfilled_placeholder" in codes
    assert info["warnings"] >= 1 and info["errors"] == 0
    assert info["strict_failed"] is False
    strict = inspect_file(samples / "录用通知书模板.docx", strict=True)
    assert strict["strict_failed"] is True


def test_inspect_docx_headings_outline(tmp_path):
    doc = Document()
    doc.add_heading("第一章 总则", level=1)
    doc.add_heading("1.1 目的", level=2)
    doc.add_paragraph("正文 {{变量}}")
    p = tmp_path / "outline.docx"
    doc.save(p)
    info = inspect_file(p)
    assert [h["text"] for h in info["outline"]["headings"]] == ["第一章 总则", "1.1 目的"]
    assert info["placeholders"]["names"] == ["变量"]


def test_inspect_pptx_sample(samples):
    info = inspect_file(samples / "季度汇报模板.pptx")
    assert info["kind"] == "pptx"
    assert info["valid"] is True
    assert info["stats"]["slides"] == 4
    titles = [s["title"] for s in info["outline"]["slides"]]
    assert titles[0] == "星辰" or "{{公司}}" in titles[0]
    assert all(t for t in titles)  # 无标题占位符时用第一段文本兜底
    ph = info["placeholders"]["names"]
    for name in ["公司", "季度", "汇报人", "营收", "客户数", "人数", "区域1", "目标1", "完成1"]:
        assert name in ph


def test_inspect_xlsx_sample_and_empty_cells(samples):
    info = inspect_file(samples / "多部门月报_A.xlsx")
    assert info["kind"] == "xlsx"
    assert info["valid"] is True  # 回归：openpyxl 3.1 只读对象无 dimensions 时也能出大纲
    assert info["outline"]["sheets"][0]["name"] == "部门月报"
    assert info["stats"]["empty_cells"] >= 9
    assert info["stats"]["total_cells"] == 90
    assert any(i["code"] == "empty_cells" for i in info["issues"])


def test_inspect_xlsx_placeholders(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "报价"
    ws["A1"] = "项目：{{项目}}"
    ws["B2"] = "={{单价}}*2"
    ws["C3"] = "无占位符"
    p = tmp_path / "tpl.xlsx"
    wb.save(p)
    info = inspect_file(p)
    assert set(info["placeholders"]["names"]) == {"项目", "单价"}
    assert info["placeholders"]["locations"][0]["where"].startswith("报价!")
    assert info["stats"]["formula_cells"] == 1
    assert scan_placeholders(p) == ["项目", "单价"]


def test_inspect_csv_and_scan(samples, tmp_path):
    info = inspect_file(samples / "客户回款_C.csv")
    assert info["kind"] == "csv"
    assert info["valid"] is True
    assert info["stats"]["rows"] == 4
    assert "记录编号" in info["stats"]["header"]
    p = tmp_path / "ph.csv"
    p.write_text("列\n{{甲}}\n{{ 乙 }}\n", encoding="utf-8")
    assert scan_placeholders(p) == ["甲", "乙"]
    info2 = inspect_file(p)
    assert info2["placeholders"]["total"] == 2


def test_inspect_corrupt_and_missing(tmp_path):
    bad = tmp_path / "坏文件.docx"
    bad.write_bytes(b"this is not a docx")
    info = inspect_file(bad)
    assert info["valid"] is False
    assert info["errors"] >= 1
    assert info["issues"][0]["severity"] == "error"

    badx = tmp_path / "坏.xlsx"
    badx.write_bytes(b"nope")
    assert inspect_file(badx)["valid"] is False

    badp = tmp_path / "坏.pptx"
    badp.write_bytes(b"nope")
    assert inspect_file(badp)["valid"] is False

    with pytest.raises(ValidationError) as ei:
        inspect_file(tmp_path / "不存在.docx")
    assert ei.value.code == "file_not_found"

    txt = tmp_path / "a.txt"
    txt.write_text("hi")
    with pytest.raises(ValidationError) as ei2:
        inspect_file(txt)
    assert ei2.value.code == "unsupported_file_type"


def test_scan_placeholders_order_and_dedupe(tmp_path):
    doc = Document()
    doc.add_paragraph("{{乙}} 与 {{甲}} 和 {{乙}}")
    table = doc.add_table(rows=1, cols=1)
    table.cell(0, 0).paragraphs[0].add_run("{{丙}}")
    header = doc.sections[0].header.paragraphs[0]
    header.text = "页眉 {{ 页眉变量 }}"
    p = tmp_path / "p.docx"
    doc.save(p)
    assert scan_placeholders(p) == ["乙", "甲", "丙", "页眉变量"]
    info = inspect_file(p)
    assert info["placeholders"]["counts"]["乙"] == 2


def test_scan_placeholders_pptx_tables_and_notes(tmp_path):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.text = "标题 {{标题变量}}"
    s.notes_slide.notes_text_frame.text = "备注 {{备注变量}}"
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    shape = s2.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(4), Inches(2))
    shape.table.cell(0, 0).text = "{{表头}}"
    p = tmp_path / "p.pptx"
    prs.save(p)
    info = inspect_file(p)
    assert set(info["placeholders"]["names"]) == {"标题变量", "备注变量", "表头"}
    assert info["stats"]["slides"] == 2
