from __future__ import annotations

import datetime as dt
import json
import os
import zipfile
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from office_autopilot.core import util
from office_autopilot.core.blueprint import THEMES, generate_deck, validate_blueprint
from office_autopilot.core.inspect_tools import detect_kind, inspect_file, scan_placeholders
from office_autopilot.core.oap_extract import ppt_extract as pt_extract
from office_autopilot.core.oap_extract import word_extract_images
from office_autopilot.core.util import (
    AtomicBatch,
    AtomicDir,
    EngineError,
    ValidationError,
    display_width,
    ensure_within,
    format_value,
    human_size,
    safe_filename,
    safe_stem,
    to_number,
    unique_name,
    zip_files,
)
from office_autopilot.samples import default_blueprint


# ===========================================================================
# util
# ===========================================================================
def test_format_value_variants():
    assert format_value(None) == ""
    assert format_value(True) == "是"
    assert format_value(False) == "否"
    assert format_value(3) == "3"
    assert format_value(3.0) == "3"
    assert format_value(3.50) == "3.5"
    assert format_value(float("nan")) == ""
    assert format_value(dt.date(2026, 1, 5)) == "2026-01-05"
    assert format_value(dt.datetime(2026, 1, 5, 0, 0)) == "2026-01-05"
    assert format_value(dt.datetime(2026, 1, 5, 9, 30)) == "2026-01-05 09:30"
    assert format_value("  你好  ") == "你好"


def test_to_number():
    assert to_number(5) == 5.0
    assert to_number("1,234.50") == 1234.5
    assert to_number("¥1,200") == 1200.0
    assert to_number("￥ 3 000") == 3000.0
    assert to_number("12.5%") == pytest.approx(0.125)
    assert to_number("abc") is None
    assert to_number("") is None
    assert to_number(None) is None
    assert to_number(True) is None
    assert to_number("１２３") == 123.0  # 全角数字


def test_safe_filename_and_stem():
    assert safe_filename('a/b\\c:d*e?f"g<h>i|j') == "a_b_c_d_e_f_g_h_i_j"
    assert safe_filename("  合同:2026  ", "x") == "合同_2026"
    assert safe_filename("", "回退") == "回退"
    assert safe_filename("...") == "未命名"
    long = "很长的名字" * 40 + ".docx"
    out = safe_filename(long)
    assert len(out) <= 120 and out.endswith(".docx")
    assert safe_stem("测试" * 50, "x", 20) == "测试" * 10


def test_display_width_and_unique_name():
    assert display_width("abc") == 3
    assert display_width("中文") == 4
    used = set()
    assert unique_name(used, "a.docx") == "a.docx"
    used.add("a.docx")
    assert unique_name(used, "a.docx") == "a_2.docx"
    used.add("a_2.docx")
    assert unique_name(used, "a.docx") == "a_3.docx"


def test_human_size_and_zip(tmp_path):
    assert human_size(500) == "500 B"
    assert human_size(2048) == "2.0 KB"
    f1 = tmp_path / "a.txt"
    f2 = tmp_path / "b.txt"
    f1.write_text("hello", encoding="utf-8")
    f2.write_text("world", encoding="utf-8")
    zp = zip_files([f1, f2], tmp_path / "out" / "pkg.zip")
    assert zp.exists()
    import zipfile

    with zipfile.ZipFile(zp) as zf:
        assert sorted(zf.namelist()) == ["a.txt", "b.txt"]
        assert zf.read("a.txt") == b"hello"


def test_atomic_dir_commit_and_abort(tmp_path):
    dest = tmp_path / "dest"
    stage = AtomicDir()
    p1 = stage.path("x.txt")
    p2 = stage.path("sub", "y.txt")
    p1.write_text("1", encoding="utf-8")
    p2.write_text("2", encoding="utf-8")
    assert not dest.exists()
    moved = stage.commit(dest)
    assert len(moved) == 2
    assert (dest / "x.txt").read_text() == "1"
    assert (dest / "sub" / "y.txt").read_text() == "2"
    assert not stage.root.exists()

    stage2 = AtomicDir()
    stage2.path("z.txt").write_text("z", encoding="utf-8")
    with pytest.raises(RuntimeError):
        with stage2:
            raise RuntimeError("boom")
    assert not stage2.root.exists()
    assert not (dest / "z.txt").exists()


def test_atomic_batch_commit_and_rollback(tmp_path):
    a = tmp_path / "a.txt"
    b = tmp_path / "b.txt"
    a.write_text("original-a", encoding="utf-8")
    b.write_text("original-b", encoding="utf-8")

    with AtomicBatch() as batch:
        sa = batch.stage(a)
        sb = batch.stage(b)
        sa.write_text("new-a", encoding="utf-8")
        sb.write_text("new-b", encoding="utf-8")
        assert a.read_text() == "original-a"  # 提交前原文件不变
        batch.commit()
    assert a.read_text() == "new-a"
    assert b.read_text() == "new-b"

    # 异常时不提交：原始文件保持不变
    with pytest.raises(RuntimeError):
        with AtomicBatch() as batch:
            sa = batch.stage(a)
            sa.write_text("broken", encoding="utf-8")
            raise RuntimeError("fail")
    assert a.read_text() == "new-a"

    # 提交过程中第 2 个文件替换失败 → 第 1 个文件必须被恢复
    real_replace = os.replace
    calls = {"n": 0}

    def flaky_replace(src, dst):
        calls["n"] += 1
        if str(dst).endswith("b.txt"):
            raise OSError("simulated failure on b")
        return real_replace(src, dst)

    batch = AtomicBatch()
    sa = batch.stage(a)
    sb = batch.stage(b)
    sa.write_text("changed-a", encoding="utf-8")
    sb.write_text("changed-b", encoding="utf-8")
    orig_replace = os.replace
    os.replace = flaky_replace
    try:
        with pytest.raises(OSError):
            batch.commit()
    finally:
        os.replace = orig_replace
    assert a.read_text() == "new-a"  # 已回滚
    assert b.read_text() == "new-b"
    assert calls["n"] >= 2


def test_ensure_within(tmp_path):
    base = tmp_path / "base"
    base.mkdir()
    ok = ensure_within(base, base / "x" / "y.txt")
    assert str(ok).startswith(str(base.resolve()))
    with pytest.raises(EngineError):
        ensure_within(base, tmp_path / "outside.txt")
    with pytest.raises(EngineError):
        ensure_within(base, base / ".." / "escape.txt")


def test_engine_error_to_dict():
    err = ValidationError("bad", code="bad_input", details={"x": 1})
    assert err.to_dict() == {"code": "bad_input", "message": "bad", "details": {"x": 1}}
    assert EngineError("c", "m").to_dict() == {"code": "c", "message": "m"}


# ===========================================================================
# inspect
# ===========================================================================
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


# ===========================================================================
# blueprint / outline / extract images
# ===========================================================================
def test_ppt_extract(samples, tmp_path):
    out_x = tmp_path / "outline.xlsx"
    out_m = tmp_path / "outline.md"
    res = pt_extract([samples / "季度汇报模板.pptx"], out_xlsx=out_x, out_md=out_m)
    assert res["slides_count"] == 4
    deck = res["decks"][0]
    slides = deck["slides"]
    assert slides[0]["title"].startswith("{{公司}}") or "经营汇报" in " ".join(slides[0]["body"])
    assert "核心数据一览" in slides[1]["title"]
    assert any("{{营收}}" in b for b in slides[1]["body"])
    assert len(slides[2]["tables"]) == 1
    assert slides[2]["tables"][0][0] == ["区域", "目标（万元）", "完成（万元）"]

    wb = load_workbook(str(out_x))
    assert "幻灯片清单" in wb.sheetnames and "表格明细" in wb.sheetnames
    ws = wb["幻灯片清单"]
    assert ws.max_row == 5
    assert ws["A1"].value == "文件" and ws["C3"].value == "核心数据一览"
    ws2 = wb["表格明细"]
    assert ws2.max_row == 4  # 表头 + 表格 3 行
    assert ws2["A2"].value == "季度汇报模板.pptx"
    md = out_m.read_text(encoding="utf-8")
    assert "# 演示文稿大纲" in md and "### 第 2 页 · 核心数据一览" in md
    assert "| 区域 | 目标（万元） | 完成（万元） |" in md
    # 不带 note 的表格演示文稿也应能提取
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.notes_slide.notes_text_frame.text = "只有备注"
    nb = tmp_path / "notes.pptx"
    prs.save(nb)
    res2 = pt_extract(nb, out_xlsx=tmp_path / "n.xlsx")
    assert res2["decks"][0]["slides"][0]["notes"] == "只有备注"
    with pytest.raises(ValidationError):
        pt_extract([samples / "季度汇报模板.pptx"])




def _check_deck(path, expected_slides, theme="slate"):
    prs = Presentation(str(path))
    assert len(prs.slides) == expected_slides
    assert prs.slide_width == Inches(13.333) or abs(prs.slide_width - Inches(13.333)) < 2000
    assert abs(prs.slide_height - Inches(7.5)) < 2000
    for s in prs.slides:
        assert len(s.shapes) >= 3
    return prs


def test_blueprint_default_and_themes(tmp_path):
    bp = default_blueprint()
    assert bp["title"] in ("2026 年度业务复盘",)
    out = tmp_path / "deck.pptx"
    res = generate_deck(bp, out, theme="slate")
    assert res["slides"] == 7 and res["theme"] == "slate"
    prs = _check_deck(out, 7)
    # 演讲者备注写入
    assert "开场" in prs.slides[0].notes_slide.notes_text_frame.text
    # 第 4 页是表格页
    table_slides = [s for s in prs.slides if any(sh.has_table for sh in s.shapes)]
    assert len(table_slides) == 1
    tbl = [sh.table for sh in table_slides[0].shapes if sh.has_table][0]
    assert tbl.cell(0, 0).text == "区域"
    assert tbl.cell(1, 0).text == "华东"
    assert tbl.cell(5, 4).text == "101%"

    for theme in THEMES:
        o = tmp_path / f"{theme}.pptx"
        r = generate_deck(default_blueprint(), o, theme=theme)
        assert r["theme"] == theme
        _check_deck(o, 7, theme)

    # 蓝图内自带 theme，CLI 参数覆盖优先
    bp2 = dict(default_blueprint(), theme="warm")
    o2 = tmp_path / "t2.pptx"
    assert generate_deck(bp2, o2)["theme"] == "warm"
    assert generate_deck(bp2, o2, theme="mono")["theme"] == "mono"


def test_blueprint_string_json_and_validation(tmp_path):
    minimal = {"title": "极简", "slides": [{"type": "cover", "title": "封面"}, {"type": "closing", "title": "谢谢"}]}
    out = tmp_path / "min.pptx"
    res = generate_deck(json.dumps(minimal, ensure_ascii=False), out)
    assert res["slides"] == 2
    _check_deck(out, 2)

    bad_cases = [
        ("not a dict", "invalid_blueprint"),
        ({"slides": []}, "invalid_blueprint"),
        ({"title": "x", "slides": []}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "unknown"}]}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "kpi", "title": "k", "items": []}]}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "kpi", "title": "k", "items": [{"label": "a"}]}]}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "bullets", "bullets": []}]}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "table", "columns": ["a"], "rows": []}]}, "invalid_blueprint"),
        ({"title": "x", "slides": [{"type": "table", "columns": [], "rows": [["1"]]}]}, "invalid_blueprint"),
        ({"title": "x", "theme": "neon", "slides": [{"type": "closing"}]}, "invalid_blueprint"),
    ]
    for bp, code in bad_cases:
        with pytest.raises(ValidationError) as ei:
            validate_blueprint(bp)
        assert ei.value.code == code

    # 行列不一致给出告警而不是报错
    mismatch = {"title": "x", "slides": [{"type": "table", "columns": ["a", "b"], "rows": [["1"], ["1", "2", "3"]]}]}
    norm, warnings = validate_blueprint(mismatch)
    assert norm["slides"][0]["rows"] == [["1", ""], ["1", "2"]]
    assert any("列数" in w for w in warnings)


def test_blueprint_generated_unfilled_placeholders_none(tmp_path):
    out = tmp_path / "b.pptx"
    generate_deck(default_blueprint(), out)
    assert scan_placeholders(out) == []
    # 生成的 PPT 仍可被 python-pptx 打开并提取大纲
    res = pt_extract(out, out_md=tmp_path / "b.md")
    assert res["slides_count"] == 7
    titles = [s["title"] for s in res["decks"][0]["slides"]]
    assert "Q4 核心指标" in titles


def test_word_extract_images(samples, tmp_path):
    out = tmp_path / "imgs.zip"
    res = word_extract_images(samples / "录用通知书模板.docx", out)
    assert res["count"] == 1
    assert res["images"][0]["content_type"] == "image/png"
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        assert any(n.endswith(".png") for n in names)
        assert "manifest.json" in names
        manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
        assert manifest["count"] == 1
        png = [n for n in names if n.endswith(".png")][0]
        assert zf.read(png)[:8] == b"\x89PNG\r\n\x1a\n"

    plain = tmp_path / "plain.docx"
    d = Document()
    d.add_paragraph("没有图片")
    d.save(plain)
    res2 = word_extract_images(plain, tmp_path / "plain.zip")
    assert res2["count"] == 0
    with pytest.raises(ValidationError):
        word_extract_images(samples / "员工名单.xlsx", out)
