from __future__ import annotations

from pathlib import Path

import docx
import openpyxl
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from office_autopilot.core.doc_tools import (
    batch_replace_docs,
    extract_word_tables,
    merge_ppt_decks,
    merge_word_docs,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.docs import (
    BatchReplaceParams,
    MergePptParams,
    MergeWordParams,
    ReplaceRule,
    WordExtractTablesParams,
)


def _make_kv_word(path: Path, kv: list[tuple[str, str]]) -> Path:
    d = docx.Document()
    d.add_heading("员工登记表", level=1)
    tbl = d.add_table(rows=len(kv), cols=2)
    for i, (k, v) in enumerate(kv):
        tbl.cell(i, 0).text = k
        tbl.cell(i, 1).text = v
    d.save(path)
    return path


def _make_row_table_word(path: Path, headers: list[str], rows: list[list[str]]) -> Path:
    d = docx.Document()
    tbl = d.add_table(rows=1 + len(rows), cols=len(headers))
    for c, h in enumerate(headers):
        tbl.cell(0, c).text = h
    for r_i, r in enumerate(rows, start=1):
        for c, val in enumerate(r):
            tbl.cell(r_i, c).text = val
    d.save(path)
    return path


def test_extract_word_tables_kv_form_and_missing_required_fields(tmp_path: Path):
    f1 = _make_kv_word(
        tmp_path / "zhangsan.docx",
        [("姓名", "张三"), ("部门", "研发部"), ("联系电话", "13800001111")],
    )
    f2 = _make_kv_word(
        tmp_path / "lisi.docx",
        [("姓名", "李四"), ("部门", "市场部"), ("联系电话", "")],
    )
    broken = tmp_path / "corrupt.docx"
    broken.write_bytes(b"NOT_A_DOCX")

    sb = RunSandbox.create(tmp_path / "runs", "docs.extract_word_tables")
    report = extract_word_tables(
        [f1, f2, broken],
        WordExtractTablesParams(
            mode="kv_form",
            field_labels=["姓名", "部门", "联系电话"],
            required_fields=["姓名", "联系电话"],
        ),
        sb,
    )
    assert report.status == "partial_success"
    assert report.metrics["missing_field_issues"] == 1
    wb = openpyxl.load_workbook(report.primary_output)
    assert wb.sheetnames == ["汇总数据", "缺漏汇总"]
    ws_data = wb["汇总数据"]
    assert ws_data.max_row == 3  # header + 2 valid files
    ws_miss = wb["缺漏汇总"]
    assert ws_miss.max_row == 2
    assert ws_miss["A2"].value == "lisi.docx"
    assert ws_miss["B2"].value == "联系电话"


def test_extract_word_tables_row_table_mode(tmp_path: Path):
    f1 = _make_row_table_word(tmp_path / "a.docx", ["项目", "预算"], [["项目A", "10万"], ["项目B", "20万"]])
    f2 = _make_row_table_word(tmp_path / "b.docx", ["项目", "预算"], [["项目C", "30万"]])

    sb = RunSandbox.create(tmp_path / "runs", "docs.extract_word_tables")
    report = extract_word_tables([f1, f2], WordExtractTablesParams(mode="row_table", table_index=0), sb)
    assert report.status == "success"
    wb = openpyxl.load_workbook(report.primary_output)
    ws = wb["汇总数据"]
    assert ws.max_row == 4  # header + 3 rows
    headers = [c.value for c in ws[1]]
    assert "_来源文件" in headers


def test_batch_replace_docs_dry_run_and_apply_word_header_table_and_ppt_notes(tmp_path: Path):
    wpath = tmp_path / "policy.docx"
    d = docx.Document()
    hp = d.sections[0].header.paragraphs[0]
    hr1 = hp.add_run("旧公司")
    hr1.bold = True
    hp.add_run("名称 2025")
    p = d.add_paragraph()
    r1 = p.add_run("欢迎加入旧公")
    r1.bold = True
    r2 = p.add_run("司名称（2025版）")
    tbl = d.add_table(rows=1, cols=1)
    tbl.cell(0, 0).text = "旧公司名称"
    d.save(wpath)

    ppath = tmp_path / "slides.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    pp = tb.text_frame.paragraphs[0]
    pr1 = pp.add_run()
    pr1.text = "旧公"
    pr1.font.bold = True
    pr1.font.size = Pt(20)
    pr1.font.color.rgb = RGBColor(0x11, 0x22, 0x33)
    pr2 = pp.add_run()
    pr2.text = "司名称 2025"
    s.notes_slide.notes_text_frame.text = "备注：旧公司名称"
    prs.save(ppath)

    rules = [
        ReplaceRule(find="旧公司名称", replace="新科技有限公司"),
        ReplaceRule(find=r"202\d", replace="2026", use_regex=True),
    ]

    sb_dry = RunSandbox.create(tmp_path / "runs_dry", "docs.batch_replace")
    rep_dry = batch_replace_docs([wpath, ppath], BatchReplaceParams(rules=rules, dry_run=True), sb_dry)
    assert rep_dry.status == "success"
    assert rep_dry.outputs == []
    assert rep_dry.metrics["total_hits"] >= 6

    sb_apply = RunSandbox.create(tmp_path / "runs_apply", "docs.batch_replace")
    rep_apply = batch_replace_docs(
        [wpath, ppath], BatchReplaceParams(rules=rules, dry_run=False, bundle_zip=False), sb_apply
    )
    assert rep_apply.status == "success"
    out_w = docx.Document(sb_apply.outputs_dir / "policy.docx")
    assert "新科技有限公司" in out_w.sections[0].header.paragraphs[0].text
    assert "2026" in out_w.sections[0].header.paragraphs[0].text
    assert "新科技有限公司（2026版）" in out_w.paragraphs[0].text
    assert out_w.paragraphs[0].runs[0].bold is True
    assert out_w.tables[0].cell(0, 0).text == "新科技有限公司"

    out_p = Presentation(sb_apply.outputs_dir / "slides.pptx")
    out_pp = out_p.slides[0].shapes[0].text_frame.paragraphs[0]
    assert out_pp.text == "新科技有限公司 2026"
    assert out_pp.runs[0].font.bold is True
    assert out_pp.runs[0].font.size == Pt(20)
    assert "新科技有限公司" in out_p.slides[0].notes_slide.notes_text_frame.text


def test_merge_word_docs_preserves_paragraphs_tables_images_with_page_break(tmp_path: Path):
    img = tmp_path / "pic.png"
    Image.new("RGB", (60, 40), color=(0, 128, 255)).save(img)

    w1 = tmp_path / "part1.docx"
    d1 = docx.Document()
    d1.add_paragraph("第一部分正文")
    d1.add_picture(str(img), width=docx.shared.Inches(1))
    d1.save(w1)

    w2 = tmp_path / "part2.docx"
    d2 = docx.Document()
    d2.add_paragraph("第二部分正文")
    t = d2.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "列1"
    t.cell(0, 1).text = "列2"
    d2.save(w2)

    sb = RunSandbox.create(tmp_path / "runs", "docs.merge_word")
    report = merge_word_docs([w1, w2], MergeWordParams(page_break_between=True), sb)
    assert report.status == "success"
    merged = docx.Document(report.primary_output)
    full_text = "\n".join(p.text for p in merged.paragraphs)
    assert "第一部分正文" in full_text
    assert "第二部分正文" in full_text
    assert len(merged.tables) == 1
    assert merged.tables[0].cell(0, 1).text == "列2"
    assert len(merged.inline_shapes) == 1


def test_merge_ppt_decks_merges_slides_and_warns_on_aspect_mismatch(tmp_path: Path):
    p1 = tmp_path / "deck1.pptx"
    prs1 = Presentation()
    prs1.slide_width = Inches(13.333)
    prs1.slide_height = Inches(7.5)
    s1 = prs1.slides.add_slide(prs1.slide_layouts[6])
    s1.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "第一份幻灯片"
    prs1.save(p1)

    p2 = tmp_path / "deck2.pptx"
    prs2 = Presentation()
    prs2.slide_width = Inches(10)
    prs2.slide_height = Inches(7.5)
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    s2.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "第二份幻灯片"
    prs2.save(p2)

    sb = RunSandbox.create(tmp_path / "runs", "docs.merge_ppt")
    report = merge_ppt_decks([p1, p2], MergePptParams(), sb)
    assert report.status == "success"
    assert any(w.code == "ASPECT_RATIO_MISMATCH" for w in report.warnings)
    out = Presentation(report.primary_output)
    assert len(out.slides) == 2
    assert "第二份幻灯片" in out.slides[1].shapes[0].text_frame.text
