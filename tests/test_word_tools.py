import json
import zipfile

import pytest
from docx import Document
from docx.shared import Inches
from openpyxl import load_workbook
from PIL import Image

from engine import word_tools as wt
from engine.inspect import scan_placeholders
from engine.textops import build_pattern, make_repl_fn, iter_docx_paragraphs, replace_paragraph
from engine.util import ValidationError


def _all_text(path):
    doc = Document(str(path))
    parts = []
    for p in doc.paragraphs:
        parts.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    for s in doc.sections:
        for p in s.header.paragraphs:
            parts.append(p.text)
        for p in s.footer.paragraphs:
            parts.append(p.text)
    return "\n".join(parts)


def test_word_merge_samples(samples, tmp_path):
    out = tmp_path / "merged.docx"
    res = wt.word_merge([samples / "员工手册_2025版.docx", samples / "培训通知_2025版.docx"], out)
    assert res["merged"] == 2 and out.exists()
    assert res["method"] == "docxcompose"
    assert any("页眉/页脚" in w for w in res["warnings"])
    doc = Document(str(out))
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "员工手册（2025 版）" in text
    assert "关于开展 2025 年度专业技能培训的通知" in text
    from docx.oxml.ns import qn

    breaks = doc.element.body.findall(".//" + qn("w:br"))
    assert any(b.get(qn("w:type")) == "page" for b in breaks)

    out2 = tmp_path / "merged_nobreak.docx"
    res2 = wt.word_merge([samples / "员工手册_2025版.docx", samples / "培训通知_2025版.docx"], out2, page_break=False)
    doc2 = Document(str(out2))
    breaks2 = doc2.element.body.findall(".//" + qn("w:br"))
    assert not any(b.get(qn("w:type")) == "page" for b in breaks2)
    assert res2["page_break"] is False


def test_word_merge_single_and_errors(samples, tmp_path):
    out = tmp_path / "one.docx"
    res = wt.word_merge([samples / "员工手册_2025版.docx"], out)
    assert res["merged"] == 1 and out.exists()
    with pytest.raises(ValidationError):
        wt.word_merge([samples / "员工名单.xlsx"], out)
    with pytest.raises(ValidationError):
        wt.word_merge([], out)
    with pytest.raises(ValidationError):
        wt.word_merge([tmp_path / "missing.docx"], out)


def test_word_merge_image_preserved(samples, tmp_path):
    out = tmp_path / "with_img.docx"
    res = wt.word_merge([samples / "录用通知书模板.docx", samples / "培训通知_2025版.docx"], out)
    assert res["method"] == "docxcompose"
    doc = Document(str(out))
    assert len(doc.inline_shapes) == 1


def test_word_replace_dry_run_and_run(samples, tmp_path):
    inputs = [samples / "员工手册_2025版.docx", samples / "培训通知_2025版.docx"]
    before = {p.name: p.read_bytes() for p in inputs}
    dry = wt.word_replace(inputs, "2025", "2026", dry_run=True)
    assert dry["dry_run"] is True
    assert dry["total_replacements"] == 14
    counts = {f["file"]: f["replacements"] for f in dry["files"]}
    assert counts == {"员工手册_2025版.docx": 6, "培训通知_2025版.docx": 8}
    assert dry["files"][0]["samples"] and "2025" in dry["files"][0]["samples"][0]["before"]
    assert "2026" in dry["files"][0]["samples"][0]["after"]
    assert dry["outputs"] == []
    for p in inputs:  # 预览不写任何文件
        assert p.read_bytes() == before[p.name]

    out_dir = tmp_path / "replaced"
    res = wt.word_replace(inputs, "2025", "2026", output_dir=out_dir)
    assert res["total_replacements"] == 14
    assert len(res["outputs"]) == 2
    for p in inputs:  # 原文件不变
        assert p.read_bytes() == before[p.name]
    for name in ["员工手册_2025版.docx", "培训通知_2025版.docx"]:
        text = _all_text(out_dir / name)
        assert "2025" not in text and "2026" in text


def test_word_replace_in_place_and_rollback(tmp_path, monkeypatch):
    a = tmp_path / "a.docx"
    b = tmp_path / "b.docx"
    for p in (a, b):
        d = Document()
        d.add_paragraph("版本 2025 年")
        d.save(p)
    orig_a = a.read_bytes()
    res = wt.word_replace([a, b], "2025", "2026", in_place=True)
    assert res["in_place"] is True and res["total_replacements"] == 2
    assert "2026" in _all_text(a) and "2026" in _all_text(b)
    a2, b2 = tmp_path / "a2.docx", tmp_path / "b2.docx"
    for p in (a2, b2):
        d = Document()
        d.add_paragraph("版本 2025 年")
        d.save(p)
    state = {"n": 0}
    real_replace = wt._replace_doc

    def flaky(doc, pattern, repl, max_samples=3):
        state["n"] += 1
        if state["n"] == 2:
            raise RuntimeError("第二个文件处理失败")
        return real_replace(doc, pattern, repl, max_samples)

    monkeypatch.setattr(wt, "_replace_doc", flaky)
    orig_a2 = a2.read_bytes()
    with pytest.raises(RuntimeError):
        wt.word_replace([a2, b2], "2025", "2026", in_place=True)
    assert a2.read_bytes() == orig_a2  # 原子回滚：第一个文件未被改动
    assert "2025" in _all_text(a2)


def test_word_replace_headers_tables_and_cross_run_formatting(samples, tmp_path):
    out_dir = tmp_path / "o"
    res = wt.word_replace([samples / "录用通知书模板.docx"], "示例科技", "星辰科技", output_dir=out_dir)
    # 页眉 1 处 + 正文 1 处 + 落款 1 处 = 3
    assert res["total_replacements"] == 3
    text = _all_text(out_dir / "录用通知书模板.docx")
    assert "示例科技" not in text and text.count("星辰科技") == 3

    doc = Document()
    p = doc.add_paragraph()
    r1 = p.add_run("合同编号 2025-")
    r1.bold = True
    r2 = p.add_run("001，期限 2025 年")
    tpl = tmp_path / "fmt.docx"
    doc.save(tpl)
    out2 = tmp_path / "fmt_out.docx"
    res2 = wt.word_replace([tpl], "2025", "2026", output_dir=tmp_path / "o2")
    assert res2["total_replacements"] == 2
    d2 = Document(str(tmp_path / "o2" / "fmt.docx"))
    para = d2.paragraphs[0]
    assert para.text == "合同编号 2026-001，期限 2026 年"
    assert para.runs[0].bold is True and "2026" in para.runs[0].text


def test_replace_regex_and_ignore_case(tmp_path):
    doc = Document()
    doc.add_paragraph("abc ABC abc 2025年 2026年")
    p = tmp_path / "r.docx"
    doc.save(p)
    out_dir = tmp_path / "o"
    res = wt.word_replace([p], r"(\d{4})年", r"\1 年度", regex=True, output_dir=out_dir)
    assert res["total_replacements"] == 2
    assert Document(str(next(out_dir.glob("*.docx")))).paragraphs[0].text == "abc ABC abc 2025 年度 2026 年度"

    out2 = tmp_path / "o2"
    res2 = wt.word_replace([p], "abc", "X", ignore_case=True, output_dir=out2)
    assert res2["total_replacements"] == 3
    assert Document(str(next(out2.glob("*.docx")))).paragraphs[0].text.startswith("X X X")

    with pytest.raises(ValidationError) as ei:
        wt.word_replace([p], "(", "x", regex=True, dry_run=True)
    assert ei.value.code == "invalid_regex"
    with pytest.raises(ValidationError):
        wt.word_replace([p], "", "x", dry_run=True)
    with pytest.raises(ValidationError) as ei3:
        wt.word_replace([p], "(a)", r"\2", regex=True, dry_run=True)
    assert ei3.value.code == "invalid_replacement"
    with pytest.raises(ValidationError):
        wt.word_replace([p], "a", "b", output_dir=out_dir, in_place=True)


def test_textops_zero_width_and_empty_runs():
    from docx import Document as D

    doc = D()
    para = doc.add_paragraph()
    para.add_run("abc")
    pattern = build_pattern("", regex=False) if False else __import__("re").compile("^")
    assert replace_paragraph(para, pattern, lambda m: "X") == 0  # 零宽匹配被忽略
    assert para.text == "abc"


def test_word_extract_tables(samples, tmp_path):
    out = tmp_path / "tables.xlsx"
    res = wt.word_extract_tables([samples / "录用通知书模板.docx"], out)
    assert res["count"] == 1
    t = res["tables"][0]
    assert t["rows"] == 6 and t["cols"] == 2
    wb = load_workbook(str(out))
    ws = wb[t["sheet"]]
    assert ws["A1"].value == "职位" and ws["B1"].value == "{{职位}}"
    assert ws["A3"].value == "月薪（税前）"
    assert ws["A1"].font.bold

    # 嵌套表格
    doc = Document()
    doc.add_paragraph("外层")
    outer = doc.add_table(rows=1, cols=2)
    outer.cell(0, 0).text = "外单元格"
    inner = outer.cell(0, 1).add_table(rows=2, cols=1)
    inner.cell(0, 0).text = "内表头"
    inner.cell(1, 0).text = "内数据"
    nested = tmp_path / "nested.docx"
    doc.save(nested)
    out2 = tmp_path / "nested.xlsx"
    res2 = wt.word_extract_tables(nested, out2)
    assert res2["count"] == 2
    assert [t["table"] for t in res2["tables"]] == ["1", "1-1"]
    wb2 = load_workbook(str(out2))
    assert wb2[res2["tables"][1]["sheet"]]["A1"].value == "内表头"

    # 没有表格的文档
    out3 = tmp_path / "empty.xlsx"
    res3 = wt.word_extract_tables(samples / "员工手册_2025版.docx", out3)
    assert res3["count"] == 0
    assert "说明" in load_workbook(str(out3)).sheetnames


def test_word_extract_images(samples, tmp_path):
    out = tmp_path / "imgs.zip"
    res = wt.word_extract_images(samples / "录用通知书模板.docx", out)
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
    res2 = wt.word_extract_images(plain, tmp_path / "plain.zip")
    assert res2["count"] == 0
    with pytest.raises(ValidationError):
        wt.word_extract_images(samples / "员工名单.xlsx", out)
