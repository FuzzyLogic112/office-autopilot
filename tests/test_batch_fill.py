import zipfile

import pytest
from docx import Document
from openpyxl import Workbook, load_workbook
from pptx import Presentation

from engine import batch_fill as bf
from engine.batch_fill import (
    auto_map,
    batch_fill,
    fill_docx,
    fill_pptx,
    fill_xlsx,
    read_data_source,
    render_filename,
)
from engine.inspect import scan_placeholders
from engine.util import EngineError, ValidationError


def test_read_data_source_xlsx_and_csv(samples, tmp_path):
    d = read_data_source(samples / "员工名单.xlsx")
    assert d["name"] == "员工名单.xlsx"
    assert d["columns"][:5] == ["工号", "姓名", "部门", "职位", "月薪"]
    assert d["total_rows"] == 12
    assert d["rows"][0]["姓名"] == "林晓彤"
    assert d["rows"][0]["入职日期"] == "2023-03-06"
    assert len(d["preview"]) == 5

    c = read_data_source(samples / "客户回款_C.csv")
    assert c["columns"][0] == "记录编号"
    assert c["total_rows"] == 4
    assert c["rows"][0]["备注"] == "回款到账"

    # GBK 编码的 CSV 也能读取
    gbk = tmp_path / "gbk.csv"
    gbk.write_bytes("姓名,部门\n张三,研发部\n".encode("gbk"))
    g = read_data_source(gbk)
    assert g["rows"][0]["姓名"] == "张三"

    with pytest.raises(ValidationError):
        read_data_source(samples / "员工名单.xlsx", sheet="不存在的表")
    with pytest.raises(ValidationError):
        read_data_source(samples / "录用通知书模板.docx")


def test_auto_map_variants():
    cols = ["客户名称", "Dept Name", "入职日期"]
    m = auto_map(["客户 名称", "dept_name", "入职日期", "备注"], cols)
    assert m == {"客户 名称": "客户名称", "dept_name": "Dept Name", "入职日期": "入职日期"}


def test_render_filename_rules():
    cols = ["姓名", "日期", "金额/元"]
    row = {"姓名": "张三", "日期": "2026-01-05", "金额/元": "1200"}
    w = set()
    name = render_filename("合同_{{姓名}}_{{日期}}.docx", row, "模板", 0, cols, ".docx", w)
    assert name == "合同_张三_2026-01-05.docx"
    assert not w
    name2 = render_filename("{{序号}}_{{姓名}}", row, "模板", 4, cols, ".docx")
    assert name2 == "5_张三.docx"
    name3 = render_filename("{{未知}}_{{姓名}}", row, "模板", 0, cols, ".docx", w)
    assert name3 == "_张三.docx" and any("未知" in x for x in w)
    assert render_filename(None, row, "模板", 1, cols, ".docx") == "模板_2.docx"
    assert render_filename("a/b:{{姓名}}", row, "模板", 0, cols, ".docx") == "a_b_张三.docx"
    assert render_filename("{{未知}}", row, "模板", 2, cols, ".docx") == "模板_3.docx"


def test_batch_fill_docx_sample(samples, tmp_path):
    out = tmp_path / "out"
    res = batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", out,
                     filename_pattern="录用通知书_{{姓名}}_{{工号}}.docx", limit=3)
    assert res["generated"] == 3
    assert res["filler"] == "docxtpl"
    assert res["unmapped_placeholders"] == []
    assert res["files"] == ["录用通知书_林晓彤_E001.docx", "录用通知书_陈志远_E002.docx", "录用通知书_王思雨_E003.docx"]
    assert Path_ok(res["zip"], out)
    with zipfile.ZipFile(res["zip"]) as zf:
        assert len(zf.namelist()) == 3
    doc = Document(str(out / res["files"][0]))
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "林晓彤" in text and "2023-03-06" in text
    assert "{{" not in text
    table_text = "\n".join(c.text for r in doc.tables[0].rows for c in r.cells)
    assert "产品经理" in table_text and "产品部" in table_text and "18500" in table_text and "2023-03-06" in table_text
    assert "E001" in doc.sections[0].footer.paragraphs[0].text
    assert scan_placeholders(out / res["files"][0]) == []


def Path_ok(zip_path, out_dir):
    from pathlib import Path

    assert Path(zip_path).exists() and Path(zip_path).parent == out_dir
    return True


def test_batch_fill_pptx_sample(samples, tmp_path):
    out = tmp_path / "ppt"
    res = batch_fill(samples / "季度汇报模板.pptx", samples / "季度数据.xlsx", out,
                     filename_pattern="{{公司}}_{{季度}}.pptx")
    assert res["generated"] == 2
    assert res["filler"] == "pptx"
    assert "星辰科技有限公司_2026 年第四季度.pptx" in res["files"]
    prs = Presentation(str(out / res["files"][0]))
    assert len(prs.slides) == 4
    all_text = []
    table_cells = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                all_text.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    for c in row.cells:
                        table_cells.append(c.text)
    joined = "\n".join(all_text)
    assert "星辰科技有限公司" in joined
    assert "林晓彤" in joined
    assert "{{" not in joined
    assert table_cells[:3] == ["区域", "目标（万元）", "完成（万元）"]
    assert "华东" in table_cells and "560" in table_cells
    assert scan_placeholders(out / res["files"][0]) == []


def test_batch_fill_xlsx_preserves_formula_and_numbers(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "报价单"
    ws["A1"] = "客户名称"
    ws["B1"] = "数量"
    ws["C1"] = "单价"
    ws["D1"] = "小计"
    ws["A2"] = "{{客户}}"
    ws["B2"] = "{{数量}}"
    ws["C2"] = "{{单价}}"
    ws["D2"] = "=B2*C2"
    ws["A3"] = "说明：{{客户}} 的报价"
    tpl = tmp_path / "tpl.xlsx"
    wb.save(tpl)
    data = tmp_path / "data.csv"
    data.write_text("客户,数量,单价\n甲公司,3,1200.5\n乙公司,10,99\n", encoding="utf-8")
    res = batch_fill(tpl, data, tmp_path / "out", filename_pattern="{{客户}}.xlsx")
    assert res["generated"] == 2 and res["filler"] == "xlsx"
    out = load_workbook(str(tmp_path / "out" / "甲公司.xlsx"))
    ws2 = out["报价单"]
    assert ws2["A2"].value == "甲公司"
    assert ws2["B2"].value == 3 and isinstance(ws2["B2"].value, int)
    assert ws2["C2"].value == 1200.5
    assert ws2["D2"].value == "=B2*C2"  # 公式保留
    assert ws2["A3"].value == "说明：甲公司 的报价"


def test_fill_docx_fallback_with_invalid_jinja_and_special_chars(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("尊敬的 ")
    r = p.add_run("{{姓")
    r.bold = True
    p.add_run("名}}")
    p.add_run("，{{2026年}} 计划，公司 {{公司}}。")
    tpl = tmp_path / "tpl.docx"
    doc.save(tpl)
    out = tmp_path / "out.docx"
    filler = fill_docx(tpl, out, {"姓名": "张三 & 李四 <测试>", "2026年": "2026 年度", "公司": "A&B 科技"})
    assert filler == "fallback"
    d = Document(str(out))
    assert d.paragraphs[0].text == "尊敬的 张三 & 李四 <测试>，2026 年度 计划，公司 A&B 科技。"
    runs = d.paragraphs[0].runs
    assert any(r.bold and "张三" in r.text for r in runs)  # 保留原加粗 run
    assert scan_placeholders(out) == []


def test_fill_docx_docxtpl_split_runs_and_escaping(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("客户：{{姓")
    p.add_run("名}}，金额 {{金额}}")
    tpl = tmp_path / "tpl.docx"
    doc.save(tpl)
    out = tmp_path / "out.docx"
    filler = fill_docx(tpl, out, {"姓名": "王&五 <x>", "金额": "1,200"})
    assert filler == "docxtpl"
    assert Document(str(out)).paragraphs[0].text == "客户：王&五 <x>，金额 1,200"


def test_fill_pptx_notes_and_table(tmp_path):
    from pptx.util import Inches

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.text = "你好 {{姓名}}"
    s.shapes.add_table(1, 1, Inches(1), Inches(2), Inches(3), Inches(1)).table.cell(0, 0).text = "{{部门}}"
    s.notes_slide.notes_text_frame.text = "备注 {{备注}}"
    tpl = tmp_path / "t.pptx"
    prs.save(tpl)
    out = tmp_path / "o.pptx"
    fill_pptx(tpl, out, {"姓名": "李四", "部门": "研发部", "备注": "完成"})
    prs2 = Presentation(str(out))
    text = "\n".join(sh.text_frame.text for sh in prs2.slides[0].shapes if sh.has_text_frame)
    assert "你好 李四" in text
    for sh in prs2.slides[0].shapes:
        if sh.has_table:
            assert sh.table.cell(0, 0).text == "研发部"
    assert prs2.slides[0].notes_slide.notes_text_frame.text == "备注 完成"


def test_batch_fill_manual_mapping_and_strict(samples, tmp_path):
    res = batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "o1",
                     mapping={"姓名": "部门"}, limit=1, strict=True)
    doc = Document(str(tmp_path / "o1" / res["files"][0]))
    assert "产品部" in "\n".join(p.text for p in doc.paragraphs)

    # 取消映射 → 占位符保留并告警
    res2 = batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "o2",
                      mapping={"姓名": ""}, limit=1)
    assert "姓名" in res2["unmapped_placeholders"]
    assert any("姓名" in w for w in res2["warnings"])
    doc2 = Document(str(tmp_path / "o2" / res2["files"][0]))
    assert "{{姓名}}" in "\n".join(p.text for p in doc2.paragraphs)

    # strict 模式下未映射直接报错
    with pytest.raises(ValidationError) as ei:
        batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "o3",
                   mapping={"姓名": ""}, strict=True)
    assert ei.value.code == "unmapped_placeholders"


def test_batch_fill_errors(samples, tmp_path):
    with pytest.raises(ValidationError) as ei:
        batch_fill(samples / "员工手册_2025版.docx", samples / "员工名单.xlsx", tmp_path / "x")
    assert ei.value.code == "no_placeholders"

    with pytest.raises(ValidationError) as ei2:
        batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "x",
                   mapping={"姓名": "不存在的列"})
    assert ei2.value.code == "invalid_mapping"

    empty = tmp_path / "empty.xlsx"
    wb = Workbook()
    wb.active.append(["姓名", "部门"])
    wb.save(empty)
    with pytest.raises(ValidationError) as ei3:
        batch_fill(samples / "录用通知书模板.docx", empty, tmp_path / "x")
    assert ei3.value.code == "empty_data"

    with pytest.raises(ValidationError):
        batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "x", limit=0)
    with pytest.raises(ValidationError):
        batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", tmp_path / "x", max_rows=5)
    with pytest.raises(ValidationError):
        batch_fill(samples / "员工名单.xlsx", samples / "员工名单.xlsx", tmp_path / "x")


def test_duplicate_filenames_deduplicated(samples, tmp_path):
    out = tmp_path / "dup"
    res = batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", out,
                     filename_pattern="固定名称.docx", limit=3, mapping={"姓名": ""}, strict=False)
    assert res["files"] == ["固定名称.docx", "固定名称_2.docx", "固定名称_3.docx"]


def test_batch_fill_atomic_rollback(samples, tmp_path, monkeypatch):
    out = tmp_path / "rollback"
    real_fill = bf.FILLERS[".docx"]
    calls = {"n": 0}

    def flaky(template, dest, context):
        calls["n"] += 1
        if calls["n"] == 3:
            raise RuntimeError("第 3 份生成失败（模拟）")
        return real_fill(template, dest, context)

    monkeypatch.setitem(bf.FILLERS, ".docx", flaky)
    with pytest.raises(RuntimeError):
        batch_fill(samples / "录用通知书模板.docx", samples / "员工名单.xlsx", out, limit=5)
    # 暂存目录已清理，输出目录里既没有半成品也没有 ZIP
    files = [p for p in out.rglob("*") if p.is_file()]
    assert files == []
    assert [p for p in out.iterdir() if p.name.startswith("oap_stage_")] == []
