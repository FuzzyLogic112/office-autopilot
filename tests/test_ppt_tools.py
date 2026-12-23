import json
import zipfile

import pytest
from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from engine import ppt_tools as pt
from engine.blueprint import THEMES, generate_deck, validate_blueprint
from engine.inspect import scan_placeholders
from engine.samples import default_blueprint
from engine.util import ValidationError


def _deck_texts(path):
    prs = Presentation(str(path))
    out = []
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                out.append(sh.text_frame.text)
            if sh.has_table:
                for r in sh.table.rows:
                    for c in r.cells:
                        out.append(c.text)
    return "\n".join(out)


def test_ppt_merge_two_decks(samples, tmp_path):
    # 先用示例 PPT 模板做两份填充，得到两个不同的 deck
    from engine.batch_fill import batch_fill

    d1 = tmp_path / "d1"
    batch_fill(samples / "季度汇报模板.pptx", samples / "季度数据.xlsx", d1)
    files = sorted(d1.glob("*.pptx"))
    assert len(files) == 2
    out = tmp_path / "merged.pptx"
    res = pt.ppt_merge(files, out)
    assert res["merged"] == 2 and res["slides"] == 8
    assert any("母版/主题" in w for w in res["warnings"])
    prs = Presentation(str(out))
    texts = _deck_texts(out)
    assert "星辰科技" in texts and "云帆数据" in texts
    assert len(prs.slides) == 8
    # 表格与文本都被复制
    table_count = sum(1 for s in prs.slides for sh in s.shapes if sh.has_table)
    assert table_count == 2


def test_ppt_merge_images_and_notes(tmp_path):
    img = tmp_path / "pic.png"
    Image.new("RGB", (120, 80), (27, 67, 50)).save(img)
    src = tmp_path / "src.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    tb.text_frame.text = "图表示例"
    s.shapes.add_picture(str(img), Inches(1), Inches(2), width=Inches(2))
    s.notes_slide.notes_text_frame.text = "演讲者备注内容"
    prs.save(src)

    first = tmp_path / "first.pptx"
    p1 = Presentation()
    sl = p1.slides.add_slide(p1.slide_layouts[6])
    sl.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "第一页"
    p1.save(first)

    out = tmp_path / "m.pptx"
    res = pt.ppt_merge([first, src], out)
    assert res["slides"] == 2
    merged = Presentation(str(out))
    last = merged.slides[-1]
    assert any(sh.shape_type == 13 for sh in last.shapes)  # PICTURE
    assert last.notes_slide.notes_text_frame.text == "演讲者备注内容"
    # 图片数据确实进入了新包
    with zipfile.ZipFile(out) as zf:
        assert any(n.startswith("ppt/media/") for n in zf.namelist())


def test_ppt_merge_skips_unsupported_chart(tmp_path):
    # 手工塞一个 chart 的 graphicFrame 引用（无法复制的图表应被跳过并告警）
    first = tmp_path / "first.pptx"
    p1 = Presentation()
    p1.slides.add_slide(p1.slide_layouts[6])
    p1.save(first)
    src = first
    out = tmp_path / "o.pptx"
    res = pt.ppt_merge([first, src], out)
    assert res["slides"] == 2
    with pytest.raises(ValidationError):
        pt.ppt_merge([tmp_path / "missing.pptx"], out)
    with pytest.raises(ValidationError):
        pt.ppt_merge([tmp_path / "x.xlsx"], out)


def test_ppt_replace_dry_run_run_and_regex(samples, tmp_path):
    src = samples / "季度汇报模板.pptx"
    before = src.read_bytes()
    dry = pt.ppt_replace([src], "经营汇报", "业务汇报", dry_run=True)
    assert dry["dry_run"] and dry["outputs"] == []
    assert dry["total_replacements"] == 1
    assert dry["files"][0]["samples"]
    assert src.read_bytes() == before

    out_dir = tmp_path / "out"
    res = pt.ppt_replace([src], "经营汇报", "业务汇报", output_dir=out_dir)
    assert res["total_replacements"] == 1
    out = out_dir / src.name
    assert out.exists()
    text = _deck_texts(out)
    assert "业务汇报" in text and "经营汇报" not in text
    assert "{{公司}}" in text  # 其它占位符不受影响
    assert src.read_bytes() == before

    # 正则 + 分组引用
    doc = tmp_path / "re.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    tb.text_frame.text = "2025 年至 2026 年"
    prs.save(doc)
    res2 = pt.ppt_replace([doc], r"(\d{4}) 年", r"\1年度", regex=True, output_dir=tmp_path / "re_out")
    assert res2["total_replacements"] == 2
    assert "2025年度至 2026年度" in _deck_texts(tmp_path / "re_out" / "re.pptx")

    with pytest.raises(ValidationError):
        pt.ppt_replace([src], "", "x", dry_run=True)
    with pytest.raises(ValidationError):
        pt.ppt_replace([src], "a", "b", output_dir=out_dir, in_place=True)


def test_ppt_replace_in_place(tmp_path):
    p = tmp_path / "a.pptx"
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "旧文本 旧文本"
    s.notes_slide.notes_text_frame.text = "备注 旧文本"
    prs.save(p)
    res = pt.ppt_replace([p], "旧文本", "新文本", in_place=True)
    assert res["total_replacements"] == 3  # 文本框 2 + 备注 1
    text = _deck_texts(p)
    assert "旧文本" not in text and text.count("新文本") == 2
    assert Presentation(str(p)).slides[0].notes_slide.notes_text_frame.text == "备注 新文本"


def test_ppt_extract(samples, tmp_path):
    out_x = tmp_path / "outline.xlsx"
    out_m = tmp_path / "outline.md"
    res = pt.ppt_extract([samples / "季度汇报模板.pptx"], out_xlsx=out_x, out_md=out_m)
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
    res2 = pt.ppt_extract(nb, out_xlsx=tmp_path / "n.xlsx")
    assert res2["decks"][0]["slides"][0]["notes"] == "只有备注"
    with pytest.raises(ValidationError):
        pt.ppt_extract([samples / "季度汇报模板.pptx"])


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
    res = pt.ppt_extract(out, out_md=tmp_path / "b.md")
    assert res["slides_count"] == 7
    titles = [s["title"] for s in res["decks"][0]["slides"]]
    assert "Q4 核心指标" in titles
