"""确定性 JSON 蓝图 → PPTX 生成器（受 OfficeCLI 蓝图重放思路启发，零 AI）。

蓝图结构示例::

    {
      "title": "2026 年度业务复盘",
      "subtitle": "季度经营分析会",
      "theme": "slate",                 // slate | warm | mono
      "footer": "战略与运营部",
      "slides": [
        {"type": "cover",   "title": "...", "subtitle": "...", "meta": "2026-12"},
        {"type": "kpi",     "title": "...", "items": [{"label": "营收", "value": "¥1,280万", "delta": "+18%", "note": "同比"}]},
        {"type": "bullets", "title": "...", "bullets": ["...", {"text": "...", "level": 1}]},
        {"type": "table",   "title": "...", "columns": ["地区", "Q3", "Q4"], "rows": [["华东", 420, 510]], "note": "单位：万元"},
        {"type": "section", "title": "下一步计划", "subtitle": "..."},
        {"type": "closing", "title": "谢谢", "subtitle": "..."}
      ]
    }
"""
from __future__ import annotations

import json
import math
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt
from lxml import etree

from .util import ValidationError, read_json, safe_filename

FONT = "Microsoft YaHei"
SLIDE_W = 13.333
SLIDE_H = 7.5
MARGIN_X = 0.7
CONTENT_W = SLIDE_W - 2 * MARGIN_X

THEMES: Dict[str, Dict[str, str]] = {
    "slate": {
        "label": "石板绿（默认）",
        "bg": "F7F6F2", "surface": "FFFFFF", "text": "1F2421", "muted": "6B6A63",
        "accent": "1B4332", "accent2": "2D6A4F", "soft": "E7EFEA", "line": "E1DDD3",
        "alt": "F1F4F1", "cover_bg": "1B4332", "cover_text": "F7F6F2",
        "cover_muted": "C3D3CA", "cover_accent": "D9A441", "danger": "A3322A", "success": "2D6A4F",
    },
    "warm": {
        "label": "暖陶色",
        "bg": "FBF7F0", "surface": "FFFFFF", "text": "2B2118", "muted": "7A6A58",
        "accent": "9A4A1C", "accent2": "B4690E", "soft": "F5EADB", "line": "E6DAC8",
        "alt": "F8F1E6", "cover_bg": "4A2A16", "cover_text": "FBF7F0",
        "cover_muted": "E2CDB7", "cover_accent": "E3B374", "danger": "A3322A", "success": "3D6B3A",
    },
    "mono": {
        "label": "黑白灰",
        "bg": "FFFFFF", "surface": "FFFFFF", "text": "161616", "muted": "6B6B6B",
        "accent": "161616", "accent2": "3A3A3A", "soft": "ECECE9", "line": "DADAD5",
        "alt": "F5F5F3", "cover_bg": "161616", "cover_text": "FFFFFF",
        "cover_muted": "BDBDBD", "cover_accent": "FFFFFF", "danger": "9B2C24", "success": "2D6A4F",
    },
}

ALLOWED_TYPES = ("cover", "section", "kpi", "bullets", "table", "closing")


# ---------------------------------------------------------------------------
# 基础绘图辅助
# ---------------------------------------------------------------------------
def _rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color.lstrip("#").upper())


def _wide(ch: str) -> bool:
    return unicodedata.east_asian_width(ch) in ("W", "F")


def _text_units(text: str) -> float:
    return sum(1.0 if _wide(ch) else 0.56 for ch in str(text))


def _fit_size(text: str, base: float, width_in: float, min_size: float = 10) -> float:
    units = max(1.0, _text_units(text))
    avail = max(10.0, width_in * 72.0)
    return max(min_size, min(base, avail / units))


def _style_run(run, size: float, bold: bool, color: str, italic: bool = False, font: str = FONT) -> None:
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = _rgb(color)
    run.font.name = font
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font)


def _textbox(slide, x: float, y: float, w: float, h: float, text: str = "",
             size: float = 14, color: str = "1F2421", bold: bool = False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic: bool = False,
             line_spacing: Optional[float] = None, font: str = FONT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    lines = str(text).split("\n")
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if line_spacing is not None:
            p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        _style_run(r, size, bold, color, italic, font)
    return tb


def _shape(slide, x: float, y: float, w: float, h: float, fill: Optional[str] = None,
           line: Optional[str] = None, line_w: float = 0.75,
           kind=MSO_SHAPE.RECTANGLE, radius: Optional[float] = None):
    shp = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill)
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = _rgb(line)
        shp.line.width = Pt(line_w)
    try:
        shp.shadow.inherit = False
    except Exception:
        pass
    if radius is not None and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            shp.adjustments[0] = radius
        except Exception:
            pass
    if shp.has_text_frame:
        shp.text_frame.text = ""
    return shp


def _set_bg(slide, color: str) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(color)


def _cell_fill(cell, color: str) -> None:
    cell.fill.solid()
    cell.fill.fore_color.rgb = _rgb(color)


def _cell_border(cell, bottom: Optional[str] = None, top: Optional[str] = None,
                 color_w: float = 0.75) -> None:
    """给表格单元设置下/上边框（写入 a:lnB / a:lnT）。"""
    tcPr = cell._tc.get_or_add_tcPr()
    fill_tags = {qn(t) for t in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
                                 "a:pattFill", "a:grpFill")}
    for tag, color in (("a:lnT", top), ("a:lnB", bottom)):
        if color is None:
            continue
        for el in tcPr.findall(qn(tag)):
            tcPr.remove(el)
        ln = etree.Element(qn(tag))
        ln.set("w", str(int(Pt(color_w))))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid = etree.SubElement(ln, qn("a:solidFill"))
        clr = etree.SubElement(solid, qn("a:srgbClr"))
        clr.set("val", color.upper())
        dash = etree.SubElement(ln, qn("a:prstDash"))
        dash.set("val", "solid")
        # 边框元素必须排在填充元素之前
        idx = 0
        for i, child in enumerate(list(tcPr)):
            if child.tag in fill_tags:
                idx = i
                break
            idx = i + 1
        tcPr.insert(idx, ln)


# ---------------------------------------------------------------------------
# 蓝图校验
# ---------------------------------------------------------------------------
def _as_bullet(item: Any) -> Tuple[str, int]:
    if isinstance(item, dict):
        text = str(item.get("text") or item.get("title") or "").strip()
        try:
            level = int(item.get("level") or 0)
        except Exception:
            level = 0
        return text, max(0, min(2, level))
    return str(item or "").strip(), 0


def validate_blueprint(bp: Any) -> Tuple[Dict[str, Any], List[str]]:
    if not isinstance(bp, dict):
        raise ValidationError("蓝图必须是一个 JSON 对象（包含 title 与 slides）", code="invalid_blueprint")
    title = str(bp.get("title") or "").strip()
    if not title:
        raise ValidationError("蓝图缺少必填字段 title", code="invalid_blueprint")
    slides = bp.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValidationError("蓝图缺少 slides 数组（至少 1 页）", code="invalid_blueprint")
    if len(slides) > 60:
        raise ValidationError("蓝图页数过多（上限 60 页）", code="invalid_blueprint")
    theme = str(bp.get("theme") or "").strip().lower()
    if theme and theme not in THEMES:
        raise ValidationError(f"不支持的主题：{theme}（可选：{', '.join(THEMES)}）", code="invalid_blueprint")

    warnings: List[str] = []
    norm_slides: List[Dict[str, Any]] = []
    for i, s in enumerate(slides, 1):
        if not isinstance(s, dict):
            raise ValidationError(f"第 {i} 页必须是一个对象", code="invalid_blueprint")
        t = str(s.get("type") or "").strip().lower()
        if t not in ALLOWED_TYPES:
            raise ValidationError(
                f"第 {i} 页：不支持的版式类型「{t or '空'}」（支持 {', '.join(ALLOWED_TYPES)}）",
                code="invalid_blueprint",
            )
        s2 = dict(s)
        s2["type"] = t
        if t == "kpi":
            items = s.get("items")
            if not isinstance(items, list) or not items:
                raise ValidationError(f"第 {i} 页（kpi）：items 必须是非空数组", code="invalid_blueprint")
            clean_items = []
            for it in items:
                if not isinstance(it, dict):
                    raise ValidationError(f"第 {i} 页（kpi）：items 的每一项必须是对象", code="invalid_blueprint")
                if not str(it.get("value", "")).strip():
                    raise ValidationError(f"第 {i} 页（kpi）：每个指标都需要 value", code="invalid_blueprint")
                clean_items.append(it)
            if len(clean_items) > 8:
                warnings.append(f"第 {i} 页 KPI 卡片超过 8 个，只显示前 8 个")
                clean_items = clean_items[:8]
            s2["items"] = clean_items
        elif t == "bullets":
            bullets = s.get("bullets")
            if not isinstance(bullets, list) or not bullets:
                raise ValidationError(f"第 {i} 页（bullets）：bullets 必须是非空数组", code="invalid_blueprint")
            clean_b = []
            for b in bullets:
                text, level = _as_bullet(b)
                if text:
                    clean_b.append({"text": text, "level": level})
            if not clean_b:
                raise ValidationError(f"第 {i} 页（bullets）：没有有效的要点文本", code="invalid_blueprint")
            if len(clean_b) > 12:
                warnings.append(f"第 {i} 页要点超过 12 条，只显示前 12 条")
                clean_b = clean_b[:12]
            s2["bullets"] = clean_b
        elif t == "table":
            cols = s.get("columns")
            rows = s.get("rows")
            if not isinstance(cols, list) or not cols:
                raise ValidationError(f"第 {i} 页（table）：columns 必须是非空数组", code="invalid_blueprint")
            if not isinstance(rows, list) or not rows:
                raise ValidationError(f"第 {i} 页（table）：rows 必须是非空数组", code="invalid_blueprint")
            if len(cols) > 10:
                raise ValidationError(f"第 {i} 页（table）：列数过多（上限 10 列）", code="invalid_blueprint")
            if len(rows) > 30:
                raise ValidationError(f"第 {i} 页（table）：行数过多（上限 30 行）", code="invalid_blueprint")
            cols = [str(c) for c in cols]
            clean_rows: List[List[str]] = []
            for r in rows:
                if not isinstance(r, list):
                    raise ValidationError(f"第 {i} 页（table）：每一行必须是数组", code="invalid_blueprint")
                vals = [str(v) for v in r]
                if len(vals) != len(cols):
                    warnings.append(f"第 {i} 页表格：有一行列数（{len(vals)}）与表头（{len(cols)}）不一致，已自动补齐/截断")
                    vals = (vals + [""] * len(cols))[: len(cols)]
                clean_rows.append(vals)
            s2["columns"] = cols
            s2["rows"] = clean_rows
        else:
            if not str(s.get("title") or (bp.get("title") if t == "cover" else "") or "").strip():
                raise ValidationError(f"第 {i} 页（{t}）：缺少 title", code="invalid_blueprint")
        norm_slides.append(s2)

    norm = dict(bp)
    norm["title"] = title
    norm["theme"] = theme or "slate"
    norm["slides"] = norm_slides
    norm["footer"] = str(bp.get("footer") or "").strip()
    return norm, warnings


# ---------------------------------------------------------------------------
# 各版式渲染
# ---------------------------------------------------------------------------
def _header(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
            page_no: int, total: int) -> None:
    _shape(slide, MARGIN_X, 0.55, 0.42, 0.07, fill=theme["accent"])
    _textbox(slide, MARGIN_X + 0.55, 0.45, 7.5, 0.28, deck["title"], size=10.5,
             color=theme["muted"], bold=False)
    title = str(s.get("title") or "").strip()
    if title:
        size = _fit_size(title, 27, CONTENT_W - 0.2, min_size=18)
        _textbox(slide, MARGIN_X, 0.84, CONTENT_W, 0.62, title, size=size,
                 color=theme["text"], bold=True)
    subtitle = str(s.get("subtitle") or "").strip()
    if subtitle:
        _textbox(slide, MARGIN_X, 1.48, CONTENT_W, 0.34, subtitle, size=12.5, color=theme["muted"])
        line_y = 1.9
    else:
        line_y = 1.68
    _shape(slide, MARGIN_X, line_y, CONTENT_W, 0.012, fill=theme["line"])
    # footer
    if deck.get("footer"):
        _textbox(slide, MARGIN_X, 7.02, 8.5, 0.26, deck["footer"], size=9, color=theme["muted"])
    _textbox(slide, SLIDE_W - MARGIN_X - 1.6, 7.02, 1.6, 0.26, f"{page_no:02d} / {total:02d}",
             size=9, color=theme["muted"], align=PP_ALIGN.RIGHT)


def _render_cover(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                  page_no: int, total: int) -> None:
    _shape(slide, 0, 0, 0.2, SLIDE_H, fill=theme["accent2"])
    # 右上角装饰方格
    for i in range(3):
        for j in range(4):
            _shape(slide, 10.95 + i * 0.46, 0.95 + j * 0.46, 0.28, 0.28,
                   fill=None, line=theme["cover_muted"], line_w=0.75)
    title = str(s.get("title") or deck["title"])
    size = _fit_size(title, 44, 10.2, min_size=28)
    _textbox(slide, 0.92, 2.25, 10.2, 1.6, title, size=size, color=theme["cover_text"], bold=True)
    _shape(slide, 0.95, 4.05, 1.15, 0.065, fill=theme["cover_accent"])
    subtitle = str(s.get("subtitle") or deck.get("subtitle") or "").strip()
    if subtitle:
        _textbox(slide, 0.95, 4.32, 10.2, 0.6, subtitle, size=19, color=theme["cover_muted"])
    meta = str(s.get("meta") or "").strip()
    if meta:
        _textbox(slide, 0.95, 6.55, 10.0, 0.4, meta, size=12, color=theme["cover_muted"])
    _textbox(slide, SLIDE_W - MARGIN_X - 1.6, 7.02, 1.6, 0.26, f"{page_no:02d} / {total:02d}",
             size=9, color=theme["cover_muted"], align=PP_ALIGN.RIGHT)


def _render_section(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                    page_no: int, total: int, section_no: int) -> None:
    _shape(slide, 0, 0, 0.22, SLIDE_H, fill=theme["accent"])
    _textbox(slide, 0.92, 2.35, 6.0, 0.35, f"SECTION {section_no:02d}", size=12,
             color=theme["accent2"], bold=True)
    title = str(s.get("title") or "")
    _textbox(slide, 0.92, 2.8, 11.4, 0.95, title, size=_fit_size(title, 36, 11.2, 24),
             color=theme["text"], bold=True)
    _shape(slide, 0.95, 3.9, 1.15, 0.065, fill=theme["accent"])
    subtitle = str(s.get("subtitle") or "").strip()
    if subtitle:
        _textbox(slide, 0.95, 4.2, 11.0, 0.6, subtitle, size=16, color=theme["muted"])
    _textbox(slide, SLIDE_W - MARGIN_X - 1.6, 7.02, 1.6, 0.26, f"{page_no:02d} / {total:02d}",
             size=9, color=theme["muted"], align=PP_ALIGN.RIGHT)


def _render_kpi(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                page_no: int, total: int, top: float) -> None:
    items = s["items"]
    n = len(items)
    cols = n if n <= 4 else 4
    rows = math.ceil(n / cols)
    gap = 0.25
    card_w = (CONTENT_W - gap * (cols - 1)) / cols
    avail_h = 6.72 - top
    card_h = min(2.7, (avail_h - gap * (rows - 1)) / rows)
    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x = MARGIN_X + c * (card_w + gap)
        y = top + r * (card_h + gap)
        _shape(slide, x, y, card_w, card_h, fill=theme["surface"], line=theme["line"],
               line_w=1.0, kind=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.055)
        _shape(slide, x + 0.26, y + 0.3, 0.32, 0.055, fill=theme["accent"])
        label = str(it.get("label") or "").strip()
        if label:
            _textbox(slide, x + 0.26, y + 0.46, card_w - 0.52, 0.32, label, size=12, color=theme["muted"])
        value = str(it.get("value", ""))
        vsize = _fit_size(value, 31 if card_h > 2.2 else 26, card_w - 0.52, min_size=16)
        _textbox(slide, x + 0.26, y + 0.86, card_w - 0.52, 0.72, value, size=vsize,
                 color=theme["accent"], bold=True)
        delta = str(it.get("delta") or "").strip()
        note = str(it.get("note") or "").strip()
        if delta or note:
            tb = slide.shapes.add_textbox(Inches(x + 0.26), Inches(y + card_h - 0.52),
                                          Inches(card_w - 0.52), Inches(0.32))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            if delta:
                bad = delta.startswith(("-", "↓", "▼")) or delta.startswith("−")
                run = p.add_run()
                run.text = delta
                _style_run(run, 11, True, theme["danger"] if bad else theme["success"])
                if note:
                    run2 = p.add_run()
                    run2.text = "  " + note
                    _style_run(run2, 9.5, False, theme["muted"])
            elif note:
                run = p.add_run()
                run.text = note
                _style_run(run, 9.5, False, theme["muted"])


def _render_bullets(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                    page_no: int, total: int, top: float) -> None:
    bullets = s["bullets"]
    n = len(bullets)
    avail_h = 6.72 - top
    base = 18 if n <= 4 else 16 if n <= 6 else 14 if n <= 8 else 12
    size = base
    while size >= 11:
        total_h = 0.0
        for b in bullets:
            indent = 0.5 * b["level"]
            width_in = CONTENT_W - 0.35 - indent
            units = _text_units(b["text"])
            cap = max(1.0, (width_in * 72.0) / (size * 1.0))
            lines = max(1, math.ceil(units / cap))
            total_h += lines * (size * 1.42 / 72.0) + 0.1
        if total_h <= avail_h or size == 11:
            break
        size -= 1
    y = top + 0.05
    for b in bullets:
        level = b["level"]
        fsize = size if level == 0 else max(10, size - 2)
        indent = 0.5 * level
        x = MARGIN_X + 0.1 + indent
        width_in = CONTENT_W - 0.35 - indent
        units = _text_units(b["text"])
        cap = max(1.0, (width_in * 72.0) / fsize)
        lines = max(1, math.ceil(units / cap))
        line_h = fsize * 1.42 / 72.0
        box_h = lines * line_h + 0.04
        if level == 0:
            _shape(slide, x, y + 0.14, 0.095, 0.095, fill=theme["accent"])
        else:
            _shape(slide, x + 0.04, y + 0.17, 0.065, 0.065, fill=None, line=theme["accent2"], line_w=1.0)
        _textbox(slide, x + 0.28, y, width_in - 0.28, box_h + 0.08, b["text"], size=fsize,
                 color=theme["text"] if level == 0 else theme["muted"],
                 bold=False, line_spacing=1.12)
        y += box_h + 0.1


def _render_table(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                  page_no: int, total: int, top: float) -> None:
    cols: List[str] = s["columns"]
    rows: List[List[str]] = s["rows"]
    ncols = len(cols)
    nrows = len(rows) + 1
    avail_h = 6.55 - top
    row_h = min(0.54, max(0.3, avail_h / nrows))
    fsize = 12 if nrows <= 6 else 11 if nrows <= 8 else 10 if nrows <= 11 else 9 if nrows <= 16 else 8

    # 列宽：按内容显示宽度比例分配
    weights = []
    for c in range(ncols):
        w = max(_text_units(cols[c]) + 1.0, 4.0)
        for r in rows:
            w = max(w, _text_units(r[c]) + 1.0)
        weights.append(w)
    total_w = sum(weights)
    min_w = 0.75
    widths = [max(min_w, CONTENT_W * w / total_w) for w in weights]
    scale = CONTENT_W / sum(widths)
    widths = [w * scale for w in widths]

    shape = slide.shapes.add_table(nrows, ncols, Inches(MARGIN_X), Inches(top),
                                   Inches(CONTENT_W), Inches(row_h * nrows))
    table = shape.table
    # 去掉默认蓝色表格样式，改用指定的无样式网格
    tblPr = shape._element.graphic.graphicData.tbl.tblPr
    for el in tblPr.findall(qn("a:tableStyleId")):
        tblPr.remove(el)
    style_el = etree.SubElement(tblPr, qn("a:tableStyleId"))
    style_el.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
    table.first_row = True
    table.horz_banding = False

    for i, w in enumerate(widths):
        table.columns[i].width = Emu(int(Inches(w)))
    for r_i in range(nrows):
        table.rows[r_i].height = Emu(int(Inches(row_h)))

    def _fill_cell(cell, text: str, row_i: int, col_i: int) -> None:
        cell.margin_left = Inches(0.1)
        cell.margin_right = Inches(0.1)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if col_i == 0 else PP_ALIGN.CENTER
        run = p.add_run()
        run.text = text
        if row_i == 0:
            _style_run(run, fsize, True, theme["cover_text"])
            _cell_fill(cell, theme["accent"])
            _cell_border(cell, bottom=theme["accent"], top=theme["accent"])
        else:
            _style_run(run, fsize, col_i == 0, theme["text"])
            _cell_fill(cell, theme["surface"] if row_i % 2 == 1 else theme["alt"])
            _cell_border(cell, bottom=theme["line"], top=theme["line"], color_w=0.5)

    for c_i, name in enumerate(cols):
        _fill_cell(table.cell(0, c_i), str(name), 0, c_i)
    for r_i, row in enumerate(rows, 1):
        for c_i, val in enumerate(row):
            text = str(val)
            if c_i > 0 and fsize <= 10 and _text_units(text) * fsize * 0.56 > widths[c_i] * 72:
                text = str(val)
            _fill_cell(table.cell(r_i, c_i), text, r_i, c_i)

    note = str(s.get("note") or "").strip()
    if note:
        ny = min(6.95, top + row_h * nrows + 0.16)
        _textbox(slide, MARGIN_X, ny, CONTENT_W, 0.3, note, size=9.5, color=theme["muted"])


def _render_closing(slide, deck: Dict[str, Any], s: Dict[str, Any], theme: Dict[str, str],
                    page_no: int, total: int) -> None:
    title = str(s.get("title") or "谢谢")
    _textbox(slide, 0.9, 2.55, SLIDE_W - 1.8, 1.05, title,
             size=_fit_size(title, 42, 10.5, 28), color=theme["cover_text"], bold=True,
             align=PP_ALIGN.CENTER)
    _shape(slide, SLIDE_W / 2 - 0.55, 3.86, 1.1, 0.065, fill=theme["cover_accent"])
    subtitle = str(s.get("subtitle") or "").strip()
    if subtitle:
        _textbox(slide, 1.2, 4.16, SLIDE_W - 2.4, 0.6, subtitle, size=16,
                 color=theme["cover_muted"], align=PP_ALIGN.CENTER)
    meta = str(s.get("meta") or deck.get("footer") or "").strip()
    if meta:
        _textbox(slide, 1.2, 6.5, SLIDE_W - 2.4, 0.4, meta, size=11,
                 color=theme["cover_muted"], align=PP_ALIGN.CENTER)
    _textbox(slide, SLIDE_W - MARGIN_X - 1.6, 7.02, 1.6, 0.26, f"{page_no:02d} / {total:02d}",
             size=9, color=theme["cover_muted"], align=PP_ALIGN.RIGHT)


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------
def _load_blueprint(bp: Any) -> Any:
    if isinstance(bp, dict):
        return bp
    if isinstance(bp, (str, Path)):
        s = str(bp).strip()
        p = Path(s)
        if p.suffix.lower() == ".json" and p.exists():
            return read_json(p)
        try:
            return json.loads(s)
        except Exception:
            raise ValidationError(f"无法读取蓝图：请传入 JSON 对象、JSON 文本或 .json 文件路径", code="invalid_blueprint")
    raise ValidationError("蓝图必须是 JSON 对象", code="invalid_blueprint")


def generate_deck(blueprint: Any, out_path: "str | Path", theme: Optional[str] = None) -> Dict[str, Any]:
    """把 JSON 蓝图渲染成 .pptx 演示文稿。返回生成信息与警告。"""
    raw = _load_blueprint(blueprint)
    bp, warnings = validate_blueprint(raw)
    if theme:
        t = str(theme).strip().lower()
        if t not in THEMES:
            raise ValidationError(f"不支持的主题：{theme}（可选：{', '.join(THEMES)}）", code="invalid_blueprint")
        bp["theme"] = t
    theme_key = bp["theme"]
    th = THEMES[theme_key]

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    total = len(bp["slides"])
    section_no = 0
    for page_no, s in enumerate(bp["slides"], 1):
        slide = prs.slides.add_slide(blank)
        t = s["type"]
        if t == "cover":
            _set_bg(slide, th["cover_bg"])
            _render_cover(slide, bp, s, th, page_no, total)
        elif t == "closing":
            _set_bg(slide, th["cover_bg"])
            _render_closing(slide, bp, s, th, page_no, total)
        elif t == "section":
            section_no += 1
            _set_bg(slide, th["bg"])
            _render_section(slide, bp, s, th, page_no, total, section_no)
        else:
            _set_bg(slide, th["bg"])
            has_sub = bool(str(s.get("subtitle") or "").strip())
            _header(slide, bp, s, th, page_no, total)
            top = 2.0 if has_sub else 1.82
            if t == "kpi":
                _render_kpi(slide, bp, s, th, page_no, total, top)
            elif t == "bullets":
                _render_bullets(slide, bp, s, th, page_no, total, top)
            elif t == "table":
                _render_table(slide, bp, s, th, page_no, total, top)
        notes = str(s.get("notes") or "").strip()
        if notes:
            slide.notes_slide.notes_text_frame.text = notes

    out = Path(out_path)
    if out.suffix.lower() != ".pptx":
        out = out.with_suffix(".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.oap_tmp.pptx")
    prs.save(str(tmp))
    import os
    os.replace(tmp, out)
    return {
        "out": str(out),
        "slides": total,
        "theme": theme_key,
        "theme_label": th["label"],
        "title": bp["title"],
        "warnings": warnings,
        "types": [s["type"] for s in bp["slides"]],
    }
