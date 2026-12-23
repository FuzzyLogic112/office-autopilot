"""Excel / CSV 直出带「真实可编辑图表」的 PPT（纯 openpyxl + python-pptx，零 AI）。

图表使用 python-pptx 原生 ``CategoryChartData`` + ``add_chart`` 写入，是 PowerPoint
里可以双击编辑数据、切换样式的原生图表，而不是静态图片。

5 页结构：
1. 封面（标题、副标题、数据来源、日期）
2. KPI 摘要（合计、平均、最高 / 最低项、类别数）
3. 原生可编辑图表页（柱状 / 条形 / 折线 / 饼图）
4. 带样式数据表页（前 N 行 + 合计行）
5. 结论页（由数字确定性推导的要点，零 AI）
"""
from __future__ import annotations

import datetime as _dt
import math
import os
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from . import table_source as ex
from .blueprint import (
    CONTENT_W,
    FONT,
    MARGIN_X,
    SLIDE_H,
    SLIDE_W,
    THEMES,
    _cell_border,
    _cell_fill,
    _rgb,
    _set_bg,
    _shape,
    _style_run,
    _textbox,
)
from .util import ValidationError, format_value, safe_filename, to_number

CHART_TYPES = {
    "column": {"label": "簇状柱状图", "xl": XL_CHART_TYPE.COLUMN_CLUSTERED},
    "bar": {"label": "条形图", "xl": XL_CHART_TYPE.BAR_CLUSTERED},
    "line": {"label": "折线图", "xl": XL_CHART_TYPE.LINE_MARKERS},
    "pie": {"label": "饼图", "xl": XL_CHART_TYPE.PIE},
}

AGG_LABELS = {"sum": "求和", "avg": "平均", "count": "计数"}

# 每个主题的图表调色板：主色在前，后续系列用高对比度辅色（避免相邻系列同为近似深绿难以分辨）
CHART_PALETTES: Dict[str, List[str]] = {
    "slate": ["1B4332", "D97706", "2563EB", "DC2626", "7C3AED", "0D9488"],
    "warm": ["9A3412", "1D4ED8", "D97706", "0F766E", "7C3AED", "BE123C"],
    "mono": ["161616", "D97706", "2563EB", "DC2626", "7C3AED", "0D9488"],
}

# 多个系列数值量级相差超过该倍数时，次系列改用右侧次坐标轴
_SECONDARY_SCALE_RATIO = 10.0

_NUM_HINT_RE = re.compile(r"(销售|收入|金额|订单|数量|利润|成本|价格|单价|营收|支出|费用|人数|总数|合计|总计|完成|目标|得分|分数|工时|月薪|工资|预算|客户|回款|余额)")


# ---------------------------------------------------------------------------
# 数据读取与列推断
# ---------------------------------------------------------------------------
def _numeric_ratio(rows: Sequence[Dict[str, Any]], col: str) -> Dict[str, int]:
    non_empty = 0
    numeric = 0
    for r in rows:
        v = r.get(col)
        if v is None or str(v).strip() == "":
            continue
        non_empty += 1
        if to_number(v) is not None:
            numeric += 1
    return {"non_empty": non_empty, "numeric": numeric}


def preview_chart_source(path: "str | Path", sheet: Optional[str] = None) -> Dict[str, Any]:
    """给前端 / CLI 的图表数据源预览：工作表、列、数值列与建议选择。"""
    p = Path(path)
    t = ex.read_table(p, sheet)
    columns = t["columns"]
    rows = t["rows"]
    if not columns:
        raise ValidationError("表格为空：找不到表头或数据行", code="empty_table")
    numeric_cols: List[str] = []
    col_info: List[Dict[str, Any]] = []
    for c in columns:
        st = _numeric_ratio(rows, c)
        is_num = st["non_empty"] > 0 and st["numeric"] >= max(1, int(math.ceil(st["non_empty"] * 0.8)))
        if is_num:
            numeric_cols.append(c)
        col_info.append({"name": c, "numeric": is_num, "numeric_count": st["numeric"],
                         "non_empty_count": st["non_empty"]})

    cat_pref = ["月份", "月度", "季度", "年份", "年度", "日期", "时间", "区域", "地区", "部门", "产品", "类别", "分类", "类型", "项目", "客户", "公司", "名称", "姓名"]
    non_num = [c for c in columns if c not in numeric_cols]
    category_column = None
    for key in cat_pref:
        hit = next((c for c in non_num if key in c), None)
        if hit:
            category_column = hit
            break
    if category_column is None:
        category_column = non_num[0] if non_num else columns[0]

    value_candidates = [c for c in numeric_cols if c != category_column]
    value_pref: List[str] = []
    for c in value_candidates:
        if _NUM_HINT_RE.search(c) and c not in value_pref:
            value_pref.append(c)
    for c in value_candidates:
        if c not in value_pref:
            value_pref.append(c)
    value_columns = value_pref[:2]

    stem = p.stem
    sample_rows = [
        {c: format_value(row.get(c)) for c in columns} for row in rows[:5]
    ]
    return {
        "file": p.name,
        "kind": p.suffix.lower().lstrip("."),
        "sheets": t["sheets"],
        "sheet": t["sheet"],
        "columns": columns,
        "column_info": col_info,
        "numeric_columns": numeric_cols,
        "total_rows": t["total_rows"],
        "sample_rows": sample_rows,
        "suggested": {
            "category_column": category_column,
            "value_columns": value_columns,
            "title": f"{stem} · 数据分析",
            "subtitle": f"数据来源：{p.name}（{t['total_rows']} 行）",
            "chart_type": "column",
            "aggregate": None if len(rows) <= 30 else "sum",
            "theme": "slate",
        },
        "chart_types": [{"value": k, "label": v["label"]} for k, v in CHART_TYPES.items()],
        "aggregates": [{"value": "", "label": "不聚合（逐行展示）"}] + [
            {"value": k, "label": v} for k, v in AGG_LABELS.items()
        ],
        "themes": {k: v["label"] for k, v in THEMES.items()},
    }


# ---------------------------------------------------------------------------
# 数值格式化
# ---------------------------------------------------------------------------
def _fmt_num(v: Optional[float]) -> str:
    if v is None:
        return "—"
    if abs(v - round(v)) < 1e-9:
        return f"{int(round(v)):,}"
    s = f"{v:,.2f}"
    return s.rstrip("0").rstrip(".")


def _num_format(values: Sequence[float]) -> str:
    if all(abs(v - round(v)) < 1e-9 for v in values):
        return "#,##0"
    return "#,##0.##"


def _agg_values(nums: List[float], agg: str, row_count: int) -> float:
    if agg == "sum":
        return float(sum(nums))
    if agg == "avg":
        return float(sum(nums) / len(nums)) if nums else 0.0
    if agg == "count":
        return float(len(nums))
    return 0.0


def _prepare_data(t: Dict[str, Any], category_column: str, value_columns: List[str],
                  aggregate: Optional[str], max_categories: int = 30):
    rows = t["rows"]
    warnings: List[str] = []
    cats: List[str] = []
    series: List[Dict[str, Any]] = []
    if aggregate:
        groups: Dict[str, List[Dict[str, Any]]] = {}
        order: List[str] = []
        for r in rows:
            key = format_value(r.get(category_column)).strip() or "（空）"
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(r)
        for key in order:
            grp = groups[key]
            cats.append(key)
            if not series:
                series = [{"name": vc, "values": []} for vc in value_columns]
            for s, vc in zip(series, value_columns):
                nums = [to_number(r.get(vc)) for r in grp]
                nums = [n for n in nums if n is not None]
                if aggregate == "count":
                    vals = [1.0 for r in grp if r.get(vc) is not None and str(r.get(vc)).strip() != ""]
                    s["values"].append(float(len(vals)))
                else:
                    s["values"].append(round(_agg_values(nums, aggregate, len(grp)), 4))
        if len(cats) > max_categories:
            primary = series[0]["values"]
            ranked = sorted(range(len(cats)), key=lambda i: (-primary[i], i))[:max_categories]
            cats = [cats[i] for i in ranked]
            for s in series:
                s["values"] = [s["values"][i] for i in ranked]
            warnings.append(f"聚合后类别较多（{len(order)} 个），图表仅展示数值最高的前 {max_categories} 个类别")
    else:
        if not any(to_number(r.get(vc)) is not None for r in rows for vc in value_columns):
            raise ValidationError("所选数值列没有任何可解析的数字", code="no_numeric_data")
        series = [{"name": vc, "values": []} for vc in value_columns]
        for r in rows:
            nums = [to_number(r.get(vc)) for vc in value_columns]
            if all(n is None for n in nums):
                continue
            cats.append(format_value(r.get(category_column)).strip() or "（空）")
            for s, n in zip(series, nums):
                s["values"].append(float(n) if n is not None else 0.0)
        if len(cats) > max_categories:
            cats = cats[:max_categories]
            for s in series:
                s["values"] = s["values"][:max_categories]
            warnings.append(f"数据行较多（{len(rows)} 行），图表仅展示前 {max_categories} 个类别；可选择「分组聚合」汇总后展示")
    return cats, series, warnings


def _compute_stats(categories: List[str], series: List[Dict[str, Any]]) -> Dict[str, Any]:
    primary = series[0]
    vals = primary["values"]
    total = float(sum(vals))
    avg = float(total / len(vals)) if vals else 0.0
    if vals:
        max_i = max(range(len(vals)), key=lambda i: (vals[i], -i))
        min_i = min(range(len(vals)), key=lambda i: (vals[i], i))
        max_item = {"category": categories[max_i], "value": vals[max_i]}
        min_item = {"category": categories[min_i], "value": vals[min_i]}
    else:
        max_item = min_item = {"category": "—", "value": 0.0}
    return {"total": total, "avg": avg, "max": max_item, "min": min_item,
            "count": len(vals), "primary": primary["name"], "values": vals}


# ---------------------------------------------------------------------------
# 幻灯片辅助
# ---------------------------------------------------------------------------
def _footer(slide, theme: Dict[str, str], color: str, page_no: Optional[int] = None,
            note: str = "OfficeAutoPilot · 零 AI 确定性生成") -> None:
    _textbox(slide, MARGIN_X, SLIDE_H - 0.46, 7.0, 0.28, note, 9, color)
    if page_no is not None:
        _textbox(slide, SLIDE_W - MARGIN_X - 1.0, SLIDE_H - 0.46, 1.0, 0.28,
                 f"{page_no:02d}", 9, color, align=PP_ALIGN.RIGHT)


def _slide_title(slide, theme: Dict[str, str], eyebrow: str, title: str, subtitle: str = "") -> None:
    _shape(slide, MARGIN_X, 0.52, 0.42, 0.07, theme["accent"])
    _textbox(slide, MARGIN_X, 0.68, 8.0, 0.26, eyebrow, 9.5, theme["muted"])
    _textbox(slide, MARGIN_X, 0.95, CONTENT_W, 0.56,
             title, _fit(title, 26, CONTENT_W), theme["text"], bold=True)
    if subtitle:
        _textbox(slide, MARGIN_X, 1.5, CONTENT_W, 0.3, subtitle, 11.5, theme["muted"])
    _shape(slide, MARGIN_X, 1.86 if subtitle else 1.66, CONTENT_W, 0.012, theme["line"])


def _fit(text: str, base: float, width_in: float) -> float:
    units = max(1.0, sum(1.0 if ord(ch) > 255 else 0.56 for ch in str(text)))
    return max(12.0, min(base, width_in * 72.0 / units))


def _add_cover(prs, blank, theme, title: str, subtitle: str, source_name: str, sheet_name: str):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, theme["cover_bg"])
    _shape(slide, 0, 0, 0.22, SLIDE_H, theme["accent2"])
    _textbox(slide, 0.95, 1.05, 11.0, 0.3, "EXCEL → CHART PPT · 零 AI 确定性生成", 10.5, theme["cover_muted"])
    _textbox(slide, 0.95, 2.15, 11.5, 1.15, title, _fit(title, 40, 11.2), theme["cover_text"], bold=True)
    _shape(slide, 0.98, 3.55, 1.15, 0.07, theme["cover_accent"])
    if subtitle:
        _textbox(slide, 0.98, 3.85, 11.3, 0.7, subtitle, 18, theme["cover_muted"])
    today = _dt.date.today().strftime("%Y-%m-%d")
    src = f"数据来源：{source_name}" + (f" · 工作表：{sheet_name}" if sheet_name and sheet_name != "CSV" else "")
    _textbox(slide, 0.98, 5.65, 11.0, 0.32, src, 12, theme["cover_muted"])
    _textbox(slide, 0.98, 6.05, 11.0, 0.32, f"生成日期：{today} · 主题：{theme['label']}", 12, theme["cover_muted"])
    _footer(slide, theme, theme["cover_muted"])
    return slide


def _card(slide, x: float, y: float, w: float, h: float, theme: Dict[str, str],
          label: str, value: str, note: str = "") -> None:
    _shape(slide, x, y, w, h, fill=theme["surface"], line=theme["line"],
           kind=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08)
    _shape(slide, x, y, 0.06, h, fill=theme["accent"])
    _textbox(slide, x + 0.2, y + 0.16, w - 0.3, 0.26, label, 10, theme["muted"])
    _textbox(slide, x + 0.2, y + 0.44, w - 0.3, 0.5, value, _fit(value, 25, w - 0.36), theme["text"], bold=True)
    if note:
        _textbox(slide, x + 0.2, y + h - 0.42, w - 0.3, 0.3, note, 9.5, theme["muted"])


def _add_kpi_slide(prs, blank, theme, stats, series, aggregate, total_rows, cat_col,
                   primary_unit_note: str = ""):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, theme["bg"])
    agg_label = AGG_LABELS.get(aggregate or "", "原始明细")
    _slide_title(slide, theme, "KPI SUMMARY",
                 f"{stats['primary']} · 关键指标",
                 f"口径：{agg_label} · 原表 {total_rows} 行 · 图内 {stats['count']} 个「{cat_col}」类别")
    n = 5
    gap = 0.16
    w = (CONTENT_W - gap * (n - 1)) / n
    y = 2.25
    h = 2.2
    cards = [
        ("合计", _fmt_num(stats["total"]), f"「{stats['primary']}」"),
        ("平均", _fmt_num(stats["avg"]), f"共 {stats['count']} 个类别"),
        ("最高", _fmt_num(stats["max"]["value"]), f"{stats['max']['category']}"),
        ("最低", _fmt_num(stats["min"]["value"]), f"{stats['min']['category']}"),
        ("类别数 / 记录数", str(stats["count"]), f"原表 {total_rows} 行"),
    ]
    for i, (label, value, note) in enumerate(cards):
        _card(slide, MARGIN_X + i * (w + gap), y, w, h, theme, label, value, note)
    # 其他数值列摘要
    others = series[1:]
    if others:
        parts = []
        for s in others[:4]:
            parts.append(f"{s['name']} 合计 {_fmt_num(sum(s['values']))}（平均 {_fmt_num(sum(s['values']) / len(s['values']) if s['values'] else 0)}）")
        _shape(slide, MARGIN_X, 4.9, CONTENT_W, 1.15, fill=theme["soft"],
               kind=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06)
        _textbox(slide, MARGIN_X + 0.25, 5.08, CONTENT_W - 0.5, 0.26, "其他数值列", 10, theme["muted"])
        _textbox(slide, MARGIN_X + 0.25, 5.42, CONTENT_W - 0.5, 0.45, "  ·  ".join(parts), 12, theme["text"])
    if primary_unit_note:
        _textbox(slide, MARGIN_X, 6.25, CONTENT_W, 0.3, primary_unit_note, 10, theme["muted"])
    _footer(slide, theme, theme["muted"], 2)
    return slide


def _split_secondary_series(series: Sequence[Dict[str, Any]]) -> Tuple[List[int], List[int]]:
    """把数值量级与第一系列相差超过 10 倍的系列分到次坐标轴（右侧 Y 轴）。"""
    if len(series) <= 1:
        return list(range(len(series))), []
    primary_max = max((abs(v) for v in series[0]["values"]), default=0.0)
    primary: List[int] = [0]
    secondary: List[int] = []
    for i in range(1, len(series)):
        m = max((abs(v) for v in series[i]["values"]), default=0.0)
        if primary_max > 0 and m > 0 and (
            m / primary_max > _SECONDARY_SCALE_RATIO or primary_max / m > _SECONDARY_SCALE_RATIO
        ):
            secondary.append(i)
        else:
            primary.append(i)
    return primary, secondary


def _set_child_val(parent, tag: str, val: str) -> None:
    el = parent.find(qn(tag))
    if el is None:
        el = parent.makeelement(qn(tag), {})
        parent.append(el)
    el.set("val", val)


def _set_axis_crosses(axis_el, val: str = "max") -> None:
    """就地设置轴交叉位置（保持 OOXML 子元素顺序合法）。"""
    for x in axis_el.findall(qn("c:crossesAt")):
        axis_el.remove(x)
    crosses = axis_el.find(qn("c:crosses"))
    if crosses is None:
        cross_ax = axis_el.find(qn("c:crossAx"))
        crosses = axis_el.makeelement(qn("c:crosses"), {})
        if cross_ax is not None:
            cross_ax.addnext(crosses)
        else:
            axis_el.append(crosses)
    crosses.set("val", val)


def _convert_bar_ser_to_line(ser_el, color_hex: str) -> None:
    """把柱形系列的 c:ser 元素改成折线系列格式（线色 + 圆形数据点标记）。"""
    spPr = ser_el.find(qn("c:spPr"))
    if spPr is None:
        spPr = ser_el.makeelement(qn("c:spPr"), {})
        tx = ser_el.find(qn("c:tx"))
        if tx is not None:
            tx.addnext(spPr)
        else:
            ser_el.insert(0, spPr)
    for child in list(spPr):
        spPr.remove(child)
    ln = spPr.makeelement(qn("a:ln"), {"w": "28575"})
    sf = ln.makeelement(qn("a:solidFill"), {})
    sf.append(sf.makeelement(qn("a:srgbClr"), {"val": color_hex}))
    ln.append(sf)
    spPr.append(ln)
    for tag in ("c:invertIfNegative", "c:shape", "c:pictureOptions", "c:marker"):
        for x in ser_el.findall(qn(tag)):
            ser_el.remove(x)
    marker = parse_xml(
        f'<c:marker {nsdecls("c", "a")}>'
        '<c:symbol val="circle"/><c:size val="7"/>'
        f'<c:spPr><a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>'
        '</c:marker>'
    )
    spPr.addnext(marker)


def _apply_secondary_axis(chart, series: Sequence[Dict[str, Any]], palette: Sequence[str]) -> bool:
    """当存在量级相差 >10× 的系列时，把它们放到右侧次坐标轴（折线组合图，原生可编辑）。"""
    if len(series) <= 1:
        return False
    _primary_idx, secondary_idx = _split_secondary_series(series)
    if not secondary_idx:
        return False
    try:
        plot_area = chart._chartSpace.chart.plotArea
        prim_chart_el = chart.plots[0]._element
        ser_els = prim_chart_el.findall(qn("c:ser"))
        if len(ser_els) != len(series):
            return False
        prim_cat = plot_area.find(qn("c:catAx"))
        prim_val = plot_area.find(qn("c:valAx"))
        if prim_cat is None or prim_val is None:
            return False
        used_ids: List[int] = []
        for x in plot_area.iter(qn("c:axId")):
            v = x.get("val") or ""
            if v.lstrip("-").isdigit():
                used_ids.append(int(v))
        next_id = max(used_ids + [0]) + 1
        sec_cat_id, sec_val_id = str(next_id), str(next_id + 1)

        # 1) 次坐标轴系列用折线图组（c:lineChart）：柱状主系列 + 折线次系列是标准双轴组合图，
        #    不会像「两个柱状图组」那样在同一类别槽里互相遮挡。
        sec_chart_el = parse_xml(
            f'<c:lineChart {nsdecls("c", "a")}>'
            '<c:grouping val="standard"/>'
            '<c:varyColors val="0"/>'
            '</c:lineChart>'
        )
        for k in secondary_idx:
            ser_el = ser_els[k]
            prim_chart_el.remove(ser_el)
            _convert_bar_ser_to_line(ser_el, palette[k % len(palette)])
            sec_chart_el.append(ser_el)
        sec_vals = [v for k in secondary_idx for v in series[k]["values"]]
        prim_dlbls = prim_chart_el.find(qn("c:dLbls"))
        if prim_dlbls is not None:
            sec_dlbls = deepcopy(prim_dlbls)
            nf = sec_dlbls.find(qn("c:numFmt"))
            if nf is not None:
                nf.set("formatCode", _num_format(sec_vals))
                nf.set("sourceLinked", "0")
            pos = sec_dlbls.find(qn("c:dLblPos"))
            if pos is not None:
                pos.set("val", "t")
            sec_chart_el.append(sec_dlbls)
        sec_chart_el.append(parse_xml(f'<c:marker {nsdecls("c")} val="1"/>'))
        sec_chart_el.append(parse_xml(f'<c:smooth {nsdecls("c")} val="0"/>'))
        for ax_id in (sec_cat_id, sec_val_id):
            sec_chart_el.append(sec_chart_el.makeelement(qn("c:axId"), {"val": ax_id}))

        # 2) 右侧次数值轴 + 隐藏的次类别轴（不重复显示类别标签、不画次网格线）
        sec_cat = deepcopy(prim_cat)
        _set_child_val(sec_cat, "c:axId", sec_cat_id)
        _set_child_val(sec_cat, "c:crossAx", sec_val_id)
        _set_child_val(sec_cat, "c:delete", "1")
        _set_child_val(sec_cat, "c:axPos", "b")
        _set_child_val(sec_cat, "c:tickLblPos", "none")
        _set_axis_crosses(sec_cat, "max")

        sec_val = deepcopy(prim_val)
        _set_child_val(sec_val, "c:axId", sec_val_id)
        _set_child_val(sec_val, "c:crossAx", sec_cat_id)
        _set_child_val(sec_val, "c:axPos", "r")
        _set_child_val(sec_val, "c:delete", "0")
        for x in sec_val.findall(qn("c:majorGridlines")):
            sec_val.remove(x)
        nf = sec_val.find(qn("c:numFmt"))
        if nf is not None:
            nf.set("formatCode", _num_format(sec_vals))
            nf.set("sourceLinked", "0")
        _set_axis_crosses(sec_val, "max")

        plot_area.append(sec_chart_el)
        plot_area.append(sec_cat)
        plot_area.append(sec_val)
        return True
    except Exception:
        return False


def _style_chart(chart, chart_type: str, theme: Dict[str, str], palette: List[str],
                 title: str, categories: List[str], series: List[Dict[str, Any]]) -> None:
    chart.has_title = True
    tf = chart.chart_title.text_frame
    tf.text = title
    p = tf.paragraphs[0]
    for r in p.runs:
        r.font.size = Pt(15)
        r.font.bold = True
        r.font.name = FONT
        r.font.color.rgb = _rgb(theme["text"])
    try:
        chart.font.size = Pt(11)
        chart.font.name = FONT
        chart.font.color.rgb = _rgb(theme["text"])
    except Exception:
        pass

    is_pie = chart_type == "pie"
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    try:
        chart.legend.font.size = Pt(10.5)
        chart.legend.font.color.rgb = _rgb(theme["muted"])
        chart.legend.font.name = FONT
    except Exception:
        pass

    plot = chart.plots[0]
    if is_pie:
        plot.vary_by_categories = True
        try:
            plot.has_data_labels = True
            dl = plot.data_labels
            dl.show_category_name = True
            dl.show_percentage = True
            dl.show_value = False
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
            dl.font.size = Pt(10)
            dl.font.color.rgb = _rgb(theme["text"])
            dl.font.name = FONT
        except Exception:
            pass
        ser = plot.series[0]
        for i, pt in enumerate(ser.points):
            try:
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = _rgb(palette[i % len(palette)])
                pt.format.line.color.rgb = _rgb(theme["surface"])
                pt.format.line.width = Pt(1)
            except Exception:
                pass
        return

    # 柱 / 条 / 折线
    try:
        plot.gap_width = 70
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.show_value = True
        dl.number_format = _num_format([v for s in series for v in s["values"]])
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.ABOVE if chart_type == "line" else XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size = Pt(9.5)
        dl.font.color.rgb = _rgb(theme["muted"])
        dl.font.name = FONT
    except Exception:
        pass
    for i, ser in enumerate(plot.series):
        col = _rgb(palette[i % len(palette)])
        if chart_type == "line":
            try:
                ser.smooth = False
                ser.format.line.color.rgb = col
                ser.format.line.width = Pt(2.5)
                ser.marker.style = XL_MARKER_STYLE.CIRCLE
                ser.marker.size = 7
                ser.marker.format.fill.solid()
                ser.marker.format.fill.fore_color.rgb = col
                ser.marker.format.line.color.rgb = _rgb(theme["surface"])
            except Exception:
                pass
        else:
            try:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = col
                ser.format.line.fill.background()
            except Exception:
                pass

    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = _rgb(theme["line"])
        va.major_gridlines.format.line.width = Pt(0.75)
        va.format.line.color.rgb = _rgb(theme["line"])
        va.tick_labels.font.size = Pt(9.5)
        va.tick_labels.font.color.rgb = _rgb(theme["muted"])
        va.tick_labels.number_format = _num_format([v for s in series for v in s["values"]])
        va.tick_labels.number_format_is_linked = False
        ca = chart.category_axis
        ca.format.line.color.rgb = _rgb(theme["line"])
        ca.tick_labels.font.size = Pt(9.5)
        ca.tick_labels.font.color.rgb = _rgb(theme["muted"])
        # 类别较多时倾斜标签，避免重叠
        if len(categories) > 6 or max((len(c) for c in categories), default=0) > 5:
            from pptx.enum.chart import XL_TICK_LABEL_POSITION
            ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
            txPr = ca._element.find("{http://schemas.openxmlformats.org/drawingml/2006/chart}txPr")
            if txPr is not None:
                bodyPr = txPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr")
                if bodyPr is not None:
                    bodyPr.set("rot", "-2700000")
                    bodyPr.set("vert", "horz")
    except Exception:
        pass


def _add_chart_slide(prs, blank, theme, chart_type: str, categories, series,
                     chart_title: str, subtitle: str, aggregate: Optional[str], cat_col: str):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, theme["bg"])
    _slide_title(slide, theme, "NATIVE EDITABLE CHART", chart_title, subtitle)
    palette = CHART_PALETTES.get(theme_key(theme), CHART_PALETTES["slate"])
    if chart_type == "pie":
        plot_series = series[:1]
    else:
        plot_series = series

    chart_data = CategoryChartData()
    chart_data.categories = categories
    for s in plot_series:
        chart_data.add_series(s["name"], s["values"])
    x, y, cx, cy = MARGIN_X, 2.02, CONTENT_W, 4.78
    gframe = slide.shapes.add_chart(CHART_TYPES[chart_type]["xl"], Inches(x), Inches(y),
                                    Inches(cx), Inches(cy), chart_data)
    chart = gframe.chart
    _style_chart(chart, chart_type, theme, palette, chart_title, categories, plot_series)
    sec_used = chart_type != "pie" and _apply_secondary_axis(chart, plot_series, palette)
    # 图表区域：白底 + 细边框，贴近页面主题
    try:
        chart.format.fill.solid()
        chart.format.fill.fore_color.rgb = _rgb(theme["surface"])
        chart.format.line.color.rgb = _rgb(theme["line"])
        chart.format.line.width = Pt(0.75)
    except Exception:
        pass
    # 演讲者备注：数据口径说明
    try:
        note = (f"数据口径：{'按「' + cat_col + '」' + AGG_LABELS.get(aggregate or '', '原始明细') if aggregate else '原始明细（未聚合）'}；"
                f"系列：{'、'.join(s['name'] for s in plot_series)}；类别数：{len(categories)}。"
                + ("量级相差超过 10 倍的系列已放到右侧次坐标轴。" if sec_used else "")
                + "本图表为 PowerPoint 原生图表，可右键「编辑数据」修改。")
        slide.notes_slide.notes_text_frame.text = note
    except Exception:
        pass
    _footer(slide, theme, theme["muted"], 3)
    return slide


def theme_key(theme: Dict[str, str]) -> str:
    for k, v in THEMES.items():
        if v is theme or v.get("accent") == theme.get("accent") and v.get("bg") == theme.get("bg"):
            return k
    return "slate"


def _add_table_slide(prs, blank, theme, categories, series, cat_col, aggregate, max_rows: int = 10):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, theme["bg"])
    n_total = len(categories)
    shown = min(n_total, max_rows)
    _slide_title(slide, theme, "DATA TABLE", "数据明细",
                 f"展示前 {shown} 行" + (f"（共 {n_total} 个类别）" if n_total > shown else "") + " + 合计行")
    headers = [cat_col] + [s["name"] for s in series]
    rows = []
    for i in range(shown):
        rows.append([categories[i]] + [s["values"][i] for s in series])
    totals = ["合计"] + [round(sum(s["values"]), 4) for s in series]
    n_rows = 1 + len(rows) + 1
    n_cols = len(headers)
    y = 2.1
    table_h = min(4.5, 0.38 * n_rows)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN_X), Inches(y), Inches(CONTENT_W), Inches(table_h))
    table = shape.table
    first_w = max(1.8, CONTENT_W * 0.34)
    rest_w = (CONTENT_W - first_w) / max(1, n_cols - 1)
    table.columns[0].width = Inches(first_w)
    for c in range(1, n_cols):
        table.columns[c].width = Inches(rest_w)
    font_size = 11 if n_rows <= 9 else 10

    def _write(r: int, c: int, value: Any, header: bool = False, total: bool = False):
        cell = table.cell(r, c)
        cell.text = ""
        cell.margin_left = cell.margin_right = Inches(0.08)
        cell.margin_top = cell.margin_bottom = Inches(0.03)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.RIGHT
        run = p.add_run()
        if header:
            run.text = str(value)
        elif total and c == 0:
            run.text = str(value)
        elif c == 0:
            run.text = str(value)
        else:
            v = value if isinstance(value, (int, float)) else to_number(value)
            run.text = _fmt_num(float(v)) if v is not None else str(value)
        _style_run(run, font_size, bold=header or total,
                   color="FFFFFF" if header else theme["text"], font=FONT)
        if header:
            _cell_fill(cell, theme["accent"])
        elif total:
            _cell_fill(cell, theme["soft"])
            _cell_border(cell, top=theme["accent"], color_w=1.25)
        else:
            _cell_fill(cell, theme["surface"] if r % 2 == 1 else theme["alt"])

    for c, h in enumerate(headers):
        _write(0, c, h, header=True)
    for r_i, row in enumerate(rows, start=1):
        for c, v in enumerate(row):
            _write(r_i, c, v)
    for c, v in enumerate(totals):
        _write(n_rows - 1, c, v, total=True)
    if n_total > shown:
        _textbox(slide, MARGIN_X, y + table_h + 0.18, CONTENT_W, 0.28,
                 f"注：完整数据共 {n_total} 个类别，此处仅展示前 {shown} 行及合计。", 10, theme["muted"])
    _footer(slide, theme, theme["muted"], 4)
    return slide


def _takeaways(stats, series, categories, aggregate, cat_col, total_rows) -> List[str]:
    agg_label = AGG_LABELS.get(aggregate or "", "原始明细")
    facts: List[str] = []
    if aggregate:
        facts.append(f"原表 {total_rows} 条记录按「{cat_col}」{agg_label}为 {len(categories)} 个类别。")
    else:
        facts.append(f"按「{cat_col}」共展示 {len(categories)} 个类别（原表 {total_rows} 条记录）。")
    facts.append(f"「{stats['primary']}」合计 {_fmt_num(stats['total'])}，平均 {_fmt_num(stats['avg'])}。")
    max_pct = (stats["max"]["value"] / stats["total"] * 100) if stats["total"] not in (0, 0.0) else None
    max_part = f"，占合计 {max_pct:.1f}%" if max_pct is not None else ""
    facts.append(f"最高：{stats['max']['category']}（{_fmt_num(stats['max']['value'])}{max_part}）；"
                 f"最低：{stats['min']['category']}（{_fmt_num(stats['min']['value'])}）。")
    if len(categories) >= 3 and stats["total"] not in (0, 0.0):
        ranked = sorted(zip(categories, stats["values"]), key=lambda x: (-x[1], categories.index(x[0])))
        top3 = ranked[:3]
        top3_sum = sum(v for _, v in top3)
        facts.append(f"前 3 名合计占 {top3_sum / stats['total'] * 100:.1f}%："
                     + "、".join(f"{c}（{_fmt_num(v)}）" for c, v in top3) + "。")
    for s in series[1:2]:
        vals = s["values"]
        tot = sum(vals)
        avg = tot / len(vals) if vals else 0
        facts.append(f"「{s['name']}」合计 {_fmt_num(tot)}，平均 {_fmt_num(avg)}。")
    return facts[:5]


def _add_closing_slide(prs, blank, theme, facts: List[str], title: str):
    slide = prs.slides.add_slide(blank)
    _set_bg(slide, theme["cover_bg"])
    _shape(slide, 0, 0, 0.22, SLIDE_H, theme["accent2"])
    _textbox(slide, 0.95, 0.85, 11.0, 0.3, "KEY TAKEAWAYS · 由数据确定性推导", 10.5, theme["cover_muted"])
    _textbox(slide, 0.95, 1.35, 11.0, 0.75, title, _fit(title, 32, 11.0), theme["cover_text"], bold=True)
    _shape(slide, 0.98, 2.25, 1.15, 0.07, theme["cover_accent"])
    y = 2.65
    step = 0.82 if len(facts) <= 4 else 0.72
    for i, fact in enumerate(facts):
        _shape(slide, 1.0, y + 0.12, 0.11, 0.11, theme["cover_accent"])
        _textbox(slide, 1.32, y, 10.9, 0.62, fact, 15.5, theme["cover_text"])
        y += step
    _textbox(slide, 0.98, 6.55, 11.0, 0.32, "谢谢观看 · OfficeAutoPilot 零 AI 确定性生成", 12, theme["cover_muted"])
    _footer(slide, theme, theme["cover_muted"])
    return slide


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------
def generate_chart_ppt(source: "str | Path", out_path: "str | Path",
                       sheet: Optional[str] = None,
                       category_column: Optional[str] = None,
                       value_columns: Optional[Sequence[str] | str] = None,
                       chart_type: str = "column",
                       aggregate: Optional[str] = None,
                       title: Optional[str] = None,
                       subtitle: Optional[str] = None,
                       theme: str = "slate") -> Dict[str, Any]:
    """读取 .xlsx / .csv，生成 5 页带原生可编辑图表的 .pptx。"""
    p = Path(source)
    chart_type = str(chart_type or "column").lower()
    if chart_type not in CHART_TYPES:
        raise ValidationError(f"不支持的图表类型：{chart_type}（可选 column / bar / line / pie）", code="invalid_options")
    theme = str(theme or "slate").lower()
    if theme not in THEMES:
        raise ValidationError(f"不支持的主题：{theme}（可选 slate / warm / mono）", code="invalid_options")
    agg_raw = aggregate
    if isinstance(agg_raw, str):
        agg_raw = agg_raw.strip().lower()
    aggregate_norm: Optional[str] = None if agg_raw in (None, "", "none", "null") else str(agg_raw).lower()
    if aggregate_norm is not None and aggregate_norm not in AGG_LABELS:
        raise ValidationError("聚合方式仅支持 sum / avg / count（或留空表示不聚合）", code="invalid_options")

    t = ex.read_table(p, sheet)
    columns = t["columns"]
    rows = t["rows"]
    if not columns:
        raise ValidationError("表格为空：找不到表头或数据行", code="empty_table")
    if not rows:
        raise ValidationError("表格没有数据行，无法生成图表 PPT", code="empty_table")

    preview = preview_chart_source(p, sheet)
    if not category_column:
        category_column = preview["suggested"]["category_column"]
    category_column = str(category_column)
    if category_column not in columns:
        raise ValidationError(f"类别列不存在：{category_column}（可用列：{', '.join(columns)}）", code="invalid_column")

    if value_columns is None or value_columns == "" or value_columns == []:
        vcols = list(preview["suggested"]["value_columns"])
    elif isinstance(value_columns, str):
        vcols = [c.strip() for c in re.split(r"[,，、]", value_columns) if c.strip()]
    else:
        vcols = [str(c).strip() for c in value_columns if str(c).strip()]
    if not vcols:
        raise ValidationError("请至少选择一个数值列", code="missing_value_columns")
    for vc in vcols:
        if vc not in columns:
            raise ValidationError(f"数值列不存在：{vc}（可用列：{', '.join(columns)}）", code="invalid_column")
        if vc == category_column:
            raise ValidationError("类别列不能同时作为数值列", code="invalid_column")
    # 去重保序
    seen: set = set()
    vcols = [c for c in vcols if not (c in seen or seen.add(c))]

    warnings: List[str] = []
    if chart_type == "pie" and len(vcols) > 1:
        warnings.append(f"饼图仅支持一个数值列，已使用「{vcols[0]}」（其余列仅用于 KPI 与表格汇总）")
        value_columns_pie = [vcols[0]]
    else:
        value_columns_pie = vcols

    categories, series, data_warnings = _prepare_data(t, category_column, value_columns_pie,
                                                      aggregate_norm)
    warnings.extend(data_warnings)
    if not categories:
        raise ValidationError("没有可用的数据点（请检查类别列与数值列是否匹配）", code="no_numeric_data")

    stats = _compute_stats(categories, series)
    theme_obj = THEMES[theme]
    deck_title = str(title or preview["suggested"]["title"]).strip() or f"{p.stem} · 数据分析"
    deck_subtitle = str(subtitle if subtitle is not None else preview["suggested"]["subtitle"]).strip()
    agg_label = AGG_LABELS.get(aggregate_norm or "", "原始明细")
    chart_title = f"{stats['primary']} · 按「{category_column}」{agg_label if aggregate_norm else '分布'}"
    sec_idx: List[int] = []
    if chart_type != "pie":
        _p_idx, sec_idx = _split_secondary_series(series)
        if sec_idx:
            warnings.append(
                "系列数值量级相差超过 10 倍：「" + "、".join(series[i]["name"] for i in sec_idx)
                + "」已使用右侧次坐标轴显示"
            )
    if sec_idx:
        chart_subtitle = "系列：" + "、".join(
            f"{s['name']}（{'右轴' if i in sec_idx else '左轴'}）" for i, s in enumerate(series)
        ) + f" · 共 {len(categories)} 个数据点"
    else:
        chart_subtitle = "系列：" + "、".join(s["name"] for s in series) + f" · 共 {len(categories)} 个数据点"
    if len(categories) > 6:
        chart_subtitle += " · 图表为 PowerPoint 原生可编辑图表"

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    _add_cover(prs, blank, theme_obj, deck_title, deck_subtitle, p.name, t.get("sheet") or "")
    _add_kpi_slide(prs, blank, theme_obj, stats, series, aggregate_norm, t["total_rows"], category_column)
    _add_chart_slide(prs, blank, theme_obj, chart_type, categories, series,
                     chart_title, chart_subtitle, aggregate_norm, category_column)
    _add_table_slide(prs, blank, theme_obj, categories, series, category_column, aggregate_norm)
    facts = _takeaways(stats, series, categories, aggregate_norm, category_column, t["total_rows"])
    _add_closing_slide(prs, blank, theme_obj, facts, "核心结论")

    out = Path(out_path)
    if out.suffix.lower() != ".pptx":
        out = out.with_suffix(".pptx")
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(f".{out.name}.part_{os.getpid()}")
    prs.save(str(tmp))
    os.replace(tmp, out)

    return {
        "out": str(out),
        "file": p.name,
        "sheet": t.get("sheet"),
        "slides": len(prs.slides),
        "theme": theme,
        "theme_label": theme_obj["label"],
        "chart_type": chart_type,
        "chart_type_label": CHART_TYPES[chart_type]["label"],
        "category_column": category_column,
        "value_columns": vcols,
        "aggregate": aggregate_norm or "none",
        "aggregate_label": agg_label,
        "rows_used": len(categories),
        "source_rows": t["total_rows"],
        "categories": categories[:30],
        "stats": {
            "total": round(stats["total"], 4),
            "avg": round(stats["avg"], 4),
            "max": {"category": stats["max"]["category"], "value": round(stats["max"]["value"], 4)},
            "min": {"category": stats["min"]["category"], "value": round(stats["min"]["value"], 4)},
            "count": stats["count"],
        },
        "takeaways": facts,
        "title": deck_title,
        "size": out.stat().st_size,
        "warnings": warnings,
    }
