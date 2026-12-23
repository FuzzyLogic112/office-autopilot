import io
import json
import zipfile
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE

import cli
from engine import chart_ppt as cp
from engine import samples
from engine.util import ValidationError


def run_json(capsys, argv):
    code = cli.main(argv)
    out = capsys.readouterr().out
    return code, json.loads(out)


def _chart_of(prs):
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.has_chart:
                return slide, sh.chart
    return None, None


def _all_text(prs):
    out = []
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip():
                out.append(sh.text_frame.text)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        out.append(cell.text)
    return "\n".join(out)


# ---------------------------------------------------------------------------
# 预览与列推断
# ---------------------------------------------------------------------------
def test_preview_chart_source_sample(samples):
    pv = cp.preview_chart_source(samples / "月度销售数据.xlsx")
    assert pv["file"] == "月度销售数据.xlsx" and pv["sheets"] == ["月度销售"]
    assert pv["columns"] == ["月份", "区域", "产品线", "销售额", "订单数", "成本"]
    assert pv["numeric_columns"] == ["销售额", "订单数", "成本"]
    assert pv["suggested"]["category_column"] == "月份"
    assert pv["suggested"]["value_columns"] == ["销售额", "订单数"]
    assert pv["total_rows"] == 18 and len(pv["sample_rows"]) == 5
    assert pv["sample_rows"][0]["区域"] == "华东"
    assert [t["value"] for t in pv["chart_types"]] == ["column", "bar", "line", "pie"]
    assert len(pv["aggregates"]) == 4


def test_preview_csv_and_empty(tmp_path):
    csv_p = tmp_path / "sales.csv"
    csv_p.write_text("地区,收入,数量\n华东,100,5\n华南,200,9\n", encoding="utf-8")
    pv = cp.preview_chart_source(csv_p)
    assert pv["sheet"] == "CSV" and pv["numeric_columns"] == ["收入", "数量"]
    assert pv["suggested"]["category_column"] == "地区"
    empty = tmp_path / "empty.xlsx"
    wb = Workbook()
    wb.save(empty)
    with pytest.raises(ValidationError) as ei:
        cp.preview_chart_source(empty)
    assert ei.value.code == "empty_table"


# ---------------------------------------------------------------------------
# 生成：5 页结构与原生可编辑图表
# ---------------------------------------------------------------------------
@pytest.mark.parametrize("chart_type,expected", [
    ("column", XL_CHART_TYPE.COLUMN_CLUSTERED),
    ("bar", XL_CHART_TYPE.BAR_CLUSTERED),
    ("line", XL_CHART_TYPE.LINE_MARKERS),
    ("pie", XL_CHART_TYPE.PIE),
])
def test_generate_all_chart_types_native_chart(samples, tmp_path, chart_type, expected):
    out = tmp_path / f"deck_{chart_type}.pptx"
    res = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", out, chart_type=chart_type,
                                aggregate="sum", theme="slate")
    assert res["slides"] == 5 and res["rows_used"] == 6 and out.exists()
    assert res["chart_type"] == chart_type and res["chart_type_label"]
    # 第 3 页包含原生图表对象（不是图片）
    prs = Presentation(str(out))
    assert len(prs.slides) == 5
    assert res["stats"]["total"] == 1897.2
    assert res["stats"]["max"]["category"] == "6月"
    slide3, chart = _chart_of(prs)
    assert chart is not None, "第 3 页应包含真实图表对象"
    assert chart.chart_type == expected
    series = chart.plots[0].series
    if chart_type == "pie":
        assert len(series) == 1 and series[0].name == "销售额"
    else:
        assert [s.name for s in series] == ["销售额", "订单数"]
    assert abs(sum(series[0].values) - 1897.2) < 0.01
    # 含图例与数据标签
    assert chart.has_legend is True
    assert chart.plots[0].has_data_labels is True
    # PPTX 内部必须存在 chart XML（可编辑图表证据）
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
    assert any(n.startswith("ppt/charts/chart") and n.endswith(".xml") for n in names)
    # 幻灯片结构：封面、KPI、图表、数据表、结论
    texts = _all_text(prs)
    assert "KPI SUMMARY" in texts and "NATIVE EDITABLE CHART" in texts and "DATA TABLE" in texts
    assert "核心结论" in texts
    # 数据表页含合计行
    table_slide = prs.slides[3]
    tables = [sh.table for sh in table_slide.shapes if sh.has_table]
    assert len(tables) == 1
    last_row = [c.text for c in tables[0].rows[len(tables[0].rows) - 1].cells]
    assert last_row[0] == "合计" and last_row[1].replace(",", "") == "1897.2"


def test_generate_aggregate_modes_and_groupby(samples, tmp_path):
    # 按区域求和
    r_sum = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / "a.pptx",
                                  category_column="区域", value_columns=["销售额"],
                                  aggregate="sum", chart_type="bar")
    cats = r_sum["categories"]
    assert cats == ["华东", "华南", "华北"]
    prs = Presentation(str(tmp_path / "a.pptx"))
    _, chart = _chart_of(prs)
    vals = list(chart.plots[0].series[0].values)
    assert [round(v, 1) for v in vals] == [867.4, 607.4, 422.4]
    assert r_sum["stats"]["total"] == 1897.2

    # 平均 / 计数
    r_avg = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / "b.pptx",
                                  category_column="区域", value_columns=["销售额"],
                                  aggregate="avg")
    assert r_avg["stats"]["avg"] == round((867.4 / 6 + 607.4 / 6 + 422.4 / 6) / 3, 4)
    assert r_avg["stats"]["count"] == 3
    r_cnt = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / "c.pptx",
                                  category_column="区域", value_columns=["销售额"],
                                  aggregate="count")
    assert r_cnt["stats"]["total"] == 18.0
    _, chart_cnt = _chart_of(Presentation(str(tmp_path / "c.pptx")))
    assert list(chart_cnt.plots[0].series[0].values) == [6.0, 6.0, 6.0]

    # 不聚合：逐行 18 个数据点
    r_raw = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / "raw.pptx",
                                  category_column="月份", value_columns=["销售额", "订单数"],
                                  aggregate=None)
    assert r_raw["rows_used"] == 18 and r_raw["aggregate"] == "none"
    _, chart_raw = _chart_of(Presentation(str(tmp_path / "raw.pptx")))
    assert len(list(chart_raw.plots[0].series[0].values)) == 18


def test_themes_pie_warning_and_english_titles(samples, tmp_path):
    for theme in ("slate", "warm", "mono"):
        res = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / f"{theme}.pptx",
                                    chart_type="column", aggregate="sum", theme=theme,
                                    title="2026 上半年销售复盘", subtitle="按月份汇总")
        assert res["theme"] == theme and res["title"] == "2026 上半年销售复盘"
        assert "2026 上半年销售复盘" in _all_text(Presentation(str(tmp_path / f"{theme}.pptx")))
    # 饼图多数值列 → 只使用第一列并 warning
    r = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", tmp_path / "pie.pptx",
                              chart_type="pie", aggregate="sum", value_columns=["销售额", "成本"])
    assert r["warnings"] and "饼图" in r["warnings"][0]
    assert r["value_columns"] == ["销售额", "成本"]


def test_generate_from_csv(tmp_path):
    csv_p = tmp_path / "dept.csv"
    csv_p.write_text("部门,人数,预算\n研发部,30,120\n市场部,12,80\n财务部,8,45\n", encoding="utf-8-sig")
    out = tmp_path / "dept.pptx"
    res = cp.generate_chart_ppt(csv_p, out, chart_type="line", aggregate=None, value_columns=["预算"])
    assert res["slides"] == 5 and res["category_column"] == "部门"
    assert res["value_columns"] == ["预算"]
    assert res["stats"]["total"] == 245.0
    texts = _all_text(Presentation(str(out)))
    assert "研发部" in texts and "部门" in texts


def test_many_rows_truncation_and_warnings(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["项目", "数值"])
    for i in range(1, 41):
        ws.append([f"项目{i}", i * 10])
    p = tmp_path / "many.xlsx"
    wb.save(p)
    res = cp.generate_chart_ppt(p, tmp_path / "many.pptx", chart_type="column", aggregate=None)
    assert res["rows_used"] == 30 and any("仅展示前 30" in w for w in res["warnings"])
    # 聚合后 >30 组也会排序取前 30
    res2 = cp.generate_chart_ppt(p, tmp_path / "many2.pptx", chart_type="bar",
                                 category_column="项目", value_columns=["数值"], aggregate="sum")
    assert res2["rows_used"] == 30 and res2["categories"][0] == "项目40"
    assert any("前 30" in w for w in res2["warnings"])


def test_generate_errors(samples, tmp_path):
    src = samples / "月度销售数据.xlsx"
    cases = [
        ({"chart_type": "radar"}, "invalid_options"),
        ({"theme": "pink"}, "invalid_options"),
        ({"aggregate": "median"}, "invalid_options"),
        ({"category_column": "不存在"}, "invalid_column"),
        ({"value_columns": ["不存在"]}, "invalid_column"),
        ({"category_column": "月份", "value_columns": ["月份"]}, "invalid_column"),
        ({"category_column": "区域", "value_columns": ["产品线"]}, "no_numeric_data"),
    ]
    for kwargs, code in cases:
        with pytest.raises(ValidationError) as ei:
            cp.generate_chart_ppt(src, tmp_path / "bad.pptx", **kwargs)
        assert ei.value.code == code, f"{kwargs} -> {ei.value.code}"
    with pytest.raises(ValidationError) as ei:
        cp.generate_chart_ppt(samples / "员工手册_2025版.docx", tmp_path / "bad.pptx")
    assert ei.value.code == "unsupported_file_type"


# ---------------------------------------------------------------------------
# Web API
# ---------------------------------------------------------------------------
def test_chart_ppt_api(app_env, sample_job):
    c = app_env["client"]
    job_id, files = sample_job
    ref = {"job_id": job_id, "file": "月度销售数据.xlsx"}
    r = c.post("/api/ppt/chart-preview", json=ref).get_json()
    assert r["ok"] is True
    d = r["data"]
    assert d["numeric_columns"] == ["销售额", "订单数", "成本"]
    assert d["suggested"]["category_column"] == "月份"
    assert d["job_id"] == job_id and d["file"] == "月度销售数据.xlsx"

    r = c.post("/api/ppt/chart-ppt", json={
        **ref, "category_column": "区域", "value_columns": ["销售额"],
        "chart_type": "bar", "aggregate": "sum", "theme": "warm", "title": "区域销售对比",
    }).get_json()
    assert r["ok"] is True
    res = r["data"]
    assert res["slides"] == 5 and res["chart_type"] == "bar" and res["theme"] == "warm"
    assert res["rows_used"] == 3 and res["stats"]["total"] == 1897.2
    assert res["downloads"][0]["name"].endswith(".pptx")
    raw = c.get(res["downloads"][0]["url"])
    assert raw.status_code == 200 and raw.data[:2] == b"PK"
    prs = Presentation(io.BytesIO(raw.data))
    _, chart = _chart_of(prs)
    assert chart is not None and [s.name for s in chart.plots[0].series] == ["销售额"]
    # 任务日志记录
    jobs = c.get("/api/jobs").get_json()["data"]["jobs"]
    assert any(j["kind"] == "ppt_chart" for j in jobs)

    # 错误分支
    r = c.post("/api/ppt/chart-ppt", json={**ref, "chart_type": "radar"}).get_json()
    assert r["ok"] is False and r["error"]["code"] == "invalid_options"
    r = c.post("/api/ppt/chart-preview", json={"job_id": job_id, "file": "不存在.xlsx"}).get_json()
    assert r["ok"] is False


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def test_cli_ppt_from_excel(capsys, samples, tmp_path):
    out = tmp_path / "cli.pptx"
    code, p = run_json(capsys, [
        "ppt", "from-excel", "-i", str(samples / "月度销售数据.xlsx"), "-o", str(out),
        "--category", "区域", "--values", "销售额,订单数", "--chart-type", "column",
        "--aggregate", "sum", "--theme", "slate", "--title", "区域销售汇总", "--json",
    ])
    assert code == 0 and p["ok"] is True
    d = p["data"]
    assert d["slides"] == 5 and d["rows_used"] == 3 and d["aggregate"] == "sum"
    assert d["stats"]["total"] == 1897.2 and out.exists()

    # 人类可读
    assert cli.main(["ppt", "from-excel", "-i", str(samples / "月度销售数据.xlsx"),
                     "-o", str(tmp_path / "h.pptx"), "--aggregate", "sum"]) == 0
    printed = capsys.readouterr().out
    assert "原生可编辑图表" in printed and "5 页" in printed

    with pytest.raises(SystemExit) as ei:
        run_json(capsys, ["ppt", "from-excel", "-i", str(samples / "月度销售数据.xlsx"),
                          "-o", str(tmp_path / "x.pptx"), "--chart-type", "bad", "--json"])
    assert ei.value.code == 2
    err_payload = json.loads(capsys.readouterr().out)
    assert err_payload["ok"] is False and err_payload["error"]["code"] == "bad_args"
    code, p = run_json(capsys, ["ppt", "from-excel", "-i", str(samples / "月度销售数据.xlsx"),
                                "-o", str(tmp_path / "x.pptx"), "--category", "不存在", "--json"])
    assert code == 1 and p["error"]["code"] == "invalid_column"
    code, p = run_json(capsys, ["ppt", "from-excel", "-i", str(tmp_path / "nope.xlsx"),
                                "-o", str(tmp_path / "x.pptx"), "--json"])
    assert code == 1 and p["error"]["code"] == "file_not_found"


# ---------------------------------------------------------------------------
# v1.1.2：系列高对比配色 + 量级悬殊系列双轴（O1）
# ---------------------------------------------------------------------------
def test_chart_palettes_high_contrast():
    def _rgb_dist(a, b):
        return sum((int(a[i:i + 2], 16) - int(b[i:i + 2], 16)) ** 2 for i in (0, 2, 4)) ** 0.5

    for name, pal in cp.CHART_PALETTES.items():
        colors = [c.upper() for c in pal]
        assert len(set(colors)) == len(colors), name
        # 相邻系列必须有明显色差（旧版 1B4332 与 2D6A4F 两个深绿 RGB 距离仅 ~52）
        for a, b in zip(colors, colors[1:]):
            assert _rgb_dist(a, b) >= 120, f"{name}: {a} vs {b} = {_rgb_dist(a, b):.0f}"
        assert _rgb_dist(colors[0], colors[1]) >= 160, f"{name}: {colors[:2]}"


def test_secondary_axis_for_disparate_scales(tmp_path):
    """销售额(≈10 万) 与 订单数(≈5) 量级相差 >10×：订单数应变为右轴折线组合图。"""
    wb = Workbook()
    ws = wb.active
    ws.append(["大区", "销售额", "订单数"])
    for row in [("华东", 100351.25, 5), ("华南", 79950.75, 5), ("华北", 103250.5, 4)]:
        ws.append(row)
    src = tmp_path / "q4.xlsx"
    wb.save(src)
    out = tmp_path / "q4.pptx"
    res = cp.generate_chart_ppt(src, out, category_column="大区", value_columns=["销售额", "订单数"],
                                chart_type="column", aggregate="sum", theme="slate")
    assert any("次坐标轴" in w for w in res["warnings"])
    prs = Presentation(str(out))
    _, chart = _chart_of(prs)
    assert len(chart.plots) == 2
    assert [s.name for s in chart.plots[0].series] == ["销售额"]
    assert [s.name for s in chart.plots[1].series] == ["订单数"]
    assert type(chart.plots[1]).__name__ == "LinePlot"
    assert list(chart.plots[1].series[0].values) == [5.0, 5.0, 4.0]
    with zipfile.ZipFile(out) as zf:
        xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
    assert "<c:lineChart" in xml and "<c:barChart" in xml
    assert xml.count("<c:valAx>") == 2 and xml.count("<c:catAx>") == 2
    assert '<c:axPos val="r"/>' in xml
    assert xml.count('<c:crosses val="max"/>') >= 2
    texts = _all_text(prs)
    assert "销售额（左轴）" in texts and "订单数（右轴）" in texts


def test_secondary_axis_not_used_for_comparable_scales(samples, tmp_path):
    out = tmp_path / "normal.pptx"
    res = cp.generate_chart_ppt(samples / "月度销售数据.xlsx", out, aggregate="sum", chart_type="column")
    assert not any("次坐标轴" in w for w in res["warnings"])
    prs = Presentation(str(out))
    _, chart = _chart_of(prs)
    assert len(chart.plots) == 1
    assert [s.name for s in chart.plots[0].series] == ["销售额", "订单数"]
    with zipfile.ZipFile(out) as zf:
        xml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
    assert "<c:lineChart" not in xml
