import datetime as dt
import zipfile

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill

from engine import excel_tools as ex
from engine.util import ValidationError


def _grid(path, sheet=None):
    wb = load_workbook(str(path))
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [list(r) for r in ws.iter_rows(values_only=True)]


def test_read_table_xlsx_and_csv(samples):
    t = ex.read_table(samples / "多部门月报_A.xlsx")
    assert t["columns"] == ["记录编号", "日期", "部门", "负责人", "项目", "收入", "支出", "工时", "备注"]
    assert t["total_rows"] == 8  # 9 行数据里跳过 1 行全空
    assert t["sheets"] == ["部门月报"]

    c = ex.read_table(samples / "客户回款_C.csv")
    assert c["total_rows"] == 4
    assert c["rows"][0]["收入"] == 52000  # CSV 数字自动转换
    assert c["rows"][1]["日期"] == "2026年3月8日"

    with pytest.raises(ValidationError) as ei:
        ex.read_table(samples / "多部门月报_A.xlsx", sheet="不存在")
    assert ei.value.code == "sheet_not_found"


def test_read_table_headers_dedupe_and_extra_cols(tmp_path):
    csv = tmp_path / "t.csv"
    csv.write_text("姓名,姓名,,备注\n张三,李四,王五,赵六,多出来\n", encoding="utf-8-sig")
    t = ex.read_table(csv)
    assert t["columns"] == ["姓名", "姓名_2", "列3", "备注", "列5"]
    assert t["rows"][0]["列5"] == "多出来"


def test_table_profile(samples):
    p = ex.table_profile(samples / "员工名单.xlsx")
    assert p["kind"] == "xlsx"
    assert p["total_rows"] == 12
    assert len(p["preview"]) == 5
    assert p["columns"][1] == "姓名"


def test_excel_merge_vertical(samples, tmp_path):
    out = tmp_path / "合并.xlsx"
    res = ex.excel_merge([samples / "多部门月报_A.xlsx", samples / "多部门月报_B.xlsx", samples / "客户回款_C.csv"], out)
    assert res["rows"] == 8 + 7 + 4
    assert res["mode"] == "vertical"
    assert res["columns"][:3] == ["记录编号", "日期", "部门"]
    grid = _grid(out)
    assert grid[0][0] == "记录编号" and len(grid) == 20
    assert grid[1][0] == "M001"
    wb = load_workbook(str(out))
    ws = wb["合并数据"]
    assert ws["A1"].font.bold is True and ws["A1"].fill.fgColor.rgb.endswith("1B4332")
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:I20"
    assert ws.column_dimensions["A"].width >= 8


def test_excel_merge_header_alignment_and_new_columns(tmp_path):
    a = tmp_path / "a.xlsx"
    b = tmp_path / "b.csv"
    wb = Workbook()
    ws = wb.active
    ws.append(["姓名", "部门"])
    ws.append(["张三", "研发部"])
    wb.save(a)
    b.write_text("姓名,城市\n李四,上海\n", encoding="utf-8")
    out = tmp_path / "m.xlsx"
    res = ex.excel_merge([a, b], out, mode="vertical")
    assert res["columns"] == ["姓名", "部门", "城市"]
    grid = _grid(out)
    assert grid[1] == ["张三", "研发部", None]
    assert grid[2] == ["李四", None, "上海"]


def test_excel_merge_sheets_mode(samples, tmp_path):
    out = tmp_path / "m2.xlsx"
    res = ex.excel_merge([samples / "多部门月报_A.xlsx", samples / "多部门月报_B.xlsx"], out, mode="sheets")
    assert len(res["sheets"]) == 2
    wb = load_workbook(str(out))
    assert wb.sheetnames == res["sheets"]
    assert res["rows"] == 15
    with pytest.raises(ValidationError):
        ex.excel_merge([samples / "多部门月报_A.xlsx"], out, mode="weird")
    with pytest.raises(ValidationError):
        ex.excel_merge([samples / "录用通知书模板.docx"], out)


def test_excel_split_by_department(samples, tmp_path):
    out_dir = tmp_path / "split"
    res = ex.excel_split(samples / "多部门月报_A.xlsx", "部门", out_dir)
    assert res["column"] == "部门"
    values = [g["value"] for g in res["groups"]]
    # 分组键会去除首尾空格（" 产品部 " 与 "产品部" 归为同一组）
    assert values == ["产品部", "研发部", "市场部", "人力资源部", "财务部"]
    assert res["total_rows"] == 8
    assert (out_dir / res["zip"]).exists() or (out_dir / res["zip"]).exists()
    zp = out_dir / f"多部门月报_A_按部门_拆分.zip"
    assert zp.exists()
    with zipfile.ZipFile(zp) as zf:
        assert len(zf.namelist()) == len(res["groups"])
    # 文件内容：表头 + 对应分组行
    g = next(g for g in res["groups"] if g["value"] == "研发部")
    grid = _grid(out_dir / g["file"])
    assert grid[0][0] == "记录编号"
    assert all(r[2] == "研发部" for r in grid[1:])
    assert len(grid) == g["rows"] + 1

    # 用列字母拆分也可以
    res2 = ex.excel_split(samples / "多部门月报_A.xlsx", "C", tmp_path / "split2")
    assert res2["column"] == "部门"
    with pytest.raises(ValidationError) as ei:
        ex.excel_split(samples / "多部门月报_A.xlsx", "不存在的列", tmp_path / "s3")
    assert ei.value.code == "column_not_found"
    with pytest.raises(ValidationError):
        ex.excel_split(samples / "多部门月报_A.xlsx", "记录编号", tmp_path / "s4", max_groups=2)


def test_excel_clean_full_options(samples, tmp_path):
    out = tmp_path / "清洗.xlsx"
    res = ex.excel_clean(samples / "多部门月报_A.xlsx", out, trim=True, remove_empty=True,
                         dedupe_keys=["记录编号"], normalize_dates=True, normalize_numbers=True)
    assert res["rows_before"] == 9
    assert res["rows_after"] == 7
    assert res["removed_empty_rows"] == 1
    assert res["removed_duplicates"] == 1
    assert res["trimmed_cells"] >= 3
    assert res["dates_normalized"] >= 6
    assert res["numbers_normalized"] >= 3
    grid = _grid(out)
    assert grid[0][:4] == ["记录编号", "日期", "部门", "负责人"]
    rows = {r[0]: r for r in grid[1:]}
    assert rows["M001"][2] == "产品部"
    assert rows["M001"][8] == "首批交付"
    assert rows["M003"][1] == dt.datetime(2026, 1, 12)
    assert rows["M004"][1] == dt.datetime(2026, 1, 15)  # 2026年1月15日
    assert rows["M005"][1] == dt.datetime(2026, 1, 18)  # 2026.1.18
    assert rows["M005"][5] == 48000  # ¥48,000
    assert rows["M002"][5] == 85000  # "85,000"
    wb = load_workbook(str(out))
    ws = wb.worksheets[0]
    assert ws["B2"].number_format == "yyyy-mm-dd"
    assert ws.freeze_panes == "A2"


def test_excel_clean_keep_rename_and_other_sheets(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.append(["姓名", "金额", "备注"])
    ws.append([" 张三 ", "1,200", "  a  "])
    ws.append(["张三", "1,200", "重复"])
    ws2 = wb.create_sheet("保留我")
    ws2["A1"] = "不要动我"
    src = tmp_path / "src.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    res = ex.excel_clean(src, out, dedupe_keys=["姓名"], keep_columns=["备注", "姓名"],
                         rename={"姓名": "客户", "备注": "说明"}, normalize_numbers=True)
    assert res["columns"] == ["说明", "客户"]
    assert res["renamed_columns"] == 2
    grid = _grid(out, "数据")
    assert grid == [["说明", "客户"], ["a", "张三"]]
    wb2 = load_workbook(str(out))
    assert wb2["保留我"]["A1"].value == "不要动我"

    with pytest.raises(ValidationError) as ei:
        ex.excel_clean(src, out, keep_columns=["不存在"])
    assert ei.value.code == "column_not_found"
    with pytest.raises(ValidationError) as ei2:
        ex.excel_clean(src, out, dedupe_keys=["不存在"])
    assert ei2.value.code == "column_not_found"
    with pytest.raises(ValidationError):
        ex.excel_clean(src.parent / "x.csv", out)


def test_excel_clean_percent_and_leading_zero(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["编号", "比例", "电话", "负数"])
    ws.append(["00123", "12.5%", "13800138000", "(1,200)"])
    src = tmp_path / "n.xlsx"
    wb.save(src)
    out = tmp_path / "n_out.xlsx"
    ex.excel_clean(src, out, normalize_numbers=True)
    grid = _grid(out)
    assert grid[1][0] == "00123"  # 前导零编号保持文本
    assert grid[1][1] == pytest.approx(0.125)
    assert grid[1][2] == 13800138000
    assert grid[1][3] == -1200
    ws = load_workbook(str(out)).worksheets[0]
    assert "0.0%" in ws["B2"].number_format


def test_excel_summary_end_to_end(samples, tmp_path):
    merged = tmp_path / "m.xlsx"
    cleaned = tmp_path / "c.xlsx"
    ex.excel_merge([samples / "多部门月报_A.xlsx", samples / "多部门月报_B.xlsx", samples / "客户回款_C.csv"], merged)
    ex.excel_clean(merged, cleaned, dedupe_keys=["记录编号"], normalize_dates=True, normalize_numbers=True)
    out = tmp_path / "汇总.xlsx"
    res = ex.excel_summary([cleaned], out, group_by="部门",
                           metrics=["收入:sum", "支出:sum", "工时:avg", "项目:count"])
    assert res["groups"] == 5
    assert res["source_rows"] == 17
    assert [m["label"] for m in res["metrics"]] == ["收入合计", "支出合计", "工时平均", "项目计数"]
    wb = load_workbook(str(out))
    ws = wb["分组汇总"]
    assert "分组汇总" in ws["A1"].value and ws["A1"].font.bold
    header = [c.value for c in ws[2]]
    assert header == ["部门", "收入合计", "支出合计", "工时平均", "项目计数", "记录数"]
    data = {}
    for row in ws.iter_rows(min_row=3, max_row=7, values_only=True):
        data[row[0]] = row
    assert data["产品部"][1:5] == (360000, 133000, 247.5, 4)
    assert data["研发部"][1:3] == (311000, 102000)
    total = list(ws[8])
    total = [c.value for c in total]
    assert total[0] == "合计"
    assert total[1:4] == [898000, 352500, 170.35]
    assert total[4] == 17 and total[5] == 17
    assert ws["A2"].fill.fgColor.rgb.endswith("1B4332")
    assert ws["A8"].font.bold
    assert ws.freeze_panes == "A3"
    assert wb.sheetnames == ["分组汇总", "指标说明"]
    assert ws.column_dimensions["A"].width >= 10


def test_excel_summary_auto_metrics_and_errors(samples, tmp_path):
    out = tmp_path / "auto.xlsx"
    res = ex.excel_summary([samples / "员工名单.xlsx"], out, group_by="部门")
    assert res["groups"] == 5
    assert any(m["column"] == "月薪" and m["agg"] == "sum" for m in res["metrics"])
    with pytest.raises(ValidationError) as ei:
        ex.excel_summary([samples / "员工名单.xlsx"], out, group_by="不存在")
    assert ei.value.code == "column_not_found"
    with pytest.raises(ValidationError) as ei2:
        ex.excel_summary([samples / "员工名单.xlsx"], out, group_by="部门", metrics=["月薪:median"])
    assert ei2.value.code == "invalid_metrics"
    with pytest.raises(ValidationError):
        ex.excel_summary([samples / "员工名单.xlsx"], out, group_by="")
    # 字典形式指标 + label
    res2 = ex.excel_summary([samples / "员工名单.xlsx"], out, group_by="部门",
                            metrics=[{"column": "月薪", "agg": "max", "label": "最高月薪"}])
    assert res2["metrics"][0]["label"] == "最高月薪"
    ws = load_workbook(str(out))["分组汇总"]
    assert ws["B2"].value == "最高月薪"
