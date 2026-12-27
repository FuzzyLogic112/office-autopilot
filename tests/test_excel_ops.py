from __future__ import annotations

import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

from office_autopilot.core.excel_ops import (
    aggregate_excel,
    clean_excel,
    diff_excels,
    merge_excels,
    preview_excel,
    split_excel,
)
from office_autopilot.core.sandbox import RunSandbox
from office_autopilot.models.excel import (
    AggregationSpec,
    ExcelAggregateParams,
    ExcelCleanParams,
    ExcelDiffParams,
    ExcelMergeParams,
    ExcelSplitParams,
)


def _write_xlsx(path: Path, rows: list[list], sheet_name: str = "Sheet1", style_header_row: int | None = None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    for r in rows:
        ws.append(r)
    if style_header_row is not None:
        fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        font = Font(name="Microsoft YaHei", size=12, bold=True, color="FFFFFF")
        for cell in ws[style_header_row]:
            cell.fill = fill
            cell.font = font
    wb.save(path)
    return path


def test_merge_excels_union_disambiguates_duplicate_columns_and_skips_corrupt_file(tmp_path: Path):
    f1 = _write_xlsx(
        tmp_path / "dept_a.xlsx",
        [
            ["部门报表标题行"],
            ["姓名", "部门", "备注", "备注"],
            ["张三", "研发部", "主责", "无"],
            [None, None, None, None],
        ],
    )
    f2 = _write_xlsx(
        tmp_path / "dept_b.xlsx",
        [
            ["部门报表标题行"],
            ["姓名", "部门", "销售额"],
            ["李四", "市场部", 5000],
        ],
    )
    corrupt = tmp_path / "broken.xlsx"
    corrupt.write_bytes(b"NOT_A_VALID_ZIP_XLSX")

    sb = RunSandbox.create(tmp_path / "runs", "excel.merge")
    report = merge_excels(
        [f1, f2, corrupt],
        ExcelMergeParams(header_row=2, align="union", add_source_cols=True),
        sb,
    )

    assert report.status == "partial_success"
    assert report.primary_output is not None
    assert any(w.code == "DUPLICATE_COLUMN" for w in report.warnings)
    assert any(fr.input_name == "broken.xlsx" and fr.status == "failed" for fr in report.files)

    wb = openpyxl.load_workbook(report.primary_output)
    ws = wb.active
    headers = [c.value for c in ws[1]]
    assert "备注" in headers
    assert "备注_2" in headers
    assert "销售额" in headers
    assert "_来源文件" in headers
    assert "_来源工作表" in headers
    assert ws.max_row == 3  # 1 header + 2 non-empty data rows


def test_split_excel_preserves_header_style_and_sanitizes_filenames(tmp_path: Path):
    src = _write_xlsx(
        tmp_path / "all.xlsx",
        [
            ["姓名", "部门", "绩效"],
            ["张三", "研发/一组", 95],
            ["李四", "财务*部", 88],
            ["王五", None, 77],
        ],
        style_header_row=1,
    )
    sb = RunSandbox.create(tmp_path / "runs", "excel.split")
    report = split_excel(src, ExcelSplitParams(split_column="部门"), sb)

    assert report.status == "success"
    out_names = {Path(p).name for p in report.outputs}
    assert "研发_一组.xlsx" in out_names
    assert "财务_部.xlsx" in out_names
    assert "未分类.xlsx" in out_names
    assert "split_summary.xlsx" in out_names
    assert "all_split.zip" in out_names

    split_wb = openpyxl.load_workbook(sb.outputs_dir / "研发_一组.xlsx")
    split_ws = split_wb.active
    assert split_ws["A1"].font.bold is True
    assert split_ws["A1"].fill.start_color.rgb.endswith("1F4E79")
    assert split_ws.max_row == 2

    with zipfile.ZipFile(sb.outputs_dir / "all_split.zip", "r") as zf:
        assert "研发_一组.xlsx" in zf.namelist()


def test_clean_excel_keeps_or_drops_invalid_rows_and_reports_anomalies(tmp_path: Path):
    src = _write_xlsx(
        tmp_path / "dirty.xlsx",
        [
            ["工号", "姓名", "入职日期", "薪资"],
            ["E001", "  张三  ", "2026/05/01", "¥12,500.50"],
            ["E001", "张三", "2026-05-01", "12500.5"],  # duplicate ID
            ["E002", "李四", "无效日期", "8,000"],  # bad date
            ["E003", "", "2026-06-01", "9000"],  # missing required name
        ],
    )

    # Mode 1: keep invalid rows (default)
    sb_keep = RunSandbox.create(tmp_path / "runs1", "excel.clean")
    rep_keep = clean_excel(
        src,
        ExcelCleanParams(
            trim_whitespace=True,
            dedup_columns=["工号"],
            date_columns=["入职日期"],
            numeric_columns=["薪资"],
            required_columns=["姓名"],
            drop_invalid_rows=False,
        ),
        sb_keep,
    )
    assert rep_keep.status == "success"
    assert rep_keep.metrics["anomaly_count"] == 2
    wb_keep = openpyxl.load_workbook(rep_keep.primary_output)
    assert wb_keep.sheetnames == ["清洗后数据", "校验异常行"]
    ws_clean = wb_keep["清洗后数据"]
    assert ws_clean.max_row == 4  # 1 header + 3 deduped rows (including invalid)
    assert ws_clean["B2"].value == "张三"
    assert ws_clean["C2"].value == "2026-05-01"
    assert abs(float(ws_clean["D2"].value) - 12500.5) < 1e-6
    assert ws_clean["C3"].value == "无效日期"  # unparseable kept raw, not silently wiped
    ws_err = wb_keep["校验异常行"]
    assert ws_err.max_row == 3  # header + 2 anomalies

    # Mode 2: drop invalid rows
    sb_drop = RunSandbox.create(tmp_path / "runs2", "excel.clean")
    rep_drop = clean_excel(
        src,
        ExcelCleanParams(
            trim_whitespace=True,
            dedup_columns=["工号"],
            date_columns=["入职日期"],
            numeric_columns=["薪资"],
            required_columns=["姓名"],
            drop_invalid_rows=True,
        ),
        sb_drop,
    )
    wb_drop = openpyxl.load_workbook(rep_drop.primary_output)
    assert wb_drop["清洗后数据"].max_row == 2  # header + 1 valid row (E001)
    assert wb_drop["校验异常行"].max_row == 3


def test_clean_refuses_partial_keys_and_missing_required_columns(tmp_path: Path):
    src = _write_xlsx(tmp_path / "roster.xlsx", [["团队", "姓名"], ["A", "张三"], ["A", "李四"]])
    for params in (
        ExcelCleanParams(dedup_columns=["团队", "工号"]),
        ExcelCleanParams(required_columns=["姓名", "工号"], drop_invalid_rows=True),
        ExcelCleanParams(keep_columns=["团队"], dedup_columns=["团队", "姓名"]),
    ):
        sb = RunSandbox.create(tmp_path / "runs", "excel.clean")
        report = clean_excel(src, params, sb)
        assert report.status == "failed"
        assert any(w.code == "MISSING_COLUMN" for w in report.warnings)
        assert not report.outputs and not list(sb.outputs_dir.iterdir())


def test_clean_allows_original_and_renamed_key_references(tmp_path: Path):
    src = _write_xlsx(tmp_path / "roster.xlsx", [["团队", "姓名"], ["A", "张三"], ["A", "李四"], ["A", "张三"]])
    sb = RunSandbox.create(tmp_path / "runs", "excel.clean")
    params = ExcelCleanParams(rename_columns={"姓名": "员工"}, dedup_columns=["团队", "姓名"],
                              required_columns=["员工"], date_columns=["日期"])
    report = clean_excel(src, params, sb)
    assert report.status == "success"
    assert report.metrics["removed_duplicates"] == 1
    assert any(w.code == "MISSING_COLUMN" for w in report.warnings)
    assert list(openpyxl.load_workbook(report.primary_output).active.values) == [
        ("团队", "员工"), ("A", "张三"), ("A", "李四")
    ]


def test_diff_excels_highlights_changes_and_rejects_duplicate_keys(tmp_path: Path):
    old_f = _write_xlsx(
        tmp_path / "old.xlsx",
        [
            ["编号", "姓名", "金额"],
            ["001", "张三", 100.0],
            ["002", "李四", 200.0],
            ["003", "王五", 300.0],
        ],
    )
    new_f = _write_xlsx(
        tmp_path / "new.xlsx",
        [
            ["编号", "姓名", "金额"],
            ["001", "张三", 100.0000000001],  # within tolerance -> unchanged
            ["002", "李四", 250.0],  # modified
            ["004", "赵六", 400.0],  # added (003 deleted)
        ],
    )
    sb = RunSandbox.create(tmp_path / "runs", "excel.diff")
    report = diff_excels(old_f, new_f, ExcelDiffParams(key_columns=["编号"]), sb)
    assert report.status == "success"
    assert report.metrics["added"] == 1
    assert report.metrics["modified"] == 1
    assert report.metrics["deleted"] == 1
    assert report.metrics["unchanged"] == 1

    wb = openpyxl.load_workbook(report.primary_output)
    assert wb.sheetnames == ["汇总统计", "全量对比视图", "字段变更明细", "仅新增与删除"]
    ws_full = wb["全量对比视图"]
    full_vals = [[cell.value for cell in row] for row in ws_full.iter_rows()]
    assert any("200" in str(cell) and "→" in str(cell) and "250" in str(cell) for row in full_vals for cell in row)

    # Duplicate key hard error
    dup_old = _write_xlsx(
        tmp_path / "dup.xlsx",
        [["编号", "姓名"], ["001", "A"], ["001", "B"]],
    )
    sb_dup = RunSandbox.create(tmp_path / "runs_dup", "excel.diff")
    rep_dup = diff_excels(dup_old, new_f, ExcelDiffParams(key_columns=["编号"]), sb_dup)
    assert rep_dup.status == "failed"
    assert "001" in (rep_dup.error or "")


def test_aggregate_excel_groups_with_total_row_and_chart_and_preview(tmp_path: Path):
    src = _write_xlsx(
        tmp_path / "sales.xlsx",
        [
            ["部门", "员工", "销售额", "完成率"],
            ["华东区", "张三", 1000, 0.9],
            ["华东区", "李四", 2000, 1.1],
            ["华北区", "王五", 1500, 1.0],
        ],
    )
    prev = preview_excel(src)
    assert prev["columns"] == ["部门", "员工", "销售额", "完成率"]
    assert prev["total_rows"] == 3

    sb = RunSandbox.create(tmp_path / "runs", "excel.aggregate")
    report = aggregate_excel(
        src,
        ExcelAggregateParams(
            group_by=["部门"],
            aggregations=[
                AggregationSpec(column="销售额", func="sum"),
                AggregationSpec(column="完成率", func="mean"),
            ],
            include_total_row=True,
            add_bar_chart=True,
        ),
        sb,
    )
    assert report.status == "success"
    wb = openpyxl.load_workbook(report.primary_output)
    ws = wb.active
    assert len(ws._charts) == 1
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0] == ("部门", "销售额_sum", "完成率_mean")
    assert rows[-1][0] == "总计"
    assert abs(float(rows[-1][1]) - 4500.0) < 1e-6
