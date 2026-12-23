from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field


class ExcelMergeParams(BaseModel):
    sheet_mode: Literal["first", "all", "named"] = "first"
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    align: Literal["union", "intersection"] = "union"
    add_source_cols: bool = True
    output_name: str = "merged.xlsx"


class ExcelSplitParams(BaseModel):
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    split_column: str
    empty_group_name: str = "未分类"
    filename_pattern: str = "{group}.xlsx"
    bundle_zip: bool = True


class ExcelCleanParams(BaseModel):
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    trim_whitespace: bool = True
    dedup_columns: list[str] = Field(default_factory=list)
    dedup_keep: Literal["first", "last"] = "first"
    date_columns: list[str] = Field(default_factory=list)
    date_format: str = "%Y-%m-%d"
    numeric_columns: list[str] = Field(default_factory=list)
    required_columns: list[str] = Field(default_factory=list)
    drop_invalid_rows: bool = False
    normalize_dates: bool = False
    normalize_numbers: bool = False
    keep_columns: list[str] = Field(default_factory=list)
    rename_columns: dict[str, str] = Field(default_factory=dict)
    output_name: str = "cleaned.xlsx"


class ExcelDiffParams(BaseModel):
    old_sheet: str | None = None
    new_sheet: str | None = None
    header_row: int = Field(default=1, ge=1)
    key_columns: list[str] = Field(min_length=1)
    compare_columns: list[str] = Field(default_factory=list)
    ignore_whitespace: bool = True
    numeric_tolerance: float = Field(default=1e-9, ge=0.0)
    output_name: str = "diff_report.xlsx"


class AggregationSpec(BaseModel):
    column: str
    func: Literal["sum", "mean", "count", "min", "max"] = "sum"


class ExcelAggregateParams(BaseModel):
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    group_by: list[str] = Field(min_length=1)
    aggregations: list[AggregationSpec] = Field(min_length=1)
    sort_by: str | None = None
    descending: bool = True
    include_total_row: bool = True
    add_bar_chart: bool = False
    output_name: str = "aggregated.xlsx"
