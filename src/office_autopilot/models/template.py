from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class ImageColumnSpec(BaseModel):
    column: str
    width_mm: float = Field(default=40.0, gt=0)
    height_mm: float | None = Field(default=None, gt=0)


class WordRenderParams(BaseModel):
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    mode: Literal["per_row", "grouped"] = "per_row"
    group_column: str | None = None
    column_mapping: dict[str, str] = Field(default_factory=dict)
    extra_context: dict[str, Any] = Field(default_factory=dict)
    filename_pattern: str = "{_row_index}"
    empty_value_fallback: str = ""
    number_formats: dict[str, str] = Field(default_factory=dict)
    date_formats: dict[str, str] = Field(default_factory=dict)
    image_columns: list[ImageColumnSpec] = Field(default_factory=list)
    export_pdf: bool = False
    bundle_zip: bool = True


class TableBinding(BaseModel):
    slide_index: int = Field(ge=1)  # 1-based slide number
    shape_name_or_index: str | int = 0
    sheet_name: str | None = None
    include_header: bool = False
    max_rows: int | None = Field(default=None, ge=1)


class ChartBinding(BaseModel):
    target_type: Literal["native_chart", "placeholder_chart"] = "placeholder_chart"
    slide_index: int | None = Field(default=None, ge=1)
    shape_name_or_index: str | int | None = None
    placeholder_name: str | None = None
    sheet_name: str | None = None
    category_column: str
    series_columns: list[str] = Field(min_length=1)
    chart_type: Literal["bar", "line", "pie"] = "bar"
    title: str = ""


class PptRenderParams(BaseModel):
    sheet_name: str | None = None
    header_row: int = Field(default=1, ge=1)
    mode: Literal["per_row_files", "per_row_slides", "dashboard_refresh"] = "per_row_files"
    template_slide_index: int = Field(default=1, ge=1)
    column_mapping: dict[str, str] = Field(default_factory=dict)
    extra_context: dict[str, Any] = Field(default_factory=dict)
    filename_pattern: str = "{_row_index}"
    output_name: str = "generated_deck.pptx"
    empty_value_fallback: str = ""
    table_bindings: list[TableBinding] = Field(default_factory=list)
    chart_bindings: list[ChartBinding] = Field(default_factory=list)
    export_pdf: bool = False
    export_images: bool = False
    stitch_long_image: bool = False
    bundle_zip: bool = True
