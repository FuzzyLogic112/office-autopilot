from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class BlueprintParams(BaseModel):
    blueprint: Any = None
    blueprint_text: str = ""
    blueprint_file: str | None = None
    theme: str = ""
    output_name: str = "presentation.pptx"


class ChartPptParams(BaseModel):
    sheet_name: str | None = None
    category_column: str = ""
    value_columns: list[str] = Field(default_factory=list)
    chart_type: Literal["column", "bar", "line", "pie"] = "column"
    aggregate: Literal["", "none", "sum", "avg", "count"] = ""
    title: str = ""
    subtitle: str | None = None
    theme: Literal["slate", "warm", "mono"] = "slate"
    output_name: str = "chart_deck.pptx"


class PptExtractOutlineParams(BaseModel):
    format: Literal["xlsx", "md", "both"] = "xlsx"
    output_name: str = "ppt_outline"
