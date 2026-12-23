from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field


class WordExtractTablesParams(BaseModel):
    mode: Literal["kv_form", "row_table"] = "kv_form"
    field_labels: list[str] = Field(default_factory=list)
    label_direction: Literal["right", "below"] = "right"
    table_index: int = Field(default=0, ge=0)
    required_fields: list[str] = Field(default_factory=list)
    output_name: str = "extracted_tables.xlsx"


class ReplaceRule(BaseModel):
    find: str = Field(min_length=1)
    replace: str = ""
    use_regex: bool = False
    case_sensitive: bool = True


class BatchReplaceParams(BaseModel):
    rules: list[ReplaceRule] = Field(min_length=1)
    dry_run: bool = False
    bundle_zip: bool = True


class MergeWordParams(BaseModel):
    page_break_between: bool = True
    output_name: str = "merged_word.docx"


class MergePptParams(BaseModel):
    output_name: str = "merged_ppt.pptx"


class ConvertParams(BaseModel):
    target_format: Literal["pdf", "docx", "xlsx", "pptx", "png", "long_png"] = "pdf"
    dpi: int = Field(default=200, ge=72, le=400)
    bundle_zip: bool = True
