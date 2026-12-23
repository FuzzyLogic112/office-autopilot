from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Literal

from pydantic import BaseModel, Field


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


class WarningItem(BaseModel):
    code: str
    message: str
    file: str | None = None
    row: int | None = None
    detail: dict[str, Any] = Field(default_factory=dict)


class FileResult(BaseModel):
    input_name: str
    status: Literal["success", "failed", "skipped"]
    output_path: str | None = None
    error: str | None = None
    meta: dict[str, Any] = Field(default_factory=dict)


class RunReport(BaseModel):
    run_id: str
    action: str
    status: Literal[
        "queued",
        "running",
        "success",
        "partial_success",
        "failed",
        "blocked_by_validation",
    ]
    created_at: str = Field(default_factory=utc_now_iso)
    finished_at: str | None = None
    duration_ms: int = 0
    params: dict[str, Any] = Field(default_factory=dict)
    primary_output: str | None = None
    outputs: list[str] = Field(default_factory=list)
    files: list[FileResult] = Field(default_factory=list)
    warnings: list[WarningItem] = Field(default_factory=list)
    metrics: dict[str, Any] = Field(default_factory=dict)
    step_reports: list[dict[str, Any]] = Field(default_factory=list)
    error: str | None = None


class PptTargetInventory(BaseModel):
    img_placeholders: list[str] = Field(default_factory=list)
    chart_placeholders: list[str] = Field(default_factory=list)
    native_tables: list[dict[str, Any]] = Field(default_factory=list)
    native_charts: list[dict[str, Any]] = Field(default_factory=list)


class PreflightResult(BaseModel):
    template_type: Literal["docx", "pptx"]
    sheet_names: list[str] = Field(default_factory=list)
    selected_sheet: str | None = None
    excel_columns: list[str] = Field(default_factory=list)
    sample_rows: list[dict[str, Any]] = Field(default_factory=list)
    template_vars: list[str] = Field(default_factory=list)
    matched_vars: list[str] = Field(default_factory=list)
    missing_vars: list[str] = Field(default_factory=list)
    suggested_mapping: dict[str, str] = Field(default_factory=dict)
    empty_cell_warnings: dict[str, list[int]] = Field(default_factory=dict)
    total_rows: int = 0
    estimated_outputs: int = 0
    preview_filenames: list[str] = Field(default_factory=list)
    ppt_targets: PptTargetInventory | None = None
