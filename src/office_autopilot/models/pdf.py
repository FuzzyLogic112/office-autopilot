from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field


class PdfMergeParams(BaseModel):
    output_name: str = "merged.pdf"
    password: str = ""


class PdfSplitParams(BaseModel):
    mode: Literal["single", "ranges", "chunks"] = "single"
    ranges: str = ""
    chunk_size: int | None = Field(default=None, ge=1)
    password: str = ""


class PdfWatermarkParams(BaseModel):
    text: str = Field(min_length=1, max_length=200)
    font_size: float = Field(default=48, ge=8, le=300)
    opacity: float = Field(default=0.15, gt=0, le=1)
    angle: float = Field(default=45, ge=-90, le=90)
    color: str = "#6B6A63"
    password: str = ""


class PdfEncryptParams(BaseModel):
    password: str = Field(min_length=1)
    owner_password: str = ""
    algorithm: str = "AES-256"


class PdfDecryptParams(BaseModel):
    password: str = ""


class PdfExtractTextParams(BaseModel):
    format: Literal["txt", "md", "both"] = "txt"
    password: str = ""


class PdfExtractTablesParams(BaseModel):
    mode: Literal["per_table", "merged"] = "per_table"
    password: str = ""


class PdfInspectParams(BaseModel):
    password: str = ""
