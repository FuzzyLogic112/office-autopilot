from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class RecipeInputSpec(BaseModel):
    type: Literal["file", "file_list", "string", "assets"] = "file"
    accept: list[str] = Field(default_factory=list)
    label: str = ""
    required: bool = True
    default: Any = None


class RecipeStepSpec(BaseModel):
    id: str = Field(min_length=1)
    action: str = Field(min_length=1)
    label: str = ""
    params: dict[str, Any] = Field(default_factory=dict)
    on_partial_success: Literal["stop", "continue"] = "stop"
    fail_on_anomalies: bool = False
    optional_if_no_libreoffice: bool = False


class RecipeSpec(BaseModel):
    version: str = "1.0"
    id: str = Field(min_length=1)
    name: str = Field(min_length=1)
    description: str = ""
    inputs: dict[str, RecipeInputSpec] = Field(default_factory=dict)
    steps: list[RecipeStepSpec] = Field(default_factory=list)


class PipelineRunRequest(BaseModel):
    recipe_id: str
    inputs: dict[str, Any] = Field(default_factory=dict)
