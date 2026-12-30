"""Pydantic configuration models for excel-automator (Phase 2A)."""

from __future__ import annotations

from pathlib import Path
from typing import Literal

import yaml
from pydantic import BaseModel, ConfigDict, Field

CasingRule = Literal["title", "lower", "upper"]


class InputConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    path: str
    extensions: list[str]
    sheet_name: str | None = None
    header_row: int = 0
    protect_formulas: bool = True


class DatesConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    columns: list[str] = Field(default_factory=list)
    output_format: str = "YYYY-MM-DD"

    def python_strftime(self) -> str:
        """Convert friendly tokens (YYYY, MM, DD) into a strftime pattern."""
        return (
            self.output_format.replace("YYYY", "%Y")
            .replace("MM", "%m")
            .replace("DD", "%d")
        )


class PhonesConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    columns: list[str] = Field(default_factory=list)
    default_country_code: str = "+254"


class CleaningConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    trim_whitespace: bool = True
    drop_blank_rows: bool = True
    drop_blank_columns: bool = True
    casing: dict[str, CasingRule] = Field(default_factory=dict)
    dates: DatesConfig = Field(default_factory=DatesConfig)
    currency_columns: list[str] = Field(default_factory=list)
    phones: PhonesConfig = Field(default_factory=PhonesConfig)


class DedupConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    exact_keys: list[str] = Field(default_factory=list)
    keep: Literal["first", "last"] = "first"
    fuzzy_keys: list[str] = Field(default_factory=list)
    fuzzy_threshold: int = Field(default=88, ge=0, le=100)


class ArchiveByStatusConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    column: str
    values: list[str] = Field(default_factory=list)


class OutputConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    theme_config: str
    build_toc: bool = True
    export_json: bool = True
    pdf_engine: Literal["none", "reportlab", "excel-com"] = "reportlab"
    archive_by_status: ArchiveByStatusConfig | None = None


class NotifyConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    email_enabled: bool = False
    recipients: list[str] = Field(default_factory=list)


class CleanJobConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    job_name: str
    mode: Literal["clean"] = "clean"
    input: InputConfig
    cleaning: CleaningConfig
    dedup: DedupConfig
    output: OutputConfig
    notify: NotifyConfig = Field(default_factory=NotifyConfig)


class MergeJobConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    job_name: str = "merge_job"
    mode: Literal["merge"] = "merge"
    source_dir: str
    extensions: list[str] = Field(default_factory=lambda: [".xlsx", ".csv"])
    all_sheets: bool = False
    header_row: int = 0
    protect_formulas: bool = True
    alias_map: dict[str, str] = Field(default_factory=dict)
    drop_columns: list[str] = Field(default_factory=list)
    expected_columns: list[str] = Field(default_factory=list)


class ReconcileJobConfig(BaseModel):
    model_config = ConfigDict(extra="ignore")

    job_name: str = "reconcile_job"
    mode: Literal["reconcile"] = "reconcile"
    file_a: str
    file_b: str
    sheet_a: str | None = None
    sheet_b: str | None = None
    key_columns: list[str]
    compare_columns: list[str] | None = None
    protect_formulas: bool = True
    label_a: str = "A"
    label_b: str = "B"


def _load_yaml_mapping(path: str | Path) -> dict:
    config_path = Path(path)
    if not config_path.is_file():
        raise FileNotFoundError(f"Config file not found: {config_path}")

    try:
        raw_text = config_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ValueError(f"Could not read config file {config_path}: {exc}") from exc

    try:
        data = yaml.safe_load(raw_text)
    except yaml.YAMLError as exc:
        raise ValueError(f"Invalid YAML in config file {config_path}: {exc}") from exc

    if not isinstance(data, dict):
        raise ValueError(
            f"Config file {config_path} must contain a YAML mapping at the top level."
        )
    return data


def load_clean_config(path: str | Path) -> CleanJobConfig:
    """Load and validate a clean-job YAML configuration file."""
    data = _load_yaml_mapping(path)
    return CleanJobConfig.model_validate(data)


def load_merge_config(path: str | Path) -> MergeJobConfig:
    """Load and validate a merge-job YAML configuration file."""
    data = _load_yaml_mapping(path)
    return MergeJobConfig.model_validate(data)


def load_reconcile_config(path: str | Path) -> ReconcileJobConfig:
    """Load and validate a reconcile-job YAML configuration file."""
    data = _load_yaml_mapping(path)
    return ReconcileJobConfig.model_validate(data)
