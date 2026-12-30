"""Pure merge logic for excel-automator (Phase 3)."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

import pandas as pd

_SOURCE_FILE_COLUMN = "_source_file"
_SOURCE_SHEET_COLUMN = "_source_sheet"


@dataclass
class MergeResult:
    df: pd.DataFrame
    source_summary: pd.DataFrame
    unexpected_columns: list[str]
    metrics: dict[str, int]


def _normalize_label(value: Any) -> str:
    text = str(value).strip()
    return re.sub(r"\s+", " ", text)


def _build_alias_lookup(alias_map: dict[str, str]) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for alias, target in alias_map.items():
        lookup[_normalize_label(alias).casefold()] = target
    return lookup


def normalize_headers(df: pd.DataFrame, alias_map: dict[str, str] | None = None) -> list[str]:
    """Return new column labels after applying alias mapping."""
    alias_map = alias_map or {}
    lookup = _build_alias_lookup(alias_map)
    result: list[str] = []
    used: set[str] = set()
    for column in df.columns:
        label = _normalize_label(column)
        key = label.casefold()
        if key in lookup:
            target = lookup[key]
        else:
            target = label.casefold()
        if target in used:
            counter = 1
            while f"{target}_{counter}" in used:
                counter += 1
            target = f"{target}_{counter}"
        used.add(target)
        result.append(target)
    return result


def _stamp_source(df: pd.DataFrame, source_file: str, source_sheet: str) -> pd.DataFrame:
    df = df.copy()
    df[_SOURCE_FILE_COLUMN] = pd.Series(
        [source_file] * len(df), index=df.index, dtype=object
    )
    df[_SOURCE_SHEET_COLUMN] = pd.Series(
        [source_sheet] * len(df), index=df.index, dtype=object
    )
    return df


def merge_tables(
    tables: list[tuple[pd.DataFrame, str, str]],
    *,
    alias_map: dict[str, str] | None = None,
    drop_columns: list[str] | None = None,
    expected_columns: list[str] | None = None,
) -> MergeResult:
    """Merge tables after header normalization, dropping, and source stamping."""
    alias_map = alias_map or {}
    drop_columns = drop_columns or []
    expected_columns = expected_columns or []

    prepared: list[pd.DataFrame] = []
    source_rows: list[tuple[str, str, int, int]] = []

    for df, source_file, source_sheet in tables:
        df = df.copy()
        new_columns = normalize_headers(df, alias_map)
        if len(new_columns) != len(df.columns):
            raise ValueError("normalize_headers returned a different number of columns")
        df.columns = new_columns
        if drop_columns:
            to_drop = [column for column in drop_columns if column in df.columns]
            if to_drop:
                df = df.drop(columns=to_drop)
        df = _stamp_source(df, source_file, source_sheet)
        prepared.append(df)
        data_columns = [column for column in df.columns if column not in {_SOURCE_FILE_COLUMN, _SOURCE_SHEET_COLUMN}]
        source_rows.append((source_file, source_sheet, int(len(df)), int(len(data_columns))))

    if prepared:
        merged = pd.concat(prepared, ignore_index=True, sort=False)
    else:
        merged = pd.DataFrame()

    merged_columns = list(merged.columns)
    unexpected_columns: list[str] = []
    if expected_columns:
        for column in merged_columns:
            if column not in expected_columns and not column.startswith("_source_"):
                unexpected_columns.append(column)

    summary_rows = [
        {
            "source_file": source_file,
            "source_sheet": source_sheet,
            "rows_in": rows_in,
            "columns_mapped": columns_mapped,
        }
        for source_file, source_sheet, rows_in, columns_mapped in source_rows
    ]
    source_summary = pd.DataFrame(
        summary_rows,
        columns=["source_file", "source_sheet", "rows_in", "columns_mapped"],
    )
    if source_summary.empty:
        source_summary = pd.DataFrame(
            columns=["source_file", "source_sheet", "rows_in", "columns_mapped"]
        )

    total_rows = int(len(merged))
    total_columns = int(len(merged_columns))
    metrics = {
        "sources_merged": int(len(tables)),
        "total_rows": total_rows,
        "total_columns": total_columns,
        "unexpected_column_count": int(len(unexpected_columns)),
    }
    return MergeResult(
        df=merged,
        source_summary=source_summary,
        unexpected_columns=unexpected_columns,
        metrics=metrics,
    )
