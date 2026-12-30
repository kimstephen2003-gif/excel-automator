"""Pure data-profiling logic for excel-automator (Phase 4).

No file I/O, OS, CLI, email, or COM side effects are allowed in this module.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from typing import Any

import pandas as pd

OVERVIEW_COLUMNS = ["key", "value"]
COLUMN_STATS_COLUMNS = [
    "column",
    "non_null_count",
    "blank_count",
    "blank_pct",
    "unique_count",
    "inferred_kind",
]
OUTLIER_COLUMNS = [
    "row_index",
    "column",
    "value",
    "lower_bound",
    "upper_bound",
]
STATUS_COUNT_COLUMNS = ["status", "count"]


@dataclass
class ProfileResult:
    """Container for the profiling outputs of a dataframe."""

    overview: pd.DataFrame
    column_stats: pd.DataFrame
    outliers: pd.DataFrame
    status_counts: pd.DataFrame
    metrics: dict[str, Any]


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _count_blank_cells(df: pd.DataFrame) -> int:
    total = 0
    for column in df.columns:
        total += int(df[column].isna().sum())
    return total


def _infer_kind(series: pd.Series) -> str:
    if len(series) == 0:
        return "string"
    try:
        if pd.api.types.is_numeric_dtype(series):
            return "numeric"
    except (TypeError, ValueError):
        pass
    non_null = series.dropna()
    if len(non_null) > 0:
        sample = non_null.iloc[:1].tolist()[0]
        if isinstance(sample, (datetime, date, pd.Timestamp)):
            return "date"
    return "string"


def _duplicate_row_count(df: pd.DataFrame) -> int:
    if len(df) == 0:
        return 0
    return int(df.duplicated(keep="first").sum())


def _build_overview(df: pd.DataFrame, amount_cols: list[str] | None) -> pd.DataFrame:
    rows: list[tuple[str, Any]] = [
        ("row_count", int(len(df))),
        ("column_count", int(len(df.columns))),
        ("duplicate_row_count", _duplicate_row_count(df)),
        ("total_blank_cells", _count_blank_cells(df)),
    ]
    total_cells = int(len(df)) * int(len(df.columns))
    blank_cells = _count_blank_cells(df)
    if total_cells > 0:
        blank_pct = round((blank_cells / total_cells) * 100.0, 2)
    else:
        blank_pct = 0.0
    rows.append(("blank_cell_pct", blank_pct))

    for column in amount_cols or []:
        if column not in df.columns:
            continue
        series = df[column]
        if not pd.api.types.is_numeric_dtype(series):
            continue
        values = series.dropna()
        if len(values) == 0:
            continue
        rows.append((f"sum_{column}", float(values.sum())))
        rows.append((f"mean_{column}", float(values.mean())))

    return pd.DataFrame(rows, columns=OVERVIEW_COLUMNS)


def _build_column_stats(df: pd.DataFrame) -> pd.DataFrame:
    rows: list[tuple[Any, ...]] = []
    for column in df.columns:
        series = df[column]
        total = int(len(series))
        blank = int(series.isna().sum())
        if total > 0:
            blank_pct = round((blank / total) * 100.0, 2)
        else:
            blank_pct = 0.0
        unique_count = int(series.nunique(dropna=True))
        rows.append(
            (
                column,
                total - blank,
                blank,
                blank_pct,
                unique_count,
                _infer_kind(series),
            )
        )
    return pd.DataFrame(rows, columns=COLUMN_STATS_COLUMNS)


def _build_outliers(df: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for column in df.columns:
        series = df[column]
        if not pd.api.types.is_numeric_dtype(series):
            continue
        values = series.dropna()
        if len(values) < 4:
            continue
        q1 = float(values.quantile(0.25))
        q3 = float(values.quantile(0.75))
        iqr = q3 - q1
        lower_bound = q1 - 1.5 * iqr
        upper_bound = q3 + 1.5 * iqr
        for position in range(len(df)):
            value = df.iat[position, df.columns.get_loc(column)]
            if pd.isna(value):
                continue
            if value < lower_bound or value > upper_bound:
                rows.append(
                    {
                        "row_index": int(position),
                        "column": column,
                        "value": float(value),
                        "lower_bound": lower_bound,
                        "upper_bound": upper_bound,
                    }
                )
    if not rows:
        return pd.DataFrame(columns=OUTLIER_COLUMNS)
    return pd.DataFrame(rows, columns=OUTLIER_COLUMNS)


def _build_status_counts(df: pd.DataFrame, status_col: str) -> pd.DataFrame:
    if status_col not in df.columns:
        return pd.DataFrame(columns=STATUS_COUNT_COLUMNS)
    counts = df[status_col].value_counts()
    frame = counts.rename("count").reset_index()
    frame.columns = STATUS_COUNT_COLUMNS
    return frame


def profile_dataframe(
    df: pd.DataFrame,
    *,
    status_col: str = "status",
    amount_cols: list[str] | None = None,
) -> ProfileResult:
    """Profile ``df`` without mutating it."""
    if df is None:
        df = pd.DataFrame()
    overview = _build_overview(df, amount_cols)
    column_stats = _build_column_stats(df)
    outliers = _build_outliers(df)
    status_counts = _build_status_counts(df, status_col)

    metrics: dict[str, Any] = {}
    for _, row in overview.iterrows():
        metrics[str(row["key"])] = row["value"]
    metrics["status_col"] = status_col
    if amount_cols is not None:
        metrics["amount_cols"] = list(amount_cols)

    return ProfileResult(
        overview=overview,
        column_stats=column_stats,
        outliers=outliers,
        status_counts=status_counts,
        metrics=metrics,
    )
