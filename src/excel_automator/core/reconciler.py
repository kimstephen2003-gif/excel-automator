"""Pure reconciliation logic for excel-automator (Phase 3)."""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any

import pandas as pd

STATUS_MATCHED = "Matched"
STATUS_ONLY_IN_A = "Only_In_A"
STATUS_ONLY_IN_B = "Only_In_B"
STATUS_VALUE_MISMATCH = "Value_Mismatch"


@dataclass
class ReconcileResult:
    summary: pd.DataFrame
    side_by_side: pd.DataFrame
    value_mismatches: pd.DataFrame
    only_in_a: pd.DataFrame
    only_in_b: pd.DataFrame
    duplicate_or_blank_keys: pd.DataFrame
    metrics: dict[str, int]


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        result = pd.isna(value)
    except (TypeError, ValueError):
        return False
    try:
        return bool(result)
    except (TypeError, ValueError):
        return False


def _normalize_key_value(value: Any) -> str | None:
    if _is_blank(value):
        return None
    text = str(value).strip()
    if text == "":
        return None
    return text.lower()


def _record_key(record: dict[str, Any], key_columns: list[str]) -> tuple[str, ...] | None:
    values: list[str] = []
    for column in key_columns:
        normalized = _normalize_key_value(record.get(column))
        if normalized is None:
            return None
        values.append(normalized)
    return tuple(values)


def _parse_number(value: Any) -> float | None:
    if _is_blank(value):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and pd.isna(value):
            return None
        return float(value)
    if isinstance(value, str):
        text = str(value).strip()
        for symbol in ("$", "\u20ac", "\u00a3"):
            text = text.replace(symbol, "")
        text = text.replace(",", "").replace(" ", "")
        if not text:
            return None
        try:
            return float(text)
        except ValueError:
            return None
    return None


def _values_equal(value_a: Any, value_b: Any) -> bool:
    if _is_blank(value_a) and _is_blank(value_b):
        return True
    if _is_blank(value_a) or _is_blank(value_b):
        return False
    number_a = _parse_number(value_a)
    number_b = _parse_number(value_b)
    if number_a is not None and number_b is not None:
        return math.isclose(number_a, number_b, rel_tol=1e-9, abs_tol=1e-6)
    if isinstance(value_a, str) and isinstance(value_b, str):
        return value_a.strip().casefold() == value_b.strip().casefold()
    return value_a == value_b


def _extract_keys(
    records: list[dict[str, Any]], key_columns: list[str]
) -> tuple[list[tuple[int, tuple[str, ...], dict[str, Any]]], list[tuple[int, dict[str, Any]]]]:
    seen: set[tuple[str, ...]] = set()
    kept: list[tuple[int, tuple[str, ...], dict[str, Any]]] = []
    flagged: list[tuple[int, dict[str, Any]]] = []
    for position, record in enumerate(records):
        key = _record_key(record, key_columns)
        if key is None or key in seen:
            flagged.append((position, record))
        else:
            seen.add(key)
            kept.append((position, key, record))
    return kept, flagged


def reconcile_dataframes(
    df_a: pd.DataFrame,
    df_b: pd.DataFrame,
    *,
    key_columns: list[str],
    compare_columns: list[str] | None = None,
    label_a: str = "A",
    label_b: str = "B",
) -> ReconcileResult:
    """Reconcile two dataframes on normalized keys."""
    if not key_columns:
        raise ValueError("key_columns must not be empty")
    for column in key_columns:
        if column not in df_a.columns:
            raise ValueError(f"Column {column!r} missing from df_a")
        if column not in df_b.columns:
            raise ValueError(f"Column {column!r} missing from df_b")

    if compare_columns is None:
        compare_columns = [
            column
            for column in df_a.columns
            if column not in key_columns and column in df_b.columns
        ]

    records_a = df_a.to_dict(orient="records")
    records_b = df_b.to_dict(orient="records")

    kept_a, flagged_a = _extract_keys(records_a, key_columns)
    kept_b, flagged_b = _extract_keys(records_b, key_columns)

    map_a: dict[tuple[str, ...], dict[str, Any]] = {key: record for _, key, record in kept_a}
    map_b: dict[tuple[str, ...], dict[str, Any]] = {key: record for _, key, record in kept_b}

    all_keys = sorted(set(map_a) | set(map_b))

    side_rows: list[dict[str, Any]] = []
    mismatch_rows: list[dict[str, Any]] = []
    only_a_records: list[dict[str, Any]] = []
    only_b_records: list[dict[str, Any]] = []
    counts = {
        STATUS_MATCHED: 0,
        STATUS_ONLY_IN_A: 0,
        STATUS_ONLY_IN_B: 0,
        STATUS_VALUE_MISMATCH: 0,
    }

    for key in all_keys:
        record_a = map_a.get(key)
        record_b = map_b.get(key)
        changed_columns: list[str] = []

        if record_a is None:
            status = STATUS_ONLY_IN_B
            only_b_records.append(record_b)
        elif record_b is None:
            status = STATUS_ONLY_IN_A
            only_a_records.append(record_a)
        else:
            for column in compare_columns:
                value_a = record_a.get(column)
                value_b = record_b.get(column)
                if not _values_equal(value_a, value_b):
                    changed_columns.append(column)
                    mismatch_rows.append(
                        {
                            "key": " | ".join(key),
                            "column": column,
                            "value_a": value_a,
                            "value_b": value_b,
                        }
                    )
            status = STATUS_VALUE_MISMATCH if changed_columns else STATUS_MATCHED

        counts[status] += 1

        row: dict[str, Any] = {}
        for index, column in enumerate(key_columns):
            row[column] = key[index]
        row["match_status"] = status
        if status == STATUS_VALUE_MISMATCH:
            row["changed_columns"] = changed_columns
        elif status == STATUS_MATCHED:
            row["changed_columns"] = []
        else:
            row["changed_columns"] = list(compare_columns)

        for column in compare_columns:
            row[f"{column}_{label_a}"] = record_a.get(column) if record_a is not None else None
            row[f"{column}_{label_b}"] = record_b.get(column) if record_b is not None else None

        side_rows.append(row)

    total_keys = len(all_keys)

    summary_rows: list[dict[str, Any]] = []
    for status in (STATUS_MATCHED, STATUS_ONLY_IN_A, STATUS_ONLY_IN_B, STATUS_VALUE_MISMATCH):
        summary_rows.append({"status": status, "count": int(counts[status])})
    summary_rows.append({"status": "Total", "count": int(total_keys)})

    summary = pd.DataFrame(summary_rows, columns=["status", "count"])

    side_columns = [*key_columns, "match_status", "changed_columns"]
    side_columns.extend(f"{column}_{label_a}" for column in compare_columns)
    side_columns.extend(f"{column}_{label_b}" for column in compare_columns)
    side_by_side = pd.DataFrame(side_rows, columns=side_columns)

    value_mismatches = pd.DataFrame(
        mismatch_rows,
        columns=["key", "column", "value_a", "value_b"],
    )
    only_in_a = pd.DataFrame(only_a_records)
    only_in_b = pd.DataFrame(only_b_records)

    flagged_records: list[dict[str, Any]] = []
    for _, record in flagged_a:
        flagged_records.append(record)
    for _, record in flagged_b:
        flagged_records.append(record)
    duplicate_or_blank_keys = pd.DataFrame(flagged_records)

    metrics = {
        "total": int(total_keys),
        STATUS_MATCHED: int(counts[STATUS_MATCHED]),
        STATUS_ONLY_IN_A: int(counts[STATUS_ONLY_IN_A]),
        STATUS_ONLY_IN_B: int(counts[STATUS_ONLY_IN_B]),
        STATUS_VALUE_MISMATCH: int(counts[STATUS_VALUE_MISMATCH]),
        "duplicate_or_blank": int(len(flagged_a) + len(flagged_b)),
    }

    return ReconcileResult(
        summary=summary,
        side_by_side=side_by_side,
        value_mismatches=value_mismatches,
        only_in_a=only_in_a,
        only_in_b=only_in_b,
        duplicate_or_blank_keys=duplicate_or_blank_keys,
        metrics=metrics,
    )


def split_by_status(
    df: pd.DataFrame, *, column: str, values: list[str]
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Split rows into active and archive using trimmed case-insensitive matching."""
    if column not in df.columns or not values:
        return df.copy(), df.iloc[0:0].copy()

    lookup = {str(value).strip().casefold() for value in values}
    archive_mask = df[column].map(
        lambda value: (not _is_blank(value)) and str(value).strip().casefold() in lookup
    )
    active_df = df.loc[~archive_mask].copy()
    archive_df = df.loc[archive_mask].copy()
    return active_df, archive_df
