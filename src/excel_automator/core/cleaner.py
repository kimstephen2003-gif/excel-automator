"""Pure data-cleaning logic for excel-automator (Phase 2A).

No file I/O, OS, CLI, email, or COM side effects are allowed in this module.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from typing import Any

import pandas as pd

from ..config_models import CleaningConfig

REVIEW_COLUMNS = [
    "row_index",
    "column",
    "issue_type",
    "original_value",
    "suggested_value",
    "details",
]

_INVISIBLE_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
_WHITESPACE_RE = re.compile(r"\s+")
_PHONE_FORMATTING_RE = re.compile(r"[\s\-.()]")
_CURRENCY_LABEL_RE = re.compile(r"(?i)\b(?:kes|ksh|usd|eur|gbp)\b")
_NUMBER_RE = re.compile(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)")

_DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%d %b %Y",
    "%d %B %Y",
    "%m/%d/%Y",
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%d/%m/%Y %H:%M:%S",
    "%d-%m-%Y %H:%M:%S",
    "%m/%d/%Y %H:%M:%S",
)


@dataclass
class CleanResult:
    df: pd.DataFrame
    review_issues: pd.DataFrame
    metrics: dict[str, int]


def _strip_invisible(value: str) -> str:
    return _INVISIBLE_RE.sub("", value).replace("\u00a0", " ")


def _normalize_whitespace(value: str) -> str:
    cleaned = _strip_invisible(value).strip()
    return _WHITESPACE_RE.sub(" ", cleaned)


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return _strip_invisible(value).strip() == ""
    try:
        result = pd.isna(value)
    except (TypeError, ValueError):
        return False
    try:
        return bool(result)
    except (TypeError, ValueError):
        return False


def _to_value_list(df: pd.DataFrame, column: Any) -> list[Any]:
    return df[column].tolist()


def _assign_column(
    df: pd.DataFrame, column: Any, values: list[Any], *, dtype: Any = None
) -> None:
    series = pd.Series(values, index=df.index)
    if dtype is not None:
        series = series.astype(dtype)
    df[column] = series


def _clean_whitespace(df: pd.DataFrame) -> int:
    changed_cells = 0
    for column in df.columns:
        original_values = _to_value_list(df, column)
        new_values: list[Any] = []
        column_changed = False
        for value in original_values:
            if isinstance(value, str):
                cleaned = _normalize_whitespace(value)
                if cleaned != value:
                    changed_cells += 1
                    column_changed = True
                new_values.append(cleaned if cleaned != "" else None)
            else:
                new_values.append(value)
        if column_changed:
            _assign_column(df, column, new_values)
    return changed_cells


def _blank_row_mask(df: pd.DataFrame) -> pd.Series:
    if len(df) == 0:
        return pd.Series(False, index=df.index, dtype=bool)
    return df.apply(lambda row: all(_is_blank(value) for value in row), axis=1)


def _drop_blank_rows(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    mask = _blank_row_mask(df)
    removed = int(mask.sum())
    if removed:
        df = df.loc[~mask].copy()
    return df, removed


def _drop_blank_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    if len(df) == 0:
        return df, 0
    blank_columns = [
        column
        for column in df.columns
        if all(_is_blank(value) for value in _to_value_list(df, column))
    ]
    if blank_columns:
        df = df.drop(columns=blank_columns)
    return df, len(blank_columns)


def _apply_casing(df: pd.DataFrame, casing: dict[str, str]) -> int:
    changed_cells = 0
    for column, action in casing.items():
        if column not in df.columns:
            continue
        original_values = _to_value_list(df, column)
        new_values: list[Any] = []
        column_changed = False
        for value in original_values:
            if isinstance(value, str) and not _is_blank(value):
                if action == "title":
                    transformed = value.title()
                elif action == "lower":
                    transformed = value.lower()
                elif action == "upper":
                    transformed = value.upper()
                else:
                    transformed = value
                if transformed != value:
                    changed_cells += 1
                    column_changed = True
                new_values.append(transformed)
            else:
                new_values.append(value)
        if column_changed:
            _assign_column(df, column, new_values)
    return changed_cells


def _parse_date_value(value: Any, output_format: str) -> str | None:
    if _is_blank(value):
        return None
    if isinstance(value, (datetime, date, pd.Timestamp)):
        return value.strftime(output_format)
    if isinstance(value, str):
        text = _strip_invisible(value).strip()
        if text == "":
            return None
        for candidate_format in _DATE_FORMATS:
            try:
                parsed = datetime.strptime(text, candidate_format)
            except ValueError:
                continue
            return parsed.strftime(output_format)
        return None
    return None


def _clean_dates(
    df: pd.DataFrame,
    columns: list[str],
    output_format: str,
    issues: list[dict[str, Any]],
) -> tuple[int, int]:
    parsed_count = 0
    flagged_count = 0
    for column in columns:
        if column not in df.columns:
            continue
        original_values = _to_value_list(df, column)
        new_values: list[Any] = []
        raw_values: list[Any] = [None] * len(original_values)
        column_has_error = False
        for position, value in enumerate(original_values):
            if _is_blank(value):
                new_values.append(None)
                continue
            parsed = _parse_date_value(value, output_format)
            if parsed is None:
                flagged_count += 1
                column_has_error = True
                raw_values[position] = value
                new_values.append(None)
                issues.append(
                    {
                        "row_index": df.index[position],
                        "column": column,
                        "issue_type": "invalid_date",
                        "original_value": value,
                        "suggested_value": None,
                        "details": (
                            f"Could not parse date value {value!r} in column "
                            f"{column!r}; left blank for review."
                        ),
                    }
                )
            else:
                parsed_count += 1
                new_values.append(parsed)
        _assign_column(df, column, new_values)
        if column_has_error:
            df[f"_raw_{column}"] = pd.Series(
                raw_values, index=df.index, dtype=object
            )
    return parsed_count, flagged_count


def _parse_currency_value(value: Any) -> tuple[bool, float | None]:
    if isinstance(value, bool):
        return False, None
    if isinstance(value, (int, float)):
        if pd.isna(value):
            return True, None
        return True, float(value)
    if not isinstance(value, str):
        return False, None

    text = _strip_invisible(value).strip()
    text = _CURRENCY_LABEL_RE.sub("", text)
    for symbol in ("$", "\u20ac", "\u00a3"):
        text = text.replace(symbol, "")
    text = text.strip()
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    text = (
        text.replace("\u00a0", "")
        .replace(",", "")
        .replace(" ", "")
        .replace("\t", "")
    )
    if text == "" or not _NUMBER_RE.fullmatch(text):
        return False, None
    amount = float(text)
    if negative:
        amount = -amount
    return True, amount


def _clean_currency(
    df: pd.DataFrame, columns: list[str], issues: list[dict[str, Any]]
) -> tuple[int, int]:
    parsed_count = 0
    flagged_count = 0
    for column in columns:
        if column not in df.columns:
            continue
        original_values = _to_value_list(df, column)
        new_values: list[Any] = []
        raw_values: list[Any] = [None] * len(original_values)
        column_has_error = False
        for position, value in enumerate(original_values):
            if _is_blank(value):
                new_values.append(None)
                continue
            ok, amount = _parse_currency_value(value)
            if not ok:
                flagged_count += 1
                column_has_error = True
                raw_values[position] = value
                new_values.append(None)
                issues.append(
                    {
                        "row_index": df.index[position],
                        "column": column,
                        "issue_type": "invalid_currency",
                        "original_value": value,
                        "suggested_value": None,
                        "details": (
                            f"Could not parse currency value {value!r} in column "
                            f"{column!r}; left blank for review."
                        ),
                    }
                )
            else:
                parsed_count += 1
                new_values.append(amount)
        _assign_column(df, column, new_values)
        if column_has_error:
            df[f"_raw_{column}"] = pd.Series(
                raw_values, index=df.index, dtype=object
            )
    return parsed_count, flagged_count


def _normalize_phone_value(value: Any, default_country_code: str) -> str | None:
    country_code = default_country_code.strip()
    if not country_code.startswith("+"):
        country_code = "+" + country_code.lstrip("+")
    country_digits = country_code[1:]
    if not country_digits.isdigit():
        return None

    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        digits = str(value)
        has_plus = False
    elif isinstance(value, float):
        if pd.isna(value):
            return None
        if not float(value).is_integer():
            return None
        digits = str(int(value))
        has_plus = False
    elif isinstance(value, str):
        text = _strip_invisible(value).strip()
        has_plus = text.startswith("+")
        cleaned = _PHONE_FORMATTING_RE.sub("", text)
        if has_plus:
            if not cleaned.startswith("+"):
                return None
            digits = cleaned[1:]
        else:
            digits = cleaned
    else:
        return None

    if not digits or not digits.isdigit():
        return None

    if country_digits == "254":
        if has_plus:
            if (
                len(digits) == 12
                and digits.startswith("254")
                and digits[3] in {"7", "1"}
            ):
                return country_code + digits[3:]
            return None
        if len(digits) == 10 and digits[0] == "0" and digits[1] in {"7", "1"}:
            return country_code + digits[1:]
        if (
            len(digits) == 12
            and digits.startswith("254")
            and digits[3] in {"7", "1"}
        ):
            return country_code + digits[3:]
        if len(digits) == 9 and digits[0] in {"7", "1"}:
            return country_code + digits
        return None

    if has_plus:
        if digits.startswith(country_digits) and 8 <= len(digits) <= 15:
            return "+" + digits
        return None
    if digits.startswith(country_digits) and 8 <= len(digits) <= 15:
        return "+" + digits
    if digits.startswith("0") and 7 <= len(digits) <= 15:
        return country_code + digits[1:]
    if 7 <= len(digits) <= 12:
        return country_code + digits
    return None


def _clean_phones(
    df: pd.DataFrame,
    columns: list[str],
    default_country_code: str,
    issues: list[dict[str, Any]],
) -> tuple[int, int]:
    normalized_count = 0
    flagged_count = 0
    for column in columns:
        if column not in df.columns:
            continue
        original_values = _to_value_list(df, column)
        new_values: list[Any] = []
        raw_values: list[Any] = [None] * len(original_values)
        column_has_error = False
        for position, value in enumerate(original_values):
            if _is_blank(value):
                new_values.append(None)
                continue
            normalized = _normalize_phone_value(value, default_country_code)
            if normalized is None:
                flagged_count += 1
                column_has_error = True
                raw_values[position] = value
                new_values.append(None)
                issues.append(
                    {
                        "row_index": df.index[position],
                        "column": column,
                        "issue_type": "invalid_phone",
                        "original_value": value,
                        "suggested_value": None,
                        "details": (
                            f"Could not normalize phone value {value!r} in column "
                            f"{column!r}; left blank for review."
                        ),
                    }
                )
            else:
                normalized_count += 1
                new_values.append(normalized)
        _assign_column(df, column, new_values)
        if column_has_error:
            df[f"_raw_{column}"] = pd.Series(
                raw_values, index=df.index, dtype=object
            )
    return normalized_count, flagged_count


def clean_dataframe(df: pd.DataFrame, config: CleaningConfig) -> CleanResult:
    """Clean a dataframe according to ``config`` without mutating the caller's input."""
    working = df.copy()
    issues: list[dict[str, Any]] = []

    rows_in = int(len(working))
    whitespace_cells_cleaned = 0
    if config.trim_whitespace:
        whitespace_cells_cleaned = _clean_whitespace(working)

    blank_rows_removed = 0
    if config.drop_blank_rows:
        working, blank_rows_removed = _drop_blank_rows(working)

    blank_cols_removed = 0
    if config.drop_blank_columns:
        working, blank_cols_removed = _drop_blank_columns(working)

    working = working.reset_index(drop=True)

    casing_cells_changed = 0
    if config.casing:
        casing_cells_changed = _apply_casing(working, config.casing)

    dates_parsed = 0
    dates_flagged = 0
    if config.dates.columns:
        dates_parsed, dates_flagged = _clean_dates(
            working,
            config.dates.columns,
            config.dates.python_strftime(),
            issues,
        )

    currency_parsed = 0
    currency_flagged = 0
    if config.currency_columns:
        currency_parsed, currency_flagged = _clean_currency(
            working, config.currency_columns, issues
        )

    phones_normalized = 0
    phones_flagged = 0
    if config.phones.columns:
        phones_normalized, phones_flagged = _clean_phones(
            working,
            config.phones.columns,
            config.phones.default_country_code,
            issues,
        )

    review_issues = pd.DataFrame(issues, columns=REVIEW_COLUMNS)

    metrics = {
        "rows_in": rows_in,
        "rows_out": int(len(working)),
        "blank_rows_removed": int(blank_rows_removed),
        "blank_cols_removed": int(blank_cols_removed),
        "whitespace_cells_cleaned": int(whitespace_cells_cleaned),
        "casing_cells_changed": int(casing_cells_changed),
        "dates_parsed": int(dates_parsed),
        "dates_flagged": int(dates_flagged),
        "currency_parsed": int(currency_parsed),
        "currency_flagged": int(currency_flagged),
        "phones_normalized": int(phones_normalized),
        "phones_flagged": int(phones_flagged),
    }
    return CleanResult(df=working, review_issues=review_issues, metrics=metrics)
