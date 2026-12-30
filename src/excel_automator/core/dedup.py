"""Pure deduplication logic for excel-automator (Phase 2A)."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import pandas as pd
from rapidfuzz import fuzz

from ..config_models import DedupConfig


@dataclass
class DedupResult:
    df: pd.DataFrame
    exact_duplicates_removed: pd.DataFrame
    fuzzy_review: pd.DataFrame
    metrics: dict[str, int]


def _is_missing(value: Any) -> bool:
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
    if _is_missing(value):
        return None
    if isinstance(value, bool):
        return str(value).strip().lower()
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value)).strip().lower()
        return str(value).strip().lower()
    return str(value).strip().lower()


def _row_key(row_values: list[Any], key_positions: list[int]) -> tuple[str, ...] | None:
    parts: list[str] = []
    for position in key_positions:
        normalized = _normalize_key_value(row_values[position])
        if normalized is None:
            return None
        parts.append(normalized)
    return tuple(parts)


def _exact_dedup(
    df: pd.DataFrame, config: DedupConfig
) -> tuple[pd.DataFrame, pd.DataFrame, int]:
    if config.exact_keys:
        key_columns = [column for column in config.exact_keys if column in df.columns]
    else:
        key_columns = [
            column
            for column in df.columns
            if not str(column).startswith("_raw_")
        ]

    if not key_columns or len(df) == 0:
        empty_removed = df.iloc[0:0].copy()
        return df.reset_index(drop=True), empty_removed, 0

    columns = list(df.columns)
    key_positions = [columns.index(column) for column in key_columns]
    records = df.values.tolist()

    keys_by_position: list[tuple[str, ...] | None] = [
        _row_key(record, key_positions) for record in records
    ]

    groups: dict[tuple[str, ...], list[int]] = {}
    for position, key in enumerate(keys_by_position):
        if key is None:
            continue
        groups.setdefault(key, []).append(position)

    drop_positions: set[int] = set()
    for positions in groups.values():
        if len(positions) < 2:
            continue
        if config.keep == "last":
            drop_positions.update(positions[:-1])
        else:
            drop_positions.update(positions[1:])

    if drop_positions:
        kept_mask = [
            position not in drop_positions for position in range(len(df))
        ]
        removed = df.iloc[sorted(drop_positions)].copy()
        deduped = df.loc[kept_mask].copy()
    else:
        removed = df.iloc[0:0].copy()
        deduped = df.copy()

    deduped = deduped.reset_index(drop=True)
    return deduped, removed, len(drop_positions)


def _fuzzy_text(row_values: list[Any], key_positions: list[int]) -> str | None:
    parts: list[str] = []
    for position in key_positions:
        value = row_values[position]
        if _is_missing(value):
            continue
        parts.append(" ".join(str(value).strip().lower().split()))
    if not parts:
        return None
    return " ".join(parts).strip() or None


class _UnionFind:
    def __init__(self, size: int) -> None:
        self.parent = list(range(size))
        self.rank = [0] * size

    def find(self, item: int) -> int:
        while self.parent[item] != item:
            self.parent[item] = self.parent[self.parent[item]]
            item = self.parent[item]
        return item

    def union(self, left: int, right: int) -> None:
        root_left = self.find(left)
        root_right = self.find(right)
        if root_left == root_right:
            return
        if self.rank[root_left] < self.rank[root_right]:
            root_left, root_right = root_right, root_left
        self.parent[root_right] = root_left
        if self.rank[root_left] == self.rank[root_right]:
            self.rank[root_left] += 1


def _fuzzy_dedup(
    df: pd.DataFrame, config: DedupConfig
) -> tuple[pd.DataFrame, int, int]:
    fuzzy_columns = [column for column in config.fuzzy_keys if column in df.columns]
    id_email_columns = [
        column for column in ("id", "email") if column in df.columns
    ]

    base_columns = [
        "match_group_id",
        "similarity_score",
        "row_index",
        "issue_type",
    ]
    value_columns: list[str] = []
    for column in [*fuzzy_columns, *id_email_columns]:
        if column not in value_columns and column not in base_columns:
            value_columns.append(column)
    review_columns = [*base_columns, *value_columns]

    if not fuzzy_columns or len(df) < 2:
        return pd.DataFrame(columns=review_columns), 0, 0

    columns = list(df.columns)
    fuzzy_positions = [columns.index(column) for column in fuzzy_columns]
    records = df.values.tolist()

    texts: list[str | None] = [
        _fuzzy_text(record, fuzzy_positions) for record in records
    ]
    eligible_positions = [
        position for position, text in enumerate(texts) if text is not None
    ]

    union_find = _UnionFind(len(df))
    pair_scores: dict[tuple[int, int], float] = {}
    incident_scores: dict[int, list[float]] = {}

    for outer in range(len(eligible_positions)):
        left = eligible_positions[outer]
        left_text = texts[left]
        if left_text is None:
            continue
        for inner in range(outer + 1, len(eligible_positions)):
            right = eligible_positions[inner]
            right_text = texts[right]
            if right_text is None:
                continue
            score = float(fuzz.token_sort_ratio(left_text, right_text))
            if score >= config.fuzzy_threshold:
                union_find.union(left, right)
                pair_scores[(left, right)] = score
                incident_scores.setdefault(left, []).append(score)
                incident_scores.setdefault(right, []).append(score)

    grouped_nodes: dict[int, set[int]] = {}
    for left, right in pair_scores:
        root = union_find.find(left)
        grouped_nodes.setdefault(root, set()).update((left, right))
    components = {
        root: sorted(nodes) for root, nodes in grouped_nodes.items()
    }

    ordered_groups = sorted(
        (sorted(members) for members in components.values()),
        key=lambda members: members[0],
    )

    review_rows: list[dict[str, Any]] = []
    for group_number, members in enumerate(ordered_groups, start=1):
        group_id = f"FG-{group_number:03d}"
        for position in members:
            review_row: dict[str, Any] = {
                "match_group_id": group_id,
                "similarity_score": float(max(incident_scores.get(position, [0.0]))),
                "row_index": int(df.index[position]),
                "issue_type": "fuzzy_duplicate",
            }
            for column in value_columns:
                review_row[column] = records[position][columns.index(column)]
            review_rows.append(review_row)

    fuzzy_review = pd.DataFrame(review_rows, columns=review_columns)
    group_count = len(ordered_groups)
    candidate_rows = len(review_rows)
    return fuzzy_review, group_count, candidate_rows


def deduplicate_dataframe(df: pd.DataFrame, config: DedupConfig) -> DedupResult:
    """Remove exact duplicates and flag fuzzy duplicates without deleting them."""
    working = df.copy()

    deduped, removed, exact_removed_count = _exact_dedup(working, config)
    fuzzy_review, fuzzy_group_count, fuzzy_candidate_rows = _fuzzy_dedup(
        deduped, config
    )

    metrics = {
        "exact_removed_count": int(exact_removed_count),
        "fuzzy_group_count": int(fuzzy_group_count),
        "fuzzy_candidate_rows": int(fuzzy_candidate_rows),
    }
    return DedupResult(
        df=deduped,
        exact_duplicates_removed=removed,
        fuzzy_review=fuzzy_review,
        metrics=metrics,
    )
