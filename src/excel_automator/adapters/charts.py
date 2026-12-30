"""Chart adapters for excel-automator (Phase 4).

PNG snapshots are rendered with the matplotlib Agg backend; native Excel
charts are attached through openpyxl.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from openpyxl.chart import BarChart, Reference  # noqa: E402
from openpyxl.drawing.colors import ColorChoice  # noqa: E402

from .excel_formatter import load_theme as _load_theme

DEFAULT_THEME_PATH = "configs/report_theme.yaml"
_REF_RANGE_RE = re.compile(r"([A-Z]+)(\d+):([A-Z]+)(\d+)")


def _coerce_theme(theme: dict | None) -> dict[str, Any]:
    if theme is None:
        return _load_theme(DEFAULT_THEME_PATH)
    merged = dict(_load_theme(DEFAULT_THEME_PATH))
    merged.update(theme)
    return merged


def _rgb(color: Any) -> Any:
    if isinstance(color, str) and not color.startswith("#"):
        return f"#{str(color).lstrip('#')}"
    return color


def _ensure_parent(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def _col_index(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - 64)
    return result


def _coerce_chart_ref(ws: Any, spec: Any) -> Reference:
    if isinstance(spec, Reference):
        return spec
    if isinstance(spec, str):
        if "!" in spec:
            return Reference(range_string=spec)
        match = _REF_RANGE_RE.match(spec.strip())
        if match is None:
            raise ValueError(f"Invalid chart reference: {spec!r}")
        return Reference(
            ws,
            min_col=_col_index(match.group(1)),
            min_row=int(match.group(2)),
            max_col=_col_index(match.group(3)),
            max_row=int(match.group(4)),
        )
    raise TypeError(f"Unsupported chart reference type: {type(spec)!r}")


def save_status_chart_png(
    status_counts: pd.DataFrame,
    output_path: str | Path,
    *,
    title: str = "Records by Status",
    theme: dict | None = None,
) -> Path | None:
    """Render a PNG bar chart from ``status_counts`` and close the figure."""
    if status_counts is None or len(status_counts) == 0:
        return None
    theme = _coerce_theme(theme)
    frame = status_counts
    if "status" not in frame.columns or "count" not in frame.columns:
        return None

    categories = [str(value) for value in frame["status"].tolist()]
    values = [float(value) for value in frame["count"].tolist()]

    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    primary = _rgb(theme.get("primary_navy", "#1F3A5F"))
    accent = _rgb(theme.get("accent_slate", "#3B6E8C"))
    colors = [primary if index % 2 == 0 else accent for index in range(len(categories))]
    bars = ax.bar(categories, values, color=colors)
    if len(bars) > 0:
        ax.bar_label(bars, fmt="%.0f", padding=3)
    ax.set_title(title)
    ax.set_xlabel("Status")
    ax.set_ylabel("Count")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    fig.tight_layout()
    output = _ensure_parent(Path(output_path))
    fig.savefig(output, dpi=150)
    plt.close(fig)
    return output


def save_amount_chart_png(
    df: pd.DataFrame,
    category_col: str,
    value_col: str,
    output_path: str | Path,
    *,
    title: str = "Amount by Status",
    theme: dict | None = None,
) -> Path | None:
    """Aggregate ``value_col`` by ``category_col`` and render a PNG bar chart."""
    if df is None or category_col not in df.columns or value_col not in df.columns:
        return None
    theme = _coerce_theme(theme)

    numeric_values = pd.to_numeric(df[value_col], errors="coerce")
    mask = numeric_values.notna()
    if not bool(mask.any()):
        return None
    work = df.loc[mask]
    if len(work) == 0 or category_col not in work.columns:
        return None
    grouped = work.groupby(work[category_col].astype(str))[value_col].sum()
    categories = [str(key) for key in grouped.index.tolist()]
    values = [float(value) for value in grouped.values.tolist()]

    fig, ax = plt.subplots(figsize=(8.0, 4.5))
    primary = _rgb(theme.get("primary_navy", "#1F3A5F"))
    accent = _rgb(theme.get("accent_slate", "#3B6E8C"))
    colors = [primary if index % 2 == 0 else accent for index in range(len(categories))]
    bars = ax.bar(categories, values, color=colors)
    if len(bars) > 0:
        ax.bar_label(bars, fmt="%.0f", padding=3)
    ax.set_title(title)
    ax.set_xlabel(category_col)
    ax.set_ylabel("Sum")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    fig.tight_layout()
    output = _ensure_parent(Path(output_path))
    fig.savefig(output, dpi=150)
    plt.close(fig)
    return output


def add_openpyxl_bar_chart(
    ws: Any,
    *,
    title: str,
    data_ref: Any,
    cats_ref: Any,
    anchor: str,
    primary_color: str = "1F3A5F",
) -> None:
    """Attach a 2D openpyxl BarChart to ``ws`` anchored at ``anchor``."""
    data = _coerce_chart_ref(ws, data_ref)
    cats = _coerce_chart_ref(ws, cats_ref)
    chart = BarChart()
    chart.type = "col"
    chart.title = title
    chart.has_legend = False
    chart.width = int(16 * 28.3465)
    chart.height = int(9 * 28.3465)
    chart.add_data(data)
    chart.set_categories(cats)
    for series in chart.series:
        series.graphicalProperties.solidFill = ColorChoice(srgbClr=primary_color)
    ws.add_chart(chart, anchor=anchor)
