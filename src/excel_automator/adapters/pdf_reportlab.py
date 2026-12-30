"""ReportLab PDF adapters for excel-automator (Phase 5).

Renders a themed A4 clean-summary report and optional per-record statement
packets using only built-in Helvetica fonts and local assets.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    Image as RLImage,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

from .excel_formatter import load_theme

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_PROTECTED_DIRS = (
    _PROJECT_ROOT / "tests" / "fixtures",
    _PROJECT_ROOT / "data" / "inbox",
)

_LEFT_MARGIN = 16 * mm
_RIGHT_MARGIN = 16 * mm
_TOP_MARGIN = 18 * mm
_BOTTOM_MARGIN = 18 * mm
_CONTENT_WIDTH = A4[0] - _LEFT_MARGIN - _RIGHT_MARGIN

_KPI_FIELDS: list[tuple[str, str]] = [
    ("Rows In", "rows_in"),
    ("Rows Out", "rows_out"),
    ("Blank Rows Removed", "blank_rows_removed"),
    ("Exact Dupes Removed", "exact_removed_count"),
    ("Fuzzy Review Rows", "fuzzy_candidate_rows"),
    ("Invalid Issues", "invalid_issues"),
]

_CURRENCY_KEYS = frozenset(
    {"amount_due", "amount_paid", "amount", "total_due", "balance", "value_a", "value_b"}
)
_STATEMENT_LABELS: list[tuple[str, str]] = [
    ("id", "ID"),
    ("full_name", "Full Name"),
    ("email", "Email"),
    ("phone", "Phone"),
    ("invoice_date", "Invoice Date"),
    ("due_date", "Due Date"),
    ("amount_due", "Amount Due"),
    ("amount_paid", "Amount Paid"),
    ("balance", "Balance"),
    ("status", "Status"),
    ("notes", "Notes"),
]


def _guard_protected_path(target: Path) -> None:
    resolved = target.resolve()
    for protected in _PROTECTED_DIRS:
        resolved_protected = protected.resolve()
        if resolved == resolved_protected or resolved.is_relative_to(resolved_protected):
            raise ValueError(
                f"Refusing to write PDF into protected directory "
                f"{resolved_protected}: {target}"
            )


def _hex_color(theme: dict[str, Any], key: str, fallback: str) -> Any:
    raw = theme.get(key, fallback)
    text = str(raw).lstrip("#")
    return colors.HexColor("#" + text)


def _styles(theme: dict[str, Any]) -> dict[str, ParagraphStyle]:
    body_size = int(theme.get("body_size", 10))
    header_size = int(theme.get("header_size", 11))
    navy = _hex_color(theme, "primary_navy", "1F3A5F")
    slate = _hex_color(theme, "accent_slate", "3B6E8C")
    return {
        "banner_title": ParagraphStyle(
            "BannerTitle",
            fontName="Helvetica-Bold",
            fontSize=16,
            leading=20,
            textColor=colors.white,
        ),
        "banner_sub": ParagraphStyle(
            "BannerSub",
            fontName="Helvetica",
            fontSize=8.5,
            leading=12,
            textColor=colors.HexColor("#DCE6F1"),
        ),
        "section": ParagraphStyle(
            "Section",
            fontName="Helvetica-Bold",
            fontSize=header_size,
            leading=14,
            textColor=navy,
            spaceBefore=10,
            spaceAfter=5,
        ),
        "table_header": ParagraphStyle(
            "TableHeader",
            fontName="Helvetica-Bold",
            fontSize=8,
            leading=10,
            textColor=colors.white,
        ),
        "cell": ParagraphStyle(
            "Cell",
            fontName="Helvetica",
            fontSize=max(7, body_size - 2),
            leading=max(9, body_size),
            textColor=colors.HexColor("#1F2933"),
        ),
        "kpi_label": ParagraphStyle(
            "KpiLabel",
            fontName="Helvetica-Bold",
            fontSize=7,
            leading=9,
            textColor=slate,
        ),
        "kpi_value": ParagraphStyle(
            "KpiValue",
            fontName="Helvetica-Bold",
            fontSize=12,
            leading=15,
            textColor=navy,
        ),
        "note": ParagraphStyle(
            "Note",
            fontName="Helvetica-Oblique",
            fontSize=7.5,
            leading=10,
            textColor=slate,
            spaceBefore=3,
        ),
        "statement_title": ParagraphStyle(
            "StatementTitle",
            fontName="Helvetica-Bold",
            fontSize=18,
            leading=22,
            textColor=navy,
        ),
        "statement_sub": ParagraphStyle(
            "StatementSub",
            fontName="Helvetica",
            fontSize=9,
            leading=12,
            textColor=slate,
        ),
        "statement_label": ParagraphStyle(
            "StatementLabel",
            fontName="Helvetica-Bold",
            fontSize=9,
            leading=12,
            textColor=slate,
        ),
        "statement_value": ParagraphStyle(
            "StatementValue",
            fontName="Helvetica",
            fontSize=10,
            leading=13,
            textColor=colors.HexColor("#1F2933"),
        ),
    }


def _page_decorator(job_name: str, theme: dict[str, Any]):
    navy = _hex_color(theme, "primary_navy", "1F3A5F")
    slate = _hex_color(theme, "accent_slate", "3B6E8C")
    page_width, page_height = A4
    title = escape(job_name)

    def _draw(canvas: Any, doc: Any) -> None:
        canvas.saveState()
        if doc.page > 1:
            canvas.setFillColor(navy)
            canvas.rect(0, page_height - 12 * mm, page_width, 12 * mm, stroke=0, fill=1)
            canvas.setFillColor(colors.white)
            canvas.setFont("Helvetica-Bold", 9)
            canvas.drawString(_LEFT_MARGIN, page_height - 8 * mm, title[:110])
        canvas.setStrokeColor(slate)
        canvas.setLineWidth(0.4)
        canvas.line(_LEFT_MARGIN, 13 * mm, page_width - _RIGHT_MARGIN, 13 * mm)
        canvas.setFillColor(slate)
        canvas.setFont("Helvetica", 7.5)
        canvas.drawString(
            _LEFT_MARGIN,
            9 * mm,
            f"Generated locally by excel-automator | Page {doc.page}",
        )
        canvas.restoreState()

    return _draw


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _format_value(value: Any, *, key: str = "") -> str:
    if _is_missing(value):
        return ""
    if isinstance(value, bool):
        return str(value)
    normalized_key = str(key).strip().lower()
    if isinstance(value, (int, float)):
        numeric = float(value)
        if normalized_key in _CURRENCY_KEYS or normalized_key.startswith(
            ("sum_", "mean_")
        ):
            return f"{numeric:,.2f}"
        if normalized_key == "id" or numeric.is_integer():
            return str(int(numeric))
        return f"{numeric:g}"
    return str(value)


def _p(text: Any, style: ParagraphStyle) -> Paragraph:
    return Paragraph(escape(_format_value(text)), style)


def _make_table(
    rows: list[list[Any]],
    col_widths: list[float],
    styles: dict[str, ParagraphStyle],
    theme: dict[str, Any],
    *,
    repeat_rows: int = 1,
) -> Table:
    navy = _hex_color(theme, "primary_navy", "1F3A5F")
    alt = _hex_color(theme, "soft_alt_row", "F4F6F9")
    border = colors.HexColor("#D5DCE4")
    table = Table(rows, colWidths=col_widths, repeatRows=repeat_rows, hAlign="LEFT")
    style_cmds: list[Any] = [
        ("BACKGROUND", (0, 0), (-1, repeat_rows - 1), navy),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LINEBELOW", (0, 0), (-1, -1), 0.3, border),
        ("BOX", (0, 0), (-1, -1), 0.4, border),
    ]
    for row_idx in range(repeat_rows, len(rows)):
        if (row_idx - repeat_rows) % 2 == 1:
            style_cmds.append(("BACKGROUND", (0, row_idx), (-1, row_idx), alt))
    table.setStyle(TableStyle(style_cmds))
    return table


def _section_table(
    title: str,
    headers: list[str],
    data: list[list[Any]],
    col_widths: list[float],
    styles: dict[str, ParagraphStyle],
    theme: dict[str, Any],
    *,
    empty_message: str,
    keys: list[str] | None = None,
) -> list[Any]:
    flow: list[Any] = [Paragraph(escape(title), styles["section"])]
    if not data:
        flow.append(Paragraph(escape(empty_message), styles["note"]))
        return flow
    header_row = [_p(header, styles["table_header"]) for header in headers]
    body_rows = [
        [
            Paragraph(
                escape(_format_value(value, key=keys[col_idx] if keys else "")),
                styles["cell"],
            )
            for col_idx, value in enumerate(row)
        ]
        for row in data
    ]
    flow.append(_make_table([header_row, *body_rows], col_widths, styles, theme))
    return flow


def _scaled_chart(path: Path, max_width: float, max_height: float) -> RLImage | None:
    try:
        reader = ImageReader(str(path))
        width_px, height_px = reader.getSize()
    except Exception:
        return None
    if width_px <= 0 or height_px <= 0:
        return None
    scale = min(max_width / width_px, max_height / height_px)
    return RLImage(str(path), width=width_px * scale, height=height_px * scale)


def _write_pdf_atomically(
    output_path: str | Path,
    build_fn: Any,
    *,
    job_name: str,
    theme: dict[str, Any],
) -> Path:
    target = Path(output_path).resolve()
    _guard_protected_path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target.with_name(f"{target.name}.tmp.pdf")
    doc = SimpleDocTemplate(
        str(tmp_path),
        pagesize=A4,
        leftMargin=_LEFT_MARGIN,
        rightMargin=_RIGHT_MARGIN,
        topMargin=_TOP_MARGIN,
        bottomMargin=_BOTTOM_MARGIN,
        title=job_name,
        author="excel-automator",
    )
    decorator = _page_decorator(job_name, theme)
    try:
        doc.build(build_fn(), onFirstPage=decorator, onLaterPages=decorator)
        os.replace(tmp_path, target)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise
    return target


def build_clean_summary_pdf(
    output_path: str | Path,
    *,
    job_name: str,
    source_file: str,
    metrics: dict[str, Any],
    overview: pd.DataFrame,
    status_counts: pd.DataFrame,
    review_issues: pd.DataFrame,
    chart_png_paths: list[Path] | None = None,
    theme_path: str | Path | None = "configs/report_theme.yaml",
    generated_at: str | None = None,
) -> Path:
    """Build the themed A4 clean-summary PDF and return its resolved path."""
    theme = load_theme(theme_path)
    styles = _styles(theme)
    navy = _hex_color(theme, "primary_navy", "1F3A5F")
    alt = _hex_color(theme, "soft_alt_row", "F4F6F9")
    timestamp = generated_at or pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")

    issue_types = (
        review_issues["issue_type"].astype(str)
        if isinstance(review_issues, pd.DataFrame)
        and "issue_type" in review_issues.columns
        and len(review_issues) > 0
        else pd.Series(dtype=str)
    )
    fuzzy_count = int((issue_types == "fuzzy_duplicate").sum())
    invalid_count = int(issue_types.str.startswith("invalid_").sum())
    kpi_metrics = dict(metrics or {})
    kpi_metrics.setdefault("fuzzy_candidate_rows", fuzzy_count)
    kpi_metrics.setdefault("invalid_issues", invalid_count)
    if "invalid_issues" not in (metrics or {}):
        kpi_metrics["invalid_issues"] = invalid_count

    def _story() -> list[Any]:
        story: list[Any] = []
        banner = Table(
            [
                [Paragraph(escape(job_name), styles["banner_title"])],
                [
                    Paragraph(
                        escape(f"Source: {source_file}  |  Generated: {timestamp}"),
                        styles["banner_sub"],
                    )
                ],
            ],
            colWidths=[_CONTENT_WIDTH],
        )
        banner.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), navy),
                    ("LEFTPADDING", (0, 0), (-1, -1), 12),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 12),
                    ("TOPPADDING", (0, 0), (0, 0), 10),
                    ("BOTTOMPADDING", (0, 0), (0, 0), 2),
                    ("TOPPADDING", (0, 1), (0, 1), 2),
                    ("BOTTOMPADDING", (0, 1), (0, 1), 10),
                ]
            )
        )
        story.append(banner)
        story.append(Spacer(1, 8))
        story.append(Paragraph("Cleaning Summary", styles["section"]))

        cell_width = _CONTENT_WIDTH / 6
        kpi_rows = [
            [
                Paragraph(escape(label), styles["kpi_label"])
                for label, _ in _KPI_FIELDS[:3]
                for _ in range(2)
            ],
            [
                Paragraph(
                    escape(_format_value(kpi_metrics.get(key, 0), key=key)),
                    styles["kpi_value"],
                )
                for _, key in _KPI_FIELDS[:3]
                for _ in range(2)
            ],
            [
                Paragraph(escape(label), styles["kpi_label"])
                for label, _ in _KPI_FIELDS[3:]
                for _ in range(2)
            ],
            [
                Paragraph(
                    escape(_format_value(kpi_metrics.get(key, 0), key=key)),
                    styles["kpi_value"],
                )
                for _, key in _KPI_FIELDS[3:]
                for _ in range(2)
            ],
        ]
        kpi_table = Table(kpi_rows, colWidths=[cell_width] * 6, hAlign="LEFT")
        kpi_cmds: list[Any] = [
            ("BACKGROUND", (0, 0), (-1, -1), alt),
            ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D5DCE4")),
            ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#DCE3EA")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]
        for pair_col in (0, 2, 4):
            kpi_cmds.append(("BACKGROUND", (pair_col, 0), (pair_col + 1, 0), colors.HexColor("#E7EDF4")))
            kpi_cmds.append(("BACKGROUND", (pair_col, 2), (pair_col + 1, 2), colors.HexColor("#E7EDF4")))
        kpi_table.setStyle(TableStyle(kpi_cmds))
        story.append(kpi_table)

        overview_rows: list[list[Any]] = []
        if isinstance(overview, pd.DataFrame) and len(overview) > 0:
            for _, rec in overview.iterrows():
                overview_rows.append([rec.get("key"), rec.get("value")])
        story.extend(
            _section_table(
                "Profile Overview",
                ["Metric", "Value"],
                overview_rows,
                [_CONTENT_WIDTH * 0.65, _CONTENT_WIDTH * 0.35],
                styles,
                theme,
                empty_message="No profile overview available.",
                keys=["key", "value"],
            )
        )

        status_rows: list[list[Any]] = []
        if isinstance(status_counts, pd.DataFrame) and len(status_counts) > 0:
            for _, rec in status_counts.iterrows():
                status_rows.append([rec.get("status"), rec.get("count")])
        story.extend(
            _section_table(
                "Status Breakdown",
                ["Status", "Count"],
                status_rows,
                [_CONTENT_WIDTH * 0.65, _CONTENT_WIDTH * 0.35],
                styles,
                theme,
                empty_message="No status breakdown available.",
                keys=["status", "count"],
            )
        )

        for path in chart_png_paths or []:
            chart = Path(path)
            if not chart.is_file():
                continue
            scaled = _scaled_chart(chart, _CONTENT_WIDTH, 85 * mm)
            if scaled is None:
                continue
            story.append(Spacer(1, 6))
            story.append(scaled)

        review_columns = [
            ("row_index", "Row", 0.10),
            ("issue_type", "Issue", 0.20),
            ("column", "Column", 0.16),
            ("original_value", "Original", 0.20),
            ("suggested_value", "Suggested", 0.14),
            ("details", "Details", 0.20),
        ]
        total_review = int(len(review_issues)) if isinstance(review_issues, pd.DataFrame) else 0
        shown = review_issues.head(20) if total_review else review_issues
        highlight_rows: list[list[Any]] = []
        present_columns = [
            (col, label, frac)
            for col, label, frac in review_columns
            if isinstance(shown, pd.DataFrame) and col in shown.columns
        ]
        if isinstance(shown, pd.DataFrame) and len(shown) > 0:
            if not present_columns:
                present_columns = [
                    (str(col), str(col), 1.0 / len(shown.columns))
                    for col in shown.columns
                ]
            for _, rec in shown.iterrows():
                highlight_rows.append([rec.get(col) for col, _, _ in present_columns])
        widths = [_CONTENT_WIDTH * frac for _, _, frac in present_columns]
        if not widths:
            widths = [_CONTENT_WIDTH]
        story.extend(
            _section_table(
                "Review Queue Highlights",
                [label for _, label, _ in present_columns] or ["Issue"],
                highlight_rows,
                widths,
                styles,
                theme,
                empty_message="No review issues flagged.",
                keys=[col for col, _, _ in present_columns] or ["issue_type"],
            )
        )
        if total_review > 20:
            story.append(
                Paragraph(
                    escape(f"Showing first 20 of {total_review} review issues."),
                    styles["note"],
                )
            )
        return story

    return _write_pdf_atomically(
        output_path, _story, job_name=job_name, theme=theme
    )


def build_statement_packets_pdf(
    output_path: str | Path,
    df: pd.DataFrame,
    *,
    job_name: str,
    theme_path: str | Path | None = "configs/report_theme.yaml",
    generated_at: str | None = None,
    max_pages: int = 100,
) -> Path | None:
    """Build one A4 statement card per row; return ``None`` when ``df`` is empty."""
    if df is None or len(df) == 0:
        return None
    theme = load_theme(theme_path)
    styles = _styles(theme)
    navy = _hex_color(theme, "primary_navy", "1F3A5F")
    alt = _hex_color(theme, "soft_alt_row", "F4F6F9")
    timestamp = generated_at or pd.Timestamp.now().strftime("%Y-%m-%d %H:%M:%S")
    limit = max(1, int(max_pages))
    records = [record for _, record in df.head(limit).iterrows()]

    def _story() -> list[Any]:
        story: list[Any] = []
        for idx, record in enumerate(records):
            values: dict[str, Any] = {str(k): record.get(k) for k in df.columns}
            amount_due = values.get("amount_due")
            amount_paid = values.get("amount_paid")
            if (
                not _is_missing(amount_due)
                and not _is_missing(amount_paid)
                and isinstance(amount_due, (int, float))
                and isinstance(amount_paid, (int, float))
            ):
                values["balance"] = float(amount_due) - float(amount_paid)

            label = _format_value(
                values.get("full_name")
                or values.get("id")
                or f"Record {idx + 1}",
                key="full_name" if values.get("full_name") else "id",
            )
            banner = Table(
                [
                    [Paragraph(escape(job_name), styles["banner_sub"])],
                    [Paragraph(escape(f"Client Statement - {label}"), styles["statement_title"])],
                    [Paragraph(escape(f"Generated: {timestamp}"), styles["statement_sub"])],
                ],
                colWidths=[_CONTENT_WIDTH],
            )
            banner.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), navy),
                        ("LEFTPADDING", (0, 0), (-1, -1), 14),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 14),
                        ("TOPPADDING", (0, 0), (0, 0), 10),
                        ("BOTTOMPADDING", (0, 0), (0, 0), 2),
                        ("TOPPADDING", (0, 1), (0, 1), 4),
                        ("BOTTOMPADDING", (0, 1), (0, 1), 4),
                        ("TOPPADDING", (0, 2), (0, 2), 2),
                        ("BOTTOMPADDING", (0, 2), (0, 2), 10),
                    ]
                )
            )
            story.append(banner)
            story.append(Spacer(1, 14))

            field_rows: list[list[Any]] = []
            for key, display_label in _STATEMENT_LABELS:
                if key not in values and key != "balance":
                    continue
                field_rows.append(
                    [
                        Paragraph(escape(display_label), styles["statement_label"]),
                        Paragraph(
                            escape(_format_value(values.get(key), key=key)),
                            styles["statement_value"],
                        ),
                    ]
                )
            if not field_rows:
                field_rows.append(
                    [
                        Paragraph("Record", styles["statement_label"]),
                        Paragraph("No fields available.", styles["statement_value"]),
                    ]
                )
            detail = Table(
                field_rows,
                colWidths=[_CONTENT_WIDTH * 0.30, _CONTENT_WIDTH * 0.70],
                hAlign="LEFT",
            )
            detail.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (0, -1), alt),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 8),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                        ("TOPPADDING", (0, 0), (-1, -1), 7),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                        ("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.HexColor("#D5DCE4")),
                        ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor("#D5DCE4")),
                    ]
                )
            )
            story.append(detail)
            if idx < len(records) - 1:
                story.append(PageBreak())
        return story

    return _write_pdf_atomically(
        output_path, _story, job_name=job_name, theme=theme
    )
