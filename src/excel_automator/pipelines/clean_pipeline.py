"""Clean pipeline orchestrator for excel-automator (Phase 2B)."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Literal

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import Reference
from openpyxl.utils import get_column_letter

from ..adapters.charts import add_openpyxl_bar_chart, save_amount_chart_png, save_status_chart_png
from ..adapters.excel_com import ExcelComUnavailableError, export_workbook_pdf_com
from ..adapters.excel_formatter import format_workbook, load_theme
from ..adapters.file_router import (
    _is_protected_fixture_path,
    move_file_safely,
    sha256_file,
)
from ..adapters.notifier import send_run_notification
from ..adapters.pdf_reportlab import (
    build_clean_summary_pdf,
    build_statement_packets_pdf,
)
from ..adapters.run_ledger import has_successful_hash, record_run
from ..adapters.excel_io import (
    FileLockedError,
    FormulaProtectionError,
    UnsupportedFileError,
    read_table,
    write_clean_workbook,
)
from ..config_models import CleanJobConfig
from ..core.cleaner import clean_dataframe
from ..core.dedup import deduplicate_dataframe
from ..core.profiler import profile_dataframe
from ..core.reconciler import split_by_status

FileStatus = Literal["cleaned", "dry_run", "skipped", "error"]
_VALID_PDF_ENGINES = frozenset({"none", "reportlab", "excel-com"})

_REVIEW_CORE_COLUMNS = [
    "row_index",
    "issue_type",
    "column",
    "original_value",
    "suggested_value",
    "details",
    "match_group_id",
    "similarity_score",
]


@dataclass
class FileCleanSummary:
    source_path: Path
    status: FileStatus
    output_path: Path | None
    metrics: dict[str, int]
    review_issue_count: int
    fuzzy_row_count: int
    message: str
    pdf_paths: list[Path] = field(default_factory=list)


@dataclass
class CleanRunReport:
    job_name: str
    dry_run: bool
    output_dir: Path | None
    files: list[FileCleanSummary]


def _normalize_extensions(extensions: list[str]) -> set[str]:
    normalized: set[str] = set()
    for extension in extensions:
        lowered = extension.strip().lower()
        if not lowered:
            continue
        if not lowered.startswith("."):
            lowered = f".{lowered}"
        normalized.add(lowered)
    return normalized


def _collect_input_files(target: Path, extensions: list[str]) -> list[Path]:
    if not target.exists():
        raise FileNotFoundError(f"Input path not found: {target}")
    if target.is_file():
        return [target]
    if not target.is_dir():
        raise ValueError(f"Input path is neither a file nor a directory: {target}")

    allowed = _normalize_extensions(extensions)
    matched: list[Path] = []
    for entry in target.iterdir():
        if not entry.is_file():
            continue
        if entry.name.startswith("~$"):
            continue
        if entry.suffix.lower() in allowed:
            matched.append(entry)
    return sorted(matched, key=lambda path: (path.name.lower(), path.name))


def _combine_review_frames(
    issues: pd.DataFrame, fuzzy_review: pd.DataFrame
) -> pd.DataFrame:
    frames = [
        frame
        for frame in (issues, fuzzy_review)
        if isinstance(frame, pd.DataFrame)
    ]
    columns = list(_REVIEW_CORE_COLUMNS)
    for frame in frames:
        for column in frame.columns:
            if column not in columns:
                columns.append(column)

    parts = [
        frame.reindex(columns=columns)
        for frame in frames
        if len(frame) > 0
    ]
    if not parts:
        return pd.DataFrame(columns=columns)
    combined = pd.concat(parts, ignore_index=True, sort=False)
    return combined.reindex(columns=columns)


def _build_audit_log(
    metadata: dict[str, Any],
    dry_run: bool,
    metrics: dict[str, int],
) -> pd.DataFrame:
    rows: list[tuple[str, Any]] = [
        ("source_path", str(metadata.get("source_path", ""))),
        ("file_type", metadata.get("file_type", "")),
        ("encoding", metadata.get("encoding")),
        ("formula_count", int(metadata.get("formula_count", 0))),
        ("dry_run", bool(dry_run)),
    ]
    for key, value in metrics.items():
        rows.append((key, int(value)))
    return pd.DataFrame(rows, columns=["key", "value"])


def _append_audit_log_entries(
    workbook_path: Path, entries: list[tuple[str, Any]]
) -> None:
    if not entries:
        return
    wb = load_workbook(workbook_path, data_only=False)
    if "Audit_Log" not in wb.sheetnames:
        return
    ws = wb["Audit_Log"]
    next_row = (ws.max_row or 0) + 1
    for key, value in entries:
        ws.cell(row=next_row, column=1, value=key)
        ws.cell(row=next_row, column=2, value=str(value))
        next_row += 1
    tmp_path = workbook_path.with_name(f"{workbook_path.name}.tmp")
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, workbook_path)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise


def _create_run_output_dir(output_base_dir: Path, job_name: str) -> Path:
    output_base_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = f"{timestamp}_{job_name}"
    candidate = output_base_dir / base_name
    suffix = 0
    while True:
        try:
            candidate.mkdir()
            return candidate
        except FileExistsError:
            suffix += 1
            candidate = output_base_dir / f"{base_name}_{suffix}"


def _concise_error(exc: Exception) -> str:
    text = str(exc).strip()
    return text if text else type(exc).__name__


def _column_letter_for(df: pd.DataFrame, column: str) -> str | None:
    if column not in df.columns:
        return None
    return get_column_letter(df.columns.get_loc(column) + 1)


def _build_summary_kpi(
    config: CleanJobConfig,
    profile_result: Any,
    dedup_result: Any,
    clean_result: Any,
    source_path: Path,
) -> pd.DataFrame:
    df = dedup_result.df
    row_count = int(len(df))
    rows: list[tuple[str, Any]] = []

    if row_count > 0 and len(df.columns) > 0:
        letter = _column_letter_for(df, df.columns[0])
        if letter is not None:
            rows.append(
                ("Row count", f"=COUNTA(Cleaned_Data!{letter}2:{letter}{row_count + 1})")
            )
    for column in (config.cleaning.currency_columns or []):
        if row_count > 0 and column in df.columns:
            letter = _column_letter_for(df, column)
            if letter is not None:
                rows.append(
                    (
                        f"Sum {column}",
                        f"=SUM(Cleaned_Data!{letter}2:{letter}{row_count + 1})",
                    )
                )
    if row_count > 0 and "status" in df.columns:
        letter = _column_letter_for(df, "status")
        if letter is not None:
            rows.append(
                (
                    "Overdue count",
                    f'=COUNTIF(Cleaned_Data!{letter}2:{letter}{row_count + 1}, "Overdue")',
                )
            )

    rows.append(("Run timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    rows.append(("Source file", source_path.name))
    rows.append(("Blank rows removed", int(clean_result.metrics.get("blank_rows_removed", 0))))
    rows.append(("Exact dupes removed", int(dedup_result.metrics.get("exact_removed_count", 0))))
    rows.append(("Fuzzy review count", int(len(dedup_result.fuzzy_review))))
    rows.append(("Invalid issues", int(len(clean_result.review_issues))))
    rows.append(("Outlier count", int(len(profile_result.outliers))))
    blank_pct = profile_result.metrics.get("blank_cell_pct", 0.0)
    rows.append(("Blank cell %", blank_pct if blank_pct is not None else 0.0))

    if profile_result.status_counts is not None and len(profile_result.status_counts) > 0:
        for _, record in profile_result.status_counts.iterrows():
            rows.append((str(record["status"]), int(record["count"])))

    return pd.DataFrame(rows, columns=["Metric", "Value"])


def _attach_summary_bar_chart(
    output_path: Path,
    status_counts: Any,
    theme_path: str,
) -> None:
    if status_counts is None or len(status_counts) == 0:
        return
    from openpyxl import load_workbook
    from openpyxl.chart import Reference

    wb = load_workbook(output_path, data_only=False)
    if "Summary_KPI" not in wb.sheetnames:
        return
    ws = wb["Summary_KPI"]
    statuses = {str(value) for value in status_counts["status"].tolist()}
    rows = [
        row
        for row in range(2, (ws.max_row or 1) + 1)
        if ws.cell(row=row, column=1).value in statuses
    ]
    if not rows:
        return
    first, last = rows[0], rows[-1]
    theme = load_theme(theme_path)
    data_ref = Reference(ws, range_string=f"Summary_KPI!B{first}:B{last}")
    cats_ref = Reference(ws, range_string=f"Summary_KPI!A{first}:A{last}")
    add_openpyxl_bar_chart(
        ws,
        title="Records by Status",
        data_ref=data_ref,
        cats_ref=cats_ref,
        anchor="D1",
        primary_color=theme["primary_navy"],
    )
    tmp_path = output_path.with_name(f"{output_path.name}.tmp")
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, output_path)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise



def run_clean_pipeline(
    config: CleanJobConfig,
    *,
    input_path: str | Path | None = None,
    output_base_dir: str | Path = "data/output",
    dry_run: bool = False,
    allow_formulas: bool = False,
    pdf_engine: str | None = None,
    generate_statements: bool = False,
    ledger_path: str | Path | None = None,
    move_files: bool = False,
    skip_seen: bool = False,
    processing_dir: str | Path = "data/processing",
    processed_dir: str | Path = "data/processed",
    quarantine_dir: str | Path = "data/quarantine",
    notify: bool = False,
) -> CleanRunReport:
    """Run the clean + dedup workflow for a single file or a directory."""
    effective_pdf_engine = pdf_engine if pdf_engine is not None else config.output.pdf_engine
    if effective_pdf_engine not in _VALID_PDF_ENGINES:
        raise ValueError(
            f"Unsupported pdf_engine {effective_pdf_engine!r}; "
            f"expected one of {sorted(_VALID_PDF_ENGINES)}"
        )
    target = Path(input_path) if input_path else Path(config.input.path)
    input_files = _collect_input_files(target, config.input.extensions)
    protect_formulas = config.input.protect_formulas and not allow_formulas
    output_base = Path(output_base_dir)

    if move_files and not dry_run:
        for file_path in input_files:
            if _is_protected_fixture_path(file_path):
                raise ValueError(f"Refusing to move protected fixture file: {file_path}")

    summaries: list[FileCleanSummary] = []
    run_output_dir: Path | None = None

    def _finalize(
        summary: FileCleanSummary,
        *,
        active_path: Path,
        in_processing: bool,
        source_sha256: str | None,
    ) -> FileCleanSummary:
        if move_files and not dry_run and in_processing:
            if summary.status == "cleaned":
                move_file_safely(active_path, processed_dir)
            else:
                move_file_safely(
                    active_path,
                    quarantine_dir,
                    reason=summary.message or summary.status,
                )
        if ledger_path is not None and not dry_run:
            record_run(
                ledger_path,
                mode="clean",
                job_name=config.job_name,
                source_path=summary.source_path,
                source_sha256=source_sha256,
                status=summary.status,
                rows_in=summary.metrics.get("rows_in"),
                rows_out=summary.metrics.get("rows_out"),
                output_path=summary.output_path,
                pdf_paths=summary.pdf_paths or None,
                message=summary.message,
            )
        return summary

    for file_path in input_files:
        active_path = file_path
        in_processing = False
        source_sha256: str | None = None
        if not dry_run and (ledger_path is not None or move_files):
            try:
                source_sha256 = sha256_file(file_path)
            except OSError:
                source_sha256 = None
        if move_files and not dry_run:
            try:
                active_path = move_file_safely(file_path, processing_dir)
                in_processing = True
            except PermissionError as exc:
                summaries.append(
                    _finalize(
                        FileCleanSummary(
                            source_path=file_path,
                            status="skipped",
                            output_path=None,
                            metrics={},
                            review_issue_count=0,
                            fuzzy_row_count=0,
                            message=f"Could not move file to processing (locked): {_concise_error(exc)}",
                        ),
                        active_path=active_path,
                        in_processing=False,
                        source_sha256=source_sha256,
                    )
                )
                continue
        if (
            skip_seen
            and ledger_path is not None
            and source_sha256
            and not dry_run
            and has_successful_hash(ledger_path, source_sha256, mode="clean")
        ):
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="skipped",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message="Already processed (matching SHA-256 in ledger)",
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
            continue

        try:
            frame, metadata = read_table(
                active_path,
                sheet_name=config.input.sheet_name,
                header_row=config.input.header_row,
                protect_formulas=protect_formulas,
            )
        except (FormulaProtectionError, FileLockedError) as exc:
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="skipped",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message=_concise_error(exc),
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
            continue
        except UnsupportedFileError as exc:
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="error",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message=_concise_error(exc),
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
            continue
        except Exception as exc:
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="error",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message=_concise_error(exc),
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
            continue

        try:
            clean_result = clean_dataframe(frame, config.cleaning)
            dedup_result = deduplicate_dataframe(clean_result.df, config.dedup)
            review_queue = _combine_review_frames(
                clean_result.review_issues, dedup_result.fuzzy_review
            )
            metrics = {
                **clean_result.metrics,
                **dedup_result.metrics,
            }
            metrics = {key: int(value) for key, value in metrics.items()}
            metrics["rows_out"] = int(len(dedup_result.df))

            archive_config = config.output.archive_by_status
            active_df = dedup_result.df
            archive_df = dedup_result.df.iloc[0:0].copy()
            split_performed = False
            if archive_config is not None and archive_config.column in dedup_result.df.columns:
                active_df, archive_df = split_by_status(
                    dedup_result.df,
                    column=archive_config.column,
                    values=archive_config.values,
                )
                split_performed = True
                metrics["active_rows"] = int(len(active_df))
                metrics["archived_rows"] = int(len(archive_df))

            audit_log = _build_audit_log(metadata, dry_run, metrics)
            review_issue_count = int(len(clean_result.review_issues))
            fuzzy_row_count = int(len(dedup_result.fuzzy_review))

            if dry_run:
                summaries.append(
                    FileCleanSummary(
                        source_path=file_path,
                        status="dry_run",
                        output_path=None,
                        metrics=metrics,
                        review_issue_count=review_issue_count,
                        fuzzy_row_count=fuzzy_row_count,
                        message="Dry run - no files written",
                    )
                )
                continue

            if run_output_dir is None:
                run_output_dir = _create_run_output_dir(output_base, config.job_name)
            output_path = run_output_dir / f"{file_path.stem}_cleaned.xlsx"
            profile_result = profile_dataframe(
                dedup_result.df,
                status_col="status",
                amount_cols=config.cleaning.currency_columns,
            )
            summary_kpi = _build_summary_kpi(
                config, profile_result, dedup_result, clean_result, file_path
            )
            sheets: dict[str, pd.DataFrame] = {
                "Cleaned_Data": dedup_result.df,
                "Review_Queue": review_queue,
                "Exact_Duplicates": dedup_result.exact_duplicates_removed,
                "Audit_Log": audit_log,
                "Summary_KPI": summary_kpi,
            }
            if split_performed:
                sheets["Active"] = active_df
                sheets["Archive"] = archive_df
            write_clean_workbook(output_path, sheets)

            charts_dir = output_path.parent / "charts"
            charts_dir.mkdir(parents=True, exist_ok=True)
            chart_paths: list[Path] = []
            status_chart_path = charts_dir / f"{file_path.stem}_status_chart.png"
            if profile_result.status_counts is not None and len(profile_result.status_counts) > 0:
                saved_status = save_status_chart_png(
                    profile_result.status_counts, status_chart_path
                )
                if saved_status is not None:
                    chart_paths.append(saved_status)
            amount_col = None
            for candidate in (config.cleaning.currency_columns or []):
                if candidate in dedup_result.df.columns:
                    amount_col = candidate
                    break
            if amount_col is not None and "status" in dedup_result.df.columns:
                saved_amount = save_amount_chart_png(
                    dedup_result.df,
                    "status",
                    amount_col,
                    charts_dir / f"{file_path.stem}_amount_chart.png",
                )
                if saved_amount is not None:
                    chart_paths.append(saved_amount)

            format_workbook(
                output_path,
                theme_path=config.output.theme_config,
                build_toc=config.output.build_toc,
                table_sheets=[
                    "Cleaned_Data",
                    "Active",
                    "Archive",
                    "Review_Queue",
                    "Exact_Duplicates",
                ],
                status_dropdown_sheets=["Cleaned_Data", "Active", "Archive"],
                status_values=["Pending", "Overdue", "Paid", "Closed"],
                chart_png_paths=chart_paths,
            )
            _attach_summary_bar_chart(output_path, profile_result.status_counts, config.output.theme_config)

            pdf_paths: list[Path] = []
            audit_entries: list[tuple[str, Any]] = []
            message = f"Wrote {output_path.name}"
            pdf_metrics = dict(metrics)
            pdf_metrics["invalid_issues"] = review_issue_count
            summary_pdf_path = run_output_dir / f"{file_path.stem}_summary.pdf"
            if effective_pdf_engine == "reportlab":
                created = build_clean_summary_pdf(
                    summary_pdf_path,
                    job_name=config.job_name,
                    source_file=file_path.name,
                    metrics=pdf_metrics,
                    overview=profile_result.overview,
                    status_counts=profile_result.status_counts,
                    review_issues=review_queue,
                    chart_png_paths=chart_paths,
                    theme_path=config.output.theme_config,
                )
                pdf_paths.append(created)
                audit_entries.append(("pdf_summary", str(created)))
            elif effective_pdf_engine == "excel-com":
                com_pdf_path = run_output_dir / f"{file_path.stem}_workbook.pdf"
                try:
                    created = export_workbook_pdf_com(output_path, com_pdf_path)
                    pdf_paths.append(created)
                    audit_entries.append(("pdf_workbook_com", str(created)))
                except ExcelComUnavailableError:
                    created = build_clean_summary_pdf(
                        summary_pdf_path,
                        job_name=config.job_name,
                        source_file=file_path.name,
                        metrics=pdf_metrics,
                        overview=profile_result.overview,
                        status_counts=profile_result.status_counts,
                        review_issues=review_queue,
                        chart_png_paths=chart_paths,
                        theme_path=config.output.theme_config,
                    )
                    pdf_paths.append(created)
                    note = "excel-com unavailable; fell back to reportlab"
                    message = f"{message}; {note}"
                    audit_entries.append(("pdf_engine_fallback", note))
                    audit_entries.append(("pdf_summary", str(created)))

            if generate_statements and effective_pdf_engine != "none":
                statement_df = active_df if split_performed else dedup_result.df
                statements_path = run_output_dir / f"{file_path.stem}_statements.pdf"
                created_statements = build_statement_packets_pdf(
                    statements_path,
                    statement_df,
                    job_name=config.job_name,
                    theme_path=config.output.theme_config,
                )
                if created_statements is not None:
                    pdf_paths.append(created_statements)
                    audit_entries.append(("pdf_statements", str(created_statements)))

            _append_audit_log_entries(output_path, audit_entries)
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="cleaned",
                        output_path=output_path,
                        metrics=metrics,
                        review_issue_count=review_issue_count,
                        fuzzy_row_count=fuzzy_row_count,
                        message=message,
                        pdf_paths=pdf_paths,
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
        except (FormulaProtectionError, FileLockedError) as exc:
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="skipped",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message=_concise_error(exc),
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )
        except Exception as exc:
            summaries.append(
                _finalize(
                    FileCleanSummary(
                        source_path=file_path,
                        status="error",
                        output_path=None,
                        metrics={},
                        review_issue_count=0,
                        fuzzy_row_count=0,
                        message=_concise_error(exc),
                    ),
                    active_path=active_path,
                    in_processing=in_processing,
                    source_sha256=source_sha256,
                )
            )

    if notify and not dry_run:
        attachments: list[Path] = []
        for summary in summaries:
            if summary.output_path is not None:
                attachments.append(summary.output_path)
            attachments.extend(summary.pdf_paths)
        lines = [f"Job: {config.job_name}", f"Files: {len(summaries)}"]
        for summary in summaries:
            lines.append(
                f"- {summary.source_path.name}: {summary.status} "
                f"(in={summary.metrics.get('rows_in', '-')}, "
                f"out={summary.metrics.get('rows_out', '-')}) {summary.message}"
            )
        result = send_run_notification(
            config.notify,
            subject=f"excel-automator clean: {config.job_name}",
            body="\n".join(lines),
            attachments=attachments,
        )
        if not result.sent:
            for summary in summaries:
                if result.message not in summary.message:
                    summary.message = f"{summary.message}; {result.message}"

    return CleanRunReport(
        job_name=config.job_name,
        dry_run=dry_run,
        output_dir=run_output_dir,
        files=summaries,
    )
