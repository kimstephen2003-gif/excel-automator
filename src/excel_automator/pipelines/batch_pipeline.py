"""Merge and reconcile pipelines for excel-automator (Phase 3)."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

import pandas as pd

from ..adapters.excel_formatter import format_workbook
from ..adapters.file_router import sha256_file
from ..adapters.run_ledger import record_run
from ..adapters.excel_io import (
    FileLockedError,
    FormulaProtectionError,
    read_all_sheets,
    read_table,
    write_clean_workbook,
)
from ..config_models import MergeJobConfig, ReconcileJobConfig
from ..core.merger import MergeResult, merge_tables
from ..core.reconciler import ReconcileResult, reconcile_dataframes
from .clean_pipeline import _collect_input_files, _create_run_output_dir

FileStatus = Literal["cleaned", "dry_run", "skipped", "error"]


@dataclass
class MergeFileSummary:
    source_path: Path
    status: FileStatus
    output_path: Path | None
    metrics: dict[str, int]
    message: str


@dataclass
class MergeRunReport:
    job_name: str
    dry_run: bool
    output_dir: Path | None
    files: list[MergeFileSummary]


@dataclass
class ReconcileFileSummary:
    source_path: Path
    status: FileStatus
    output_path: Path | None
    metrics: dict[str, int]
    message: str


@dataclass
class ReconcileRunReport:
    job_name: str
    dry_run: bool
    output_dir: Path | None
    files: list[ReconcileFileSummary]


def _error_summary(source_path: Path, exc: Exception) -> MergeFileSummary:
    return MergeFileSummary(
        source_path=source_path,
        status="error",
        output_path=None,
        metrics={},
        message=str(exc) or type(exc).__name__,
    )


def _build_audit_log(rows: list[tuple[str, Any]], dry_run: bool) -> pd.DataFrame:
    data = [("dry_run", bool(dry_run))]
    data.extend(rows)
    return pd.DataFrame(data, columns=["key", "value"])


def _merge_audit_rows(result: MergeResult, dry_run: bool) -> list[tuple[str, Any]]:
    rows: list[tuple[str, Any]] = []
    for key, value in result.metrics.items():
        rows.append((key, int(value)))
    return rows


def _reconcile_audit_rows(result: ReconcileResult, dry_run: bool) -> list[tuple[str, Any]]:
    rows: list[tuple[str, Any]] = []
    for key, value in result.metrics.items():
        rows.append((key, int(value)))
    return rows


def _log_batch_runs(
    ledger_path: str | Path,
    *,
    mode: str,
    job_name: str,
    summaries: list[Any],
) -> None:
    success_status = "merged" if mode == "merge" else "reconciled"
    for summary in summaries:
        try:
            digest = sha256_file(summary.source_path)
        except OSError:
            digest = None
        rows_out = summary.metrics.get("total_rows") or summary.metrics.get("total")
        record_run(
            ledger_path,
            mode=mode,
            job_name=job_name,
            source_path=summary.source_path,
            source_sha256=digest,
            status=success_status if summary.status == "cleaned" else summary.status,
            rows_out=rows_out,
            output_path=summary.output_path,
            message=summary.message,
        )


def run_merge_pipeline(
    config: MergeJobConfig,
    *,
    input_path: str | Path | None = None,
    output_base_dir: str | Path = "data/output",
    all_sheets: bool | None = None,
    dry_run: bool = False,
    allow_formulas: bool = False,
    ledger_path: str | Path | None = None,
) -> MergeRunReport:
    """Merge one or more tables into a single dataframe."""
    target = Path(input_path) if input_path else Path(config.source_dir)
    input_files = _collect_input_files(target, config.extensions)
    use_all_sheets = config.all_sheets if all_sheets is None else all_sheets
    protect_formulas = config.protect_formulas and not allow_formulas

    tables: list[tuple[pd.DataFrame, str, str]] = []
    summaries: list[MergeFileSummary] = []
    successful_files: set[Path] = set()

    for file_path in input_files:
        try:
            if file_path.suffix.lower() == ".csv":
                frame, metadata = read_table(
                    file_path,
                    header_row=config.header_row,
                    protect_formulas=protect_formulas,
                )
                tables.append((frame, str(file_path), "CSV"))
            else:
                if use_all_sheets:
                    sheets = read_all_sheets(
                        file_path,
                        header_row=config.header_row,
                        protect_formulas=protect_formulas,
                    )
                    for sheet_name, (frame, _metadata) in sheets.items():
                        tables.append((frame, str(file_path), sheet_name))
                else:
                    frame, metadata = read_table(
                        file_path,
                        header_row=config.header_row,
                        protect_formulas=protect_formulas,
                    )
                    sheet_name = metadata.get("sheet_name") or file_path.stem
                    tables.append((frame, str(file_path), sheet_name))
        except (FormulaProtectionError, FileLockedError) as exc:
            summaries.append(
                MergeFileSummary(
                    source_path=file_path,
                    status="skipped",
                    output_path=None,
                    metrics={},
                    message=str(exc) or type(exc).__name__,
                )
            )
            continue
        except Exception as exc:
            summaries.append(_error_summary(file_path, exc))
            continue
        successful_files.add(file_path)
        status = "dry_run" if dry_run else "cleaned"
        summaries.append(
            MergeFileSummary(
                source_path=file_path,
                status=status,  # type: ignore[arg-type]
                output_path=None,
                metrics={},
                message="Dry run - no files written" if dry_run else "Merged",
            )
        )

    if not tables:
        if ledger_path is not None and not dry_run:
            _log_batch_runs(
                ledger_path,
                mode="merge",
                job_name=config.job_name,
                summaries=summaries,
            )
        return MergeRunReport(
            job_name=config.job_name,
            dry_run=dry_run,
            output_dir=None,
            files=summaries,
        )

    result = merge_tables(
        tables,
        alias_map=config.alias_map,
        drop_columns=config.drop_columns,
        expected_columns=config.expected_columns,
    )

    metrics = {key: int(value) for key, value in result.metrics.items()}
    for summary in summaries:
        if summary.status in {"cleaned", "dry_run"}:
            summary.metrics = metrics
            summary.message = (
                "Dry run - no files written" if dry_run else f"Merged {len(tables)} sources"
            )

    output_dir: Path | None = None
    if not dry_run:
        if not successful_files:
            if ledger_path is not None and not dry_run:
                _log_batch_runs(
                    ledger_path,
                    mode="merge",
                    job_name=config.job_name,
                    summaries=summaries,
                )
            return MergeRunReport(
                job_name=config.job_name,
                dry_run=dry_run,
                output_dir=None,
                files=summaries,
            )
        output_dir = _create_run_output_dir(Path(output_base_dir), config.job_name)
        output_path = output_dir / f"{config.job_name}_merged.xlsx"
        sheets: dict[str, pd.DataFrame] = {
            "Merged_Data": result.df,
            "Source_Summary": result.source_summary,
            "Audit_Log": _build_audit_log(_merge_audit_rows(result, dry_run), dry_run),
        }
        if result.unexpected_columns:
            sheets["Unexpected_Columns"] = pd.DataFrame(
                {"unexpected_columns": result.unexpected_columns}
            )
        write_clean_workbook(output_path, sheets)
        format_workbook(
            output_path,
            build_toc=True,
            table_sheets=["Merged_Data", "Source_Summary"],
        )
        for summary in summaries:
            if summary.status == "cleaned":
                summary.output_path = output_path

    if ledger_path is not None and not dry_run:
        _log_batch_runs(
            ledger_path,
            mode="merge",
            job_name=config.job_name,
            summaries=summaries,
        )

    return MergeRunReport(
        job_name=config.job_name,
        dry_run=dry_run,
        output_dir=output_dir,
        files=summaries,
    )


def run_reconcile_pipeline(
    config: ReconcileJobConfig,
    *,
    file_a: str | Path | None = None,
    file_b: str | Path | None = None,
    output_base_dir: str | Path = "data/output",
    dry_run: bool = False,
    allow_formulas: bool = False,
    ledger_path: str | Path | None = None,
) -> ReconcileRunReport:
    """Reconcile two files."""
    path_a = Path(file_a) if file_a else Path(config.file_a)
    path_b = Path(file_b) if file_b else Path(config.file_b)
    protect_formulas = config.protect_formulas and not allow_formulas

    frame_a, metadata_a = read_table(
        path_a,
        sheet_name=config.sheet_a,
        header_row=0,
        protect_formulas=protect_formulas,
    )
    frame_b, metadata_b = read_table(
        path_b,
        sheet_name=config.sheet_b,
        header_row=0,
        protect_formulas=protect_formulas,
    )

    result = reconcile_dataframes(
        frame_a,
        frame_b,
        key_columns=config.key_columns,
        compare_columns=config.compare_columns,
        label_a=config.label_a,
        label_b=config.label_b,
    )

    metrics = {key: int(value) for key, value in result.metrics.items()}
    summaries = [
        ReconcileFileSummary(
            source_path=path_a,
            status="dry_run" if dry_run else "cleaned",  # type: ignore[arg-type]
            output_path=None,
            metrics=metrics,
            message="Dry run - no files written" if dry_run else "Reconciled",
        ),
        ReconcileFileSummary(
            source_path=path_b,
            status="dry_run" if dry_run else "cleaned",  # type: ignore[arg-type]
            output_path=None,
            metrics=metrics,
            message="Dry run - no files written" if dry_run else "Reconciled",
        ),
    ]

    output_dir: Path | None = None
    if not dry_run:
        output_dir = _create_run_output_dir(Path(output_base_dir), config.job_name)
        output_path = output_dir / f"{config.job_name}_reconciled.xlsx"
        sheets: dict[str, pd.DataFrame] = {
            "Reconcile_Summary": result.summary,
            "Side_By_Side": result.side_by_side,
            "Value_Mismatches": result.value_mismatches,
            "Only_In_A": result.only_in_a,
            "Only_In_B": result.only_in_b,
            "Audit_Log": _build_audit_log(_reconcile_audit_rows(result, dry_run), dry_run),
        }
        if not result.duplicate_or_blank_keys.empty:
            sheets["Key_Warnings"] = result.duplicate_or_blank_keys
        write_clean_workbook(output_path, sheets)
        format_workbook(
            output_path,
            build_toc=True,
            table_sheets=[
                "Reconcile_Summary",
                "Side_By_Side",
                "Value_Mismatches",
                "Only_In_A",
                "Only_In_B",
            ],
        )
        for summary in summaries:
            if summary.status == "cleaned":
                summary.output_path = output_path

    if ledger_path is not None and not dry_run:
        _log_batch_runs(
            ledger_path,
            mode="reconcile",
            job_name=config.job_name,
            summaries=summaries,
        )

    return ReconcileRunReport(
        job_name=config.job_name,
        dry_run=dry_run,
        output_dir=output_dir,
        files=summaries,
    )
