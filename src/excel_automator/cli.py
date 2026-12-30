from pathlib import Path
from typing import Optional

import typer
from rich.console import Console
from rich.table import Table

from excel_automator.config_models import (
    load_clean_config,
    load_merge_config,
    load_reconcile_config,
)
from excel_automator.adapters.run_ledger import list_runs
from excel_automator.pipelines.batch_pipeline import run_merge_pipeline, run_reconcile_pipeline
from excel_automator.pipelines.clean_pipeline import run_clean_pipeline

app = typer.Typer(no_args_is_help=True)


@app.callback()
def main() -> None:
    """Automate messy Excel and CSV workflows."""


@app.command()
def version() -> None:
    """Print the package version."""
    typer.echo("excel-automator 0.1.0")


def _metric_or_dash(summary, key: str) -> str:
    value = summary.metrics.get(key)
    return str(value) if value is not None else "-"


@app.command()
def clean(
    config: Path = typer.Option(
        Path("configs/clean_default.yaml"),
        "--config",
        "-c",
        help="Path to the clean job YAML configuration.",
    ),
    input_path: Optional[Path] = typer.Option(
        None,
        "--input",
        "-i",
        help="Optional input file or folder overriding config.input.path.",
    ),
    output_dir: Path = typer.Option(
        Path("data/output"),
        "--output-dir",
        "-o",
        help="Base directory for timestamped output folders.",
    ),
    dry_run: bool = typer.Option(
        False,
        "--dry-run",
        help="Preview cleaning metrics without creating folders or writing files.",
    ),
    allow_formulas: bool = typer.Option(
        False,
        "--allow-formulas",
        help="Allow reading workbooks that contain formulas.",
    ),
    pdf_engine: Optional[str] = typer.Option(
        None,
        "--pdf-engine",
        help="PDF engine override: none, reportlab, or excel-com.",
    ),
    statements: bool = typer.Option(
        False,
        "--statements",
        help="Generate a per-record client statement packets PDF.",
    ),
    ledger_db: Path = typer.Option(
        Path("data/run_ledger.db"),
        "--ledger-db",
        help="SQLite ledger database for run history and SHA-256 tracking.",
    ),
    no_ledger: bool = typer.Option(
        False,
        "--no-ledger",
        help="Disable SQLite ledger logging for this run.",
    ),
    move_files: bool = typer.Option(
        False,
        "--move-files",
        help="Route files inbox -> processing -> processed/quarantine.",
    ),
    skip_seen: bool = typer.Option(
        False,
        "--skip-seen",
        help="Skip files whose SHA-256 already appears in the ledger.",
    ),
    notify: bool = typer.Option(
        False,
        "--notify",
        help="Send an opt-in email summary when SMTP is configured in .env.",
    ),
) -> None:
    """Clean, deduplicate, and audit a spreadsheet or a folder of spreadsheets."""
    console = Console()
    if not console.is_terminal and console.width < 140:
        console = Console(width=140)
    try:
        if pdf_engine is not None and pdf_engine not in {"none", "reportlab", "excel-com"}:
            raise ValueError(
                f"Unsupported pdf_engine {pdf_engine!r}; expected none, reportlab, or excel-com"
            )
        job_config = load_clean_config(config)
        report = run_clean_pipeline(
            job_config,
            input_path=input_path,
            output_base_dir=output_dir,
            dry_run=dry_run,
            allow_formulas=allow_formulas,
            pdf_engine=pdf_engine,
            generate_statements=statements,
            ledger_path=None if no_ledger else ledger_db,
            move_files=move_files,
            skip_seen=skip_seen,
            notify=notify,
        )
    except (FileNotFoundError, ValueError) as exc:
        console.print(f"Error: {exc}", style="red", markup=False)
        raise typer.Exit(code=1) from exc
    except Exception as exc:
        message = str(exc).strip() or type(exc).__name__
        console.print(f"Error: {message}", style="red", markup=False)
        raise typer.Exit(code=1) from exc

    table = Table(title=f"Clean run: {report.job_name}")
    table.add_column("File", no_wrap=True)
    table.add_column("Status", no_wrap=True)
    table.add_column("Rows In", justify="right", no_wrap=True)
    table.add_column("Rows Out", justify="right", no_wrap=True)
    table.add_column("Exact Dupes", justify="right", no_wrap=True)
    table.add_column("Fuzzy Review", justify="right", no_wrap=True)
    table.add_column("Issues", justify="right", no_wrap=True)
    table.add_column("Message", overflow="fold")

    for summary in report.files:
        has_metrics = summary.status in {"cleaned", "dry_run"}
        if has_metrics:
            rows_in = _metric_or_dash(summary, "rows_in")
            rows_out = _metric_or_dash(summary, "rows_out")
            exact_dupes = _metric_or_dash(summary, "exact_removed_count")
            fuzzy_review = str(summary.fuzzy_row_count)
            issues = str(summary.review_issue_count)
        else:
            rows_in = rows_out = exact_dupes = fuzzy_review = issues = "-"
        table.add_row(
            summary.source_path.name,
            summary.status,
            rows_in,
            rows_out,
            exact_dupes,
            fuzzy_review,
            issues,
            summary.message,
        )

    console.print(table)

    if report.dry_run:
        console.print("[DRY RUN - no files written]", style="yellow", markup=False)
    elif report.output_dir is not None:
        console.print(f"Output folder: {report.output_dir}")
    else:
        console.print("No output folder created - no files were cleaned.")

    for summary in report.files:
        for pdf_path in summary.pdf_paths:
            console.print(f"PDF: {pdf_path}")

    if report.files and all(item.status == "error" for item in report.files):
        raise typer.Exit(code=1)


@app.command()
def merge(
    config: Path = typer.Option(
        Path("configs/merge_monthly.yaml"),
        "--config",
        "-c",
        help="Path to the merge job YAML configuration.",
    ),
    input_path: Optional[Path] = typer.Option(
        None,
        "--input",
        "-i",
        help="Optional input file or folder overriding config.source_dir.",
    ),
    output_dir: Path = typer.Option(
        Path("data/output"),
        "--output-dir",
        "-o",
        help="Base directory for timestamped output folders.",
    ),
    all_sheets: bool = typer.Option(
        False,
        "--all-sheets",
        help="Read every sheet of each Excel source.",
    ),
    dry_run: bool = typer.Option(
        False,
        "--dry-run",
        help="Preview merge metrics without creating folders or writing files.",
    ),
    allow_formulas: bool = typer.Option(
        False,
        "--allow-formulas",
        help="Allow reading workbooks that contain formulas.",
    ),
    ledger_db: Path = typer.Option(
        Path("data/run_ledger.db"),
        "--ledger-db",
        help="SQLite ledger database for run history.",
    ),
    no_ledger: bool = typer.Option(
        False,
        "--no-ledger",
        help="Disable SQLite ledger logging for this run.",
    ),
) -> None:
    """Merge spreadsheets, CSVs, or all sheets of an Excel file."""
    console = Console()
    if not console.is_terminal and console.width < 140:
        console = Console(width=140)
    try:
        job_config = load_merge_config(config)
        report = run_merge_pipeline(
            job_config,
            input_path=input_path,
            output_base_dir=output_dir,
            all_sheets=all_sheets,
            dry_run=dry_run,
            allow_formulas=allow_formulas,
            ledger_path=None if no_ledger else ledger_db,
        )
    except (FileNotFoundError, ValueError) as exc:
        console.print(f"Error: {exc}", style="red", markup=False)
        raise typer.Exit(code=1) from exc
    except Exception as exc:
        message = str(exc).strip() or type(exc).__name__
        console.print(f"Error: {message}", style="red", markup=False)
        raise typer.Exit(code=1) from exc

    table = Table(title=f"Merge run: {report.job_name}")
    table.add_column("File", no_wrap=True)
    table.add_column("Status", no_wrap=True)
    table.add_column("Sources", justify="right", no_wrap=True)
    table.add_column("Rows", justify="right", no_wrap=True)
    table.add_column("Cols", justify="right", no_wrap=True)
    table.add_column("Unexpected", justify="right", no_wrap=True)
    table.add_column("Message", overflow="fold")
    for summary in report.files:
        table.add_row(
            summary.source_path.name,
            summary.status,
            _metric_or_dash(summary, "sources_merged"),
            _metric_or_dash(summary, "total_rows"),
            _metric_or_dash(summary, "total_columns"),
            _metric_or_dash(summary, "unexpected_column_count"),
            summary.message,
        )
    console.print(table)

    if report.dry_run:
        console.print("[DRY RUN - no files written]", style="yellow", markup=False)
    elif report.output_dir is not None:
        console.print(f"Output folder: {report.output_dir}")
    else:
        console.print("No output folder created - no files were merged.")

    if report.files and all(item.status == "error" for item in report.files):
        raise typer.Exit(code=1)


@app.command()
def reconcile(
    config: Path = typer.Option(
        Path("configs/reconcile_sample.yaml"),
        "--config",
        "-c",
        help="Path to the reconcile job YAML configuration.",
    ),
    file_a: Optional[Path] = typer.Option(
        None,
        "--file-a",
        help="Optional override for the first input file.",
    ),
    file_b: Optional[Path] = typer.Option(
        None,
        "--file-b",
        help="Optional override for the second input file.",
    ),
    output_dir: Path = typer.Option(
        Path("data/output"),
        "--output-dir",
        "-o",
        help="Base directory for timestamped output folders.",
    ),
    dry_run: bool = typer.Option(
        False,
        "--dry-run",
        help="Preview reconciliation metrics without creating folders or writing files.",
    ),
    allow_formulas: bool = typer.Option(
        False,
        "--allow-formulas",
        help="Allow reading workbooks that contain formulas.",
    ),
    ledger_db: Path = typer.Option(
        Path("data/run_ledger.db"),
        "--ledger-db",
        help="SQLite ledger database for run history.",
    ),
    no_ledger: bool = typer.Option(
        False,
        "--no-ledger",
        help="Disable SQLite ledger logging for this run.",
    ),
) -> None:
    """Reconcile two spreadsheets on shared keys."""
    console = Console()
    if not console.is_terminal and console.width < 140:
        console = Console(width=140)
    try:
        job_config = load_reconcile_config(config)
        report = run_reconcile_pipeline(
            job_config,
            file_a=file_a,
            file_b=file_b,
            output_base_dir=output_dir,
            dry_run=dry_run,
            allow_formulas=allow_formulas,
            ledger_path=None if no_ledger else ledger_db,
        )
    except (FileNotFoundError, ValueError) as exc:
        console.print(f"Error: {exc}", style="red", markup=False)
        raise typer.Exit(code=1) from exc
    except Exception as exc:
        message = str(exc).strip() or type(exc).__name__
        console.print(f"Error: {message}", style="red", markup=False)
        raise typer.Exit(code=1) from exc

    table = Table(title=f"Reconcile run: {report.job_name}")
    table.add_column("Pair", overflow="fold")
    table.add_column("Status", no_wrap=True)
    table.add_column("Total", justify="right", no_wrap=True)
    table.add_column("Matched", justify="right", no_wrap=True)
    table.add_column("Only A", justify="right", no_wrap=True)
    table.add_column("Only B", justify="right", no_wrap=True)
    table.add_column("Diffs", justify="right", no_wrap=True)
    table.add_column("Warnings", justify="right", no_wrap=True)
    table.add_column("Message", overflow="fold", min_width=24)
    primary = report.files[0] if report.files else None
    if primary is not None:
        pair = (
            f"{report.files[0].source_path.name} vs {report.files[1].source_path.name}"
            if len(report.files) > 1
            else report.files[0].source_path.name
        )
        table.add_row(
            pair,
            primary.status,
            _metric_or_dash(primary, "total"),
            _metric_or_dash(primary, "Matched"),
            _metric_or_dash(primary, "Only_In_A"),
            _metric_or_dash(primary, "Only_In_B"),
            _metric_or_dash(primary, "Value_Mismatch"),
            _metric_or_dash(primary, "duplicate_or_blank"),
            primary.message,
        )
    console.print(table)

    if report.dry_run:
        console.print("[DRY RUN - no files written]", style="yellow", markup=False)
    elif report.output_dir is not None:
        console.print(f"Output folder: {report.output_dir}")
    else:
        console.print("No output folder created - no files were reconciled.")

    if report.files and all(item.status == "error" for item in report.files):
        raise typer.Exit(code=1)


@app.command()
def history(
    ledger_db: Path = typer.Option(
        Path("data/run_ledger.db"),
        "--ledger-db",
        help="SQLite ledger database to read.",
    ),
    limit: int = typer.Option(20, "--limit", help="Maximum number of recent runs."),
    mode: Optional[str] = typer.Option(
        None,
        "--mode",
        help="Filter by mode: clean, merge, or reconcile.",
    ),
) -> None:
    """Show recent runs recorded in the SQLite ledger."""
    console = Console()
    if not console.is_terminal and console.width < 140:
        console = Console(width=140)
    try:
        if mode is not None and mode not in {"clean", "merge", "reconcile"}:
            raise ValueError(f"Unsupported mode {mode!r}; expected clean, merge, or reconcile")
        rows = list_runs(ledger_db, limit=limit, mode=mode)
    except (FileNotFoundError, ValueError) as exc:
        console.print(f"Error: {exc}", style="red", markup=False)
        raise typer.Exit(code=1) from exc
    except Exception as exc:
        message = str(exc).strip() or type(exc).__name__
        console.print(f"Error: {message}", style="red", markup=False)
        raise typer.Exit(code=1) from exc

    if not rows:
        console.print("No recorded runs yet.")
        return

    table = Table(title="Run history")
    for column in ("ID", "Run At", "Mode", "Job", "Source", "Status", "In", "Out", "Output"):
        table.add_column(column, no_wrap=(column not in {"Source", "Output"}))
    for row in rows:
        source = row.get("source_path")
        output = row.get("output_path")
        table.add_row(
            str(row.get("id") if row.get("id") is not None else "-"),
            str(row.get("run_at") or "-"),
            str(row.get("mode") or "-"),
            str(row.get("job_name") or "-"),
            Path(source).name if source else "-",
            str(row.get("status") or "-"),
            str(row.get("rows_in") if row.get("rows_in") is not None else "-"),
            str(row.get("rows_out") if row.get("rows_out") is not None else "-"),
            Path(output).name if output else "-",
        )
    console.print(table)


if __name__ == "__main__":
    app()
