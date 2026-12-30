"""Phase 3 tests: merge, reconcile, status split, and CLI commands."""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

import pandas as pd
import pytest
from typer.testing import CliRunner

from excel_automator.cli import app
from excel_automator.config_models import load_merge_config, load_reconcile_config
from excel_automator.core.merger import merge_tables
from excel_automator.core.reconciler import reconcile_dataframes, split_by_status
from excel_automator.pipelines.batch_pipeline import run_merge_pipeline, run_reconcile_pipeline
from excel_automator.pipelines.clean_pipeline import run_clean_pipeline

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@pytest.fixture(scope="module")
def merge_config() -> object:
    return load_merge_config(CONFIGS_DIR / "merge_monthly.yaml")


@pytest.fixture(scope="module")
def reconcile_config() -> object:
    return load_reconcile_config(CONFIGS_DIR / "reconcile_sample.yaml")


@pytest.fixture(scope="module")
def clean_config() -> object:
    from excel_automator.config_models import load_clean_config

    return load_clean_config(CONFIGS_DIR / "clean_default.yaml")


def test_load_merge_and_reconcile_configs() -> None:
    merge = load_merge_config(CONFIGS_DIR / "merge_monthly.yaml")
    assert merge.job_name == "merge_job"
    assert merge.mode == "merge"
    assert merge.source_dir == "data/inbox/"
    assert merge.extensions == [".xlsx", ".csv"]
    assert merge.all_sheets is False
    assert merge.alias_map["Client Name"] == "full_name"
    assert merge.alias_map["full name"] == "full_name"
    assert merge.alias_map["Email Address"] == "email"
    assert merge.alias_map["Phone Number"] == "phone"
    assert merge.alias_map["Tel"] == "phone"
    assert merge.alias_map["Amount"] == "amount_due"
    assert merge.alias_map["Total Due"] == "amount_due"

    reconcile = load_reconcile_config(CONFIGS_DIR / "reconcile_sample.yaml")
    assert reconcile.job_name == "reconcile_job"
    assert reconcile.mode == "reconcile"
    assert reconcile.file_a == "tests/fixtures/reconcile_a.xlsx"
    assert reconcile.file_b == "tests/fixtures/reconcile_b.xlsx"
    assert reconcile.key_columns == ["id"]
    assert reconcile.compare_columns == ["amount_due", "status"]


def test_merge_all_sheets_maps_headers_and_stamps_source(
    merge_config: object, tmp_path: Path
) -> None:
    report = run_merge_pipeline(
        merge_config,
        input_path=FIXTURES_DIR / "monthly_tabs.xlsx",
        output_base_dir=tmp_path,
        all_sheets=True,
        dry_run=False,
    )
    assert len(report.files) == 1
    summary = report.files[0]
    assert summary.status == "cleaned"
    assert summary.output_path is not None
    assert summary.output_path.is_file()

    output_file = summary.output_path
    with pd.ExcelFile(output_file, engine="openpyxl") as workbook:
        assert workbook.sheet_names[0] == "TOC"
        assert set(workbook.sheet_names) >= {
            "TOC",
            "Merged_Data",
            "Source_Summary",
            "Audit_Log",
        }

    merged = pd.read_excel(output_file, sheet_name="Merged_Data", engine="openpyxl")
    assert merged.shape[0] == 15
    assert list(merged.columns[:7]) == [
        "full_name",
        "email",
        "phone",
        "amount_due",
        "status",
        "_source_file",
        "_source_sheet",
    ]
    assert set(merged["_source_sheet"]) == {"Jan", "Feb", "Mar"}
    assert "Status" not in merged.columns

    source_summary = pd.read_excel(output_file, sheet_name="Source_Summary", engine="openpyxl")
    assert source_summary.shape[0] == 3
    assert list(source_summary.columns[:4]) == [
        "source_file",
        "source_sheet",
        "rows_in",
        "columns_mapped",
    ]
    assert source_summary["source_sheet"].tolist() == ["Jan", "Feb", "Mar"]
    assert source_summary["rows_in"].tolist() == [5, 5, 5]


def test_merge_batch_folder_skips_formula_and_lock_file(
    merge_config: object, tmp_path: Path
) -> None:
    batch = tmp_path / "batch"
    batch.mkdir()
    shutil.copy2(FIXTURES_DIR / "messy_clients.csv", batch / "messy_clients.csv")
    shutil.copy2(FIXTURES_DIR / "formula_protected.xlsx", batch / "formula_protected.xlsx")
    shutil.copy2(FIXTURES_DIR / "messy_clients.xlsx", batch / "~$temp.xlsx")

    report = run_merge_pipeline(
        merge_config,
        input_path=batch,
        output_base_dir=tmp_path / "out",
        dry_run=False,
    )

    names = [summary.source_path.name for summary in report.files]
    assert names == ["formula_protected.xlsx", "messy_clients.csv"]
    assert "~$temp.xlsx" not in names

    by_name = {summary.source_path.name: summary for summary in report.files}
    assert by_name["formula_protected.xlsx"].status == "skipped"
    assert by_name["formula_protected.xlsx"].output_path is None
    assert by_name["messy_clients.csv"].status == "cleaned"
    assert by_name["messy_clients.csv"].output_path is not None
    assert by_name["messy_clients.csv"].output_path.is_file()

    output_file = by_name["messy_clients.csv"].output_path
    assert output_file is not None
    merged = pd.read_excel(output_file, sheet_name="Merged_Data", engine="openpyxl")
    assert merged.shape[0] == 10
    assert "René Dupont" in set(merged["full_name"].dropna().tolist())


def test_merge_unexpected_columns_are_preserved() -> None:
    df_a = pd.DataFrame({"full_name": ["A"], "extra": ["x"]})
    df_b = pd.DataFrame({"full_name": ["B"]})
    result = merge_tables(
        [(df_a, "a.xlsx", "S1"), (df_b, "b.xlsx", "S2")],
        expected_columns=["full_name"],
    )
    assert "extra" in result.unexpected_columns
    assert result.unexpected_columns == ["extra"]
    assert "extra" in result.df.columns
    assert result.metrics["unexpected_column_count"] == 1


def test_reconcile_pipeline_fixture_results(reconcile_config: object, tmp_path: Path) -> None:
    report = run_reconcile_pipeline(
        reconcile_config,
        output_base_dir=tmp_path,
        dry_run=False,
    )
    assert len(report.files) == 2
    assert all(summary.status == "cleaned" for summary in report.files)

    output_file = report.files[0].output_path
    assert output_file is not None
    assert output_file.is_file()

    with pd.ExcelFile(output_file, engine="openpyxl") as workbook:
        assert workbook.sheet_names[0] == "TOC"
        assert set(workbook.sheet_names) >= {
            "TOC",
            "Reconcile_Summary",
            "Side_By_Side",
            "Value_Mismatches",
            "Only_In_A",
            "Only_In_B",
            "Audit_Log",
        }

    summary = pd.read_excel(output_file, sheet_name="Reconcile_Summary", engine="openpyxl")
    assert summary["status"].tolist() == [
        "Matched",
        "Only_In_A",
        "Only_In_B",
        "Value_Mismatch",
        "Total",
    ]
    assert summary["count"].tolist() == [6, 2, 2, 2, 12]

    mismatches = pd.read_excel(output_file, sheet_name="Value_Mismatches", engine="openpyxl")
    assert len(mismatches) == 2
    assert set(mismatches["column"]) == {"amount_due", "status"}
    assert set(mismatches["key"]) == {7, 8}

    only_a = pd.read_excel(output_file, sheet_name="Only_In_A", engine="openpyxl")
    only_b = pd.read_excel(output_file, sheet_name="Only_In_B", engine="openpyxl")
    assert len(only_a) == 2
    assert len(only_b) == 2


def test_reconcile_composite_key_duplicate_and_blank() -> None:
    df_a = pd.DataFrame(
        {
            "k1": ["A", "A", ""],
            "k2": ["1", "1", "2"],
            "value_a": ["x", "y", "z"],
        }
    )
    df_b = pd.DataFrame(
        {
            "k1": ["A", "B"],
            "k2": ["1", "3"],
            "value_a": ["x", "q"],
        }
    )
    result = reconcile_dataframes(
        df_a,
        df_b,
        key_columns=["k1", "k2"],
        compare_columns=["value_a"],
    )
    assert result.metrics["total"] == 2
    assert result.metrics["Matched"] == 1
    assert result.metrics["Only_In_B"] == 1
    assert result.metrics["Only_In_A"] == 0
    assert result.metrics["Value_Mismatch"] == 0
    assert result.metrics["duplicate_or_blank"] == 2
    assert len(result.duplicate_or_blank_keys) == 2
    assert len(result.value_mismatches) == 0
    assert len(result.only_in_b) == 1


def test_split_by_status() -> None:
    df = pd.DataFrame({"status": ["Paid", "Closed", "Pending", "Paid"]})
    active, archive = split_by_status(df, column="status", values=["Paid", "Closed"])
    assert len(active) == 1
    assert active.iloc[0]["status"] == "Pending"
    assert len(archive) == 3
    assert set(archive["status"]) == {"Paid", "Closed"}


def test_clean_pipeline_outputs_active_and_archive_tabs(clean_config: object, tmp_path: Path) -> None:
    report = run_clean_pipeline(
        clean_config,
        input_path=FIXTURES_DIR / "messy_clients.xlsx",
        output_base_dir=tmp_path,
        dry_run=False,
    )
    assert report.output_dir is not None
    output_file = report.files[0].output_path
    assert output_file is not None
    assert output_file.is_file()

    with pd.ExcelFile(output_file, engine="openpyxl") as workbook:
        assert set(workbook.sheet_names) >= {
            "Cleaned_Data",
            "Review_Queue",
            "Exact_Duplicates",
            "Audit_Log",
            "Active",
            "Archive",
        }
    active = pd.read_excel(output_file, sheet_name="Active", engine="openpyxl")
    archive = pd.read_excel(output_file, sheet_name="Archive", engine="openpyxl")
    assert len(active) == 11
    assert len(archive) == 10
    assert set(archive["status"]) == {"Paid", "Closed"}


def test_fixture_hashes_unchanged(tmp_path: Path) -> None:
    fixture_files = sorted(path for path in FIXTURES_DIR.iterdir() if path.is_file())
    before = {path: _sha256(path) for path in fixture_files}

    merge_config = load_merge_config(CONFIGS_DIR / "merge_monthly.yaml")
    run_merge_pipeline(
        merge_config,
        input_path=FIXTURES_DIR / "monthly_tabs.xlsx",
        output_base_dir=tmp_path,
        all_sheets=True,
        dry_run=False,
    )

    reconcile_config = load_reconcile_config(CONFIGS_DIR / "reconcile_sample.yaml")
    run_reconcile_pipeline(
        reconcile_config,
        output_base_dir=tmp_path,
        dry_run=False,
    )

    for path in fixture_files:
        assert _sha256(path) == before[path]


def test_cli_merge_and_reconcile_dry_run(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.chdir(ROOT)
    runner = CliRunner()
    result = runner.invoke(
        app,
        [
            "merge",
            "--config",
            "configs/merge_monthly.yaml",
            "--input",
            "tests/fixtures/monthly_tabs.xlsx",
            "--all-sheets",
            "--dry-run",
            "--output-dir",
            str(tmp_path),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "DRY RUN - no files written" in result.output

    result = runner.invoke(
        app,
        [
            "reconcile",
            "--config",
            "configs/reconcile_sample.yaml",
            "--dry-run",
            "--output-dir",
            str(tmp_path),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "DRY RUN - no files written" in result.output
