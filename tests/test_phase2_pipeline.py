"""Phase 2B tests: clean pipeline orchestration and CLI clean command."""

from __future__ import annotations

import hashlib
import re
import shutil
from pathlib import Path

import pandas as pd
import pytest
from typer.testing import CliRunner

from excel_automator.cli import app
from excel_automator.config_models import CleanJobConfig, load_clean_config
from excel_automator.pipelines.clean_pipeline import (
    CleanRunReport,
    FileCleanSummary,
    run_clean_pipeline,
)

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"

EXPECTED_DRY_RUN_METRICS = {
        "rows_in": 25,
        "rows_out": 21,
        "blank_rows_removed": 2,
        "blank_cols_removed": 1,
        "whitespace_cells_cleaned": 11,
        "casing_cells_changed": 10,
        "dates_parsed": 45,
        "dates_flagged": 1,
        "currency_parsed": 38,
        "currency_flagged": 0,
        "phones_normalized": 22,
        "phones_flagged": 1,
        "active_rows": 11,
        "archived_rows": 10,
        "exact_removed_count": 2,
    "fuzzy_group_count": 4,
    "fuzzy_candidate_rows": 8,
}


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@pytest.fixture(scope="module")
def clean_config() -> CleanJobConfig:
    return load_clean_config(CONFIGS_DIR / "clean_default.yaml")


@pytest.fixture()
def runner(monkeypatch: pytest.MonkeyPatch) -> CliRunner:
    monkeypatch.chdir(ROOT)
    return CliRunner()


# ---------------------------------------------------------------------------
# Pipeline: dry run
# ---------------------------------------------------------------------------


def test_dry_run_writes_nothing_and_reports_metrics(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    output_base = tmp_path / "would_be_output"
    report = run_clean_pipeline(
        clean_config,
        input_path=FIXTURES_DIR / "messy_clients.xlsx",
        output_base_dir=output_base,
        dry_run=True,
    )

    assert isinstance(report, CleanRunReport)
    assert report.job_name == "default_cleanup"
    assert report.dry_run is True
    assert report.output_dir is None
    assert not output_base.exists()
    assert list(tmp_path.iterdir()) == []

    assert len(report.files) == 1
    summary = report.files[0]
    assert isinstance(summary, FileCleanSummary)
    assert summary.source_path == FIXTURES_DIR / "messy_clients.xlsx"
    assert summary.status == "dry_run"
    assert summary.output_path is None
    assert summary.metrics == EXPECTED_DRY_RUN_METRICS
    assert summary.review_issue_count == 2
    assert summary.fuzzy_row_count == 8
    assert "no files written" in summary.message.lower()

    assert summary.metrics["exact_removed_count"] == 2
    assert summary.metrics["fuzzy_group_count"] == 4
    assert summary.metrics["fuzzy_candidate_rows"] == 8
    assert summary.metrics["dates_flagged"] == 1
    assert summary.metrics["phones_flagged"] == 1


# ---------------------------------------------------------------------------
# Pipeline: real run
# ---------------------------------------------------------------------------


def test_real_run_creates_timestamped_workbook_and_keeps_source_intact(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    source = FIXTURES_DIR / "messy_clients.xlsx"
    hash_before = _sha256(source)

    output_base = tmp_path / "output"
    report = run_clean_pipeline(
        clean_config,
        input_path=source,
        output_base_dir=output_base,
        dry_run=False,
    )

    assert report.dry_run is False
    assert report.output_dir is not None
    assert report.output_dir.parent == output_base
    assert re.fullmatch(
        r"\d{8}_\d{6}_default_cleanup(_\d+)?", report.output_dir.name
    )
    assert report.output_dir.is_dir()
    assert len(list(output_base.iterdir())) == 1

    summary = report.files[0]
    assert summary.status == "cleaned"
    output_file = report.output_dir / "messy_clients_cleaned.xlsx"
    assert summary.output_path == output_file
    assert output_file.is_file()
    assert summary.metrics == EXPECTED_DRY_RUN_METRICS
    assert summary.review_issue_count == 2
    assert summary.fuzzy_row_count == 8

    with pd.ExcelFile(output_file, engine="openpyxl") as workbook:
        assert workbook.sheet_names[0] == "TOC"
        assert set(workbook.sheet_names) >= {
            "TOC",
            "Cleaned_Data",
            "Review_Queue",
            "Exact_Duplicates",
            "Audit_Log",
            "Summary_KPI",
            "Active",
            "Archive",
        }

    cleaned = pd.read_excel(output_file, sheet_name="Cleaned_Data", engine="openpyxl")
    review = pd.read_excel(output_file, sheet_name="Review_Queue", engine="openpyxl")
    exact = pd.read_excel(output_file, sheet_name="Exact_Duplicates", engine="openpyxl")
    audit = pd.read_excel(output_file, sheet_name="Audit_Log", engine="openpyxl")

    assert len(cleaned) == 21
    assert "unused_blank_col" not in cleaned.columns
    assert len(exact) == 2
    assert set(exact["email"]) == {"jane.doe@example.com", "mary.otieno@example.com"}

    assert len(review) == 10
    assert set(review["issue_type"]) == {
        "invalid_date",
        "invalid_phone",
        "fuzzy_duplicate",
    }
    for column in [
        "row_index",
        "issue_type",
        "column",
        "original_value",
        "suggested_value",
        "details",
        "match_group_id",
        "similarity_score",
        "full_name",
        "id",
        "email",
    ]:
        assert column in review.columns

    assert list(audit.columns[:2]) == ["key", "value"]
    audit_map = dict(zip(audit["key"].tolist(), audit["value"].tolist()))
    expected_keys = {
        "source_path",
        "file_type",
        "encoding",
        "formula_count",
        "dry_run",
        *EXPECTED_DRY_RUN_METRICS.keys(),
    }
    assert expected_keys.issubset(audit_map.keys())
    assert str(audit_map["source_path"]).endswith("messy_clients.xlsx")
    assert audit_map["file_type"] == "xlsx"
    assert int(audit_map["formula_count"]) == 0
    assert bool(audit_map["dry_run"]) is False
    assert int(audit_map["rows_in"]) == 25
    assert int(audit_map["exact_removed_count"]) == 2
    active = pd.read_excel(output_file, sheet_name="Active", engine="openpyxl")
    archive = pd.read_excel(output_file, sheet_name="Archive", engine="openpyxl")
    assert len(active) == 11
    assert len(archive) == 10
    assert set(archive["status"]) == {"Paid", "Closed"}

    assert _sha256(source) == hash_before


def test_run_output_folder_collision_gets_numeric_suffix(
    clean_config: CleanJobConfig, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from datetime import datetime as real_datetime

    from excel_automator.pipelines import clean_pipeline

    class FrozenDateTime:
        @classmethod
        def now(cls) -> real_datetime:
            return real_datetime(2026, 1, 2, 3, 4, 5)

    monkeypatch.setattr(clean_pipeline, "datetime", FrozenDateTime)
    source = FIXTURES_DIR / "messy_clients.xlsx"
    output_base = tmp_path / "out"

    first = run_clean_pipeline(
        clean_config, input_path=source, output_base_dir=output_base
    )
    second = run_clean_pipeline(
        clean_config, input_path=source, output_base_dir=output_base
    )

    assert first.output_dir is not None and second.output_dir is not None
    assert first.output_dir.name == "20260102_030405_default_cleanup"
    assert second.output_dir.name == "20260102_030405_default_cleanup_1"
    assert first.output_dir != second.output_dir


# ---------------------------------------------------------------------------
# Pipeline: formula protection
# ---------------------------------------------------------------------------


def test_formula_workbook_is_skipped_by_default(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    output_base = tmp_path / "out"
    report = run_clean_pipeline(
        clean_config,
        input_path=FIXTURES_DIR / "formula_protected.xlsx",
        output_base_dir=output_base,
        dry_run=False,
    )

    assert report.output_dir is None
    assert not output_base.exists()
    assert len(report.files) == 1
    summary = report.files[0]
    assert summary.status == "skipped"
    assert summary.output_path is None
    assert summary.metrics == {}
    assert summary.review_issue_count == 0
    assert summary.fuzzy_row_count == 0
    assert "formula" in summary.message.lower()
    assert "6" in summary.message


def test_formula_workbook_processes_when_allowed(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    output_base = tmp_path / "out"
    report = run_clean_pipeline(
        clean_config,
        input_path=FIXTURES_DIR / "formula_protected.xlsx",
        output_base_dir=output_base,
        dry_run=False,
        allow_formulas=True,
    )

    assert report.output_dir is not None
    summary = report.files[0]
    assert summary.status == "cleaned"
    assert summary.output_path is not None
    assert summary.output_path.is_file()
    assert summary.output_path.name == "formula_protected_cleaned.xlsx"
    assert summary.metrics["rows_in"] == 6
    assert summary.metrics["rows_out"] == 6
    assert summary.metrics["exact_removed_count"] == 0
    assert summary.metrics["fuzzy_candidate_rows"] == 0

    cleaned = pd.read_excel(summary.output_path, sheet_name="Cleaned_Data", engine="openpyxl")
    audit = pd.read_excel(summary.output_path, sheet_name="Audit_Log", engine="openpyxl")
    assert len(cleaned) == 6
    audit_map = dict(zip(audit["key"].tolist(), audit["value"].tolist()))
    assert int(audit_map["formula_count"]) == 6
    assert bool(audit_map["dry_run"]) is False


# ---------------------------------------------------------------------------
# Pipeline: directory batch and isolation
# ---------------------------------------------------------------------------


def test_mixed_folder_skips_formula_and_lock_file_but_cleans_csv(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    batch = tmp_path / "batch"
    batch.mkdir()
    shutil.copy2(FIXTURES_DIR / "messy_clients.csv", batch / "messy_clients.csv")
    shutil.copy2(
        FIXTURES_DIR / "formula_protected.xlsx", batch / "formula_protected.xlsx"
    )
    shutil.copy2(FIXTURES_DIR / "messy_clients.xlsx", batch / "~$temp.xlsx")

    output_base = tmp_path / "out"
    report = run_clean_pipeline(
        clean_config,
        input_path=batch,
        output_base_dir=output_base,
        dry_run=False,
    )

    names = [summary.source_path.name for summary in report.files]
    assert names == ["formula_protected.xlsx", "messy_clients.csv"]
    assert "~$temp.xlsx" not in names

    by_name = {summary.source_path.name: summary for summary in report.files}
    formula_summary = by_name["formula_protected.xlsx"]
    csv_summary = by_name["messy_clients.csv"]

    assert formula_summary.status == "skipped"
    assert formula_summary.output_path is None

    assert csv_summary.status == "cleaned"
    assert csv_summary.metrics["rows_in"] == 10
    assert csv_summary.metrics["rows_out"] == 10
    assert csv_summary.metrics["exact_removed_count"] == 0
    assert csv_summary.metrics["fuzzy_group_count"] == 0
    assert csv_summary.review_issue_count == 0
    assert csv_summary.fuzzy_row_count == 0
    assert csv_summary.output_path == (
        report.output_dir / "messy_clients_cleaned.xlsx"  # type: ignore[operator]
    )
    assert csv_summary.output_path is not None
    assert csv_summary.output_path.is_file()

    assert report.output_dir is not None
    names = {path.name for path in report.output_dir.iterdir()}
    assert "messy_clients_cleaned.xlsx" in names
    assert "charts" in names
    with pd.ExcelFile(csv_summary.output_path, engine="openpyxl") as workbook:
        assert workbook.sheet_names[0] == "TOC"
        assert set(workbook.sheet_names) >= {
            "TOC",
            "Cleaned_Data",
            "Review_Queue",
            "Exact_Duplicates",
            "Audit_Log",
            "Summary_KPI",
            "Active",
            "Archive",
        }
    audit = pd.read_excel(csv_summary.output_path, sheet_name="Audit_Log", engine="openpyxl")
    audit_map = dict(zip(audit["key"].tolist(), audit["value"].tolist()))
    assert audit_map["encoding"] == "cp1252"
    assert audit_map["file_type"] == "csv"


def test_bad_file_error_does_not_abort_batch(
    clean_config: CleanJobConfig, tmp_path: Path
) -> None:
    batch = tmp_path / "batch"
    batch.mkdir()
    (batch / "broken.xlsx").write_bytes(b"this is not a valid xlsx file")
    shutil.copy2(FIXTURES_DIR / "messy_clients.csv", batch / "messy_clients.csv")

    report = run_clean_pipeline(
        clean_config,
        input_path=batch,
        output_base_dir=tmp_path / "out",
        dry_run=False,
    )

    by_name = {summary.source_path.name: summary for summary in report.files}
    assert by_name["broken.xlsx"].status == "error"
    assert by_name["broken.xlsx"].output_path is None
    assert by_name["broken.xlsx"].message
    assert by_name["messy_clients.csv"].status == "cleaned"
    assert by_name["messy_clients.csv"].output_path is not None
    assert by_name["messy_clients.csv"].output_path.is_file()


def test_missing_input_path_raises(clean_config: CleanJobConfig, tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        run_clean_pipeline(
            clean_config,
            input_path=tmp_path / "does_not_exist.xlsx",
            output_base_dir=tmp_path / "out",
            dry_run=True,
        )
    assert not (tmp_path / "out").exists()


# ---------------------------------------------------------------------------
# CLI smoke tests
# ---------------------------------------------------------------------------


def test_cli_clean_dry_run(runner: CliRunner, tmp_path: Path) -> None:
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            "configs/clean_default.yaml",
            "--input",
            "tests/fixtures/messy_clients.xlsx",
            "--output-dir",
            str(tmp_path),
            "--dry-run",
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "DRY RUN - no files written" in result.output
    assert "messy_clients.xlsx" in result.output
    assert "dry_run" in result.output
    assert "default_cleanup" in result.output
    assert list(tmp_path.iterdir()) == []


def test_cli_clean_real_run(runner: CliRunner, tmp_path: Path) -> None:
    output_base = tmp_path / "out"
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            "configs/clean_default.yaml",
            "--input",
            "tests/fixtures/messy_clients.xlsx",
            "--output-dir",
            str(output_base),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "Output folder:" in result.output
    assert "DRY RUN" not in result.output
    assert "cleaned" in result.output
    assert output_base.is_dir()
    run_dirs = list(output_base.iterdir())
    assert len(run_dirs) == 1
    assert (run_dirs[0] / "messy_clients_cleaned.xlsx").is_file()


def test_cli_clean_missing_config_exits_non_zero(
    runner: CliRunner, tmp_path: Path
) -> None:
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            str(tmp_path / "missing.yaml"),
            "--input",
            str(FIXTURES_DIR / "messy_clients.xlsx"),
            "--output-dir",
            str(tmp_path / "out"),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 1
    assert "Error" in result.output


def test_cli_clean_missing_input_exits_non_zero(
    runner: CliRunner, tmp_path: Path
) -> None:
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            str(CONFIGS_DIR / "clean_default.yaml"),
            "--input",
            str(tmp_path / "missing.xlsx"),
            "--output-dir",
            str(tmp_path / "out"),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 1
    assert "Error" in result.output


def test_cli_clean_all_files_error_exits_non_zero(
    runner: CliRunner, tmp_path: Path
) -> None:
    bad = tmp_path / "broken.xlsx"
    bad.write_bytes(b"not a zip workbook")
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            str(CONFIGS_DIR / "clean_default.yaml"),
            "--input",
            str(bad),
            "--output-dir",
            str(tmp_path / "out"),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 1
    assert "error" in result.output.lower()
    assert not (tmp_path / "out").exists()


def test_cli_clean_mixed_folder_exits_zero(
    runner: CliRunner, tmp_path: Path
) -> None:
    batch = tmp_path / "batch"
    batch.mkdir()
    shutil.copy2(FIXTURES_DIR / "messy_clients.csv", batch / "messy_clients.csv")
    shutil.copy2(
        FIXTURES_DIR / "formula_protected.xlsx", batch / "formula_protected.xlsx"
    )
    result = runner.invoke(
        app,
        [
            "clean",
            "--config",
            str(CONFIGS_DIR / "clean_default.yaml"),
            "--input",
            str(batch),
            "--output-dir",
            str(tmp_path / "out"),
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "skipped" in result.output
    assert "cleaned" in result.output
