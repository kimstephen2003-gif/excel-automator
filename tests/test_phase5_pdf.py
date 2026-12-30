"""Phase 5 tests: ReportLab PDFs, optional COM adapter, and pipeline/CLI wiring."""

from __future__ import annotations

import hashlib
import re
from pathlib import Path

import pandas as pd
import pytest
from typer.testing import CliRunner

from excel_automator.adapters import excel_com
from excel_automator.adapters.charts import save_status_chart_png
from excel_automator.adapters.excel_com import (
    ExcelComUnavailableError,
    export_workbook_pdf_com,
    is_excel_com_available,
)
from excel_automator.adapters.excel_io import read_table
from excel_automator.adapters.pdf_reportlab import (
    build_clean_summary_pdf,
    build_statement_packets_pdf,
)
from excel_automator.cli import app
from excel_automator.config_models import load_clean_config
from excel_automator.core.cleaner import clean_dataframe
from excel_automator.core.dedup import deduplicate_dataframe
from excel_automator.pipelines.clean_pipeline import run_clean_pipeline

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"
MESSY_FIXTURE = FIXTURES_DIR / "messy_clients.xlsx"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _assert_valid_pdf(path: Path, *, min_bytes: int = 2000) -> None:
    assert path.is_file()
    content = path.read_bytes()
    assert content.startswith(b"%PDF-")
    assert content.rstrip().endswith(b"%%EOF")
    assert len(content) > min_bytes


def _page_count(path: Path) -> int:
    content = path.read_bytes()
    return len(re.findall(rb"/Type\s*/Page[^s]", content))


def _clean_messy_df() -> pd.DataFrame:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    frame, _ = read_table(MESSY_FIXTURE)
    clean_result = clean_dataframe(frame, config.cleaning)
    dedup_result = deduplicate_dataframe(clean_result.df, config.dedup)
    return dedup_result.df


# ---------------------------------------------------------------------------
# ReportLab summary PDF
# ---------------------------------------------------------------------------


def test_build_clean_summary_pdf_valid_with_chart_and_tricky_chars(tmp_path: Path) -> None:
    chart = tmp_path / "status.png"
    save_status_chart_png(
        pd.DataFrame({"status": ["Pending", "Paid"], "count": [3, 5]}), chart
    )
    assert chart.read_bytes().startswith(b"\x89PNG")

    metrics = {
        "rows_in": 25,
        "rows_out": 21,
        "blank_rows_removed": 2,
        "exact_removed_count": 2,
        "fuzzy_candidate_rows": 8,
        "invalid_issues": 2,
    }
    overview = pd.DataFrame(
        {
            "key": ["row_count", "column_count", "blank_cell_pct", "sum_amount_due"],
            "value": [21, 12, 6.9, 123456.78],
        }
    )
    status_counts = pd.DataFrame(
        {"status": ["Pending", "Paid", "Overdue", "Closed"], "count": [8, 7, 4, 2]}
    )
    review_issues = pd.DataFrame(
        [
            {
                "row_index": 1,
                "issue_type": "fuzzy_duplicate",
                "column": "full_name",
                "original_value": "Smith & Sons <VIP> 'Test'",
                "suggested_value": None,
                "details": "Check <b> & > tags",
            },
            {
                "row_index": 2,
                "issue_type": "invalid_date",
                "column": "invoice_date",
                "original_value": "not-a-date",
                "suggested_value": None,
                "details": "Bad date",
            },
        ]
    )
    output = tmp_path / "summary.pdf"
    result = build_clean_summary_pdf(
        output,
        job_name="default_cleanup",
        source_file="messy_clients.xlsx",
        metrics=metrics,
        overview=overview,
        status_counts=status_counts,
        review_issues=review_issues,
        chart_png_paths=[chart, tmp_path / "does_not_exist.png"],
    )

    assert result == output.resolve()
    _assert_valid_pdf(result)
    assert not (tmp_path / "summary.pdf.tmp.pdf").exists()


def test_build_clean_summary_pdf_empty_review_and_status(tmp_path: Path) -> None:
    output = tmp_path / "empty.pdf"
    result = build_clean_summary_pdf(
        output,
        job_name="empty_job",
        source_file="empty.xlsx",
        metrics={},
        overview=pd.DataFrame(columns=["key", "value"]),
        status_counts=pd.DataFrame(columns=["status", "count"]),
        review_issues=pd.DataFrame(columns=["row_index", "issue_type"]),
    )
    _assert_valid_pdf(result)


def test_build_clean_summary_pdf_truncates_review_highlights(tmp_path: Path) -> None:
    review = pd.DataFrame(
        [
            {
                "row_index": i,
                "issue_type": "fuzzy_duplicate",
                "column": "full_name",
                "original_value": "Name & <Co>",
                "suggested_value": None,
                "details": "review",
            }
            for i in range(25)
        ]
    )
    output = tmp_path / "truncated.pdf"
    result = build_clean_summary_pdf(
        output,
        job_name="default_cleanup",
        source_file="messy_clients.xlsx",
        metrics={"rows_in": 25},
        overview=pd.DataFrame({"key": ["row_count"], "value": [21]}),
        status_counts=pd.DataFrame({"status": ["Pending"], "count": [21]}),
        review_issues=review,
    )
    _assert_valid_pdf(result)


# ---------------------------------------------------------------------------
# Statement packets PDF
# ---------------------------------------------------------------------------


def test_build_statement_packets_pdf_empty_returns_none(tmp_path: Path) -> None:
    output = tmp_path / "empty_statements.pdf"
    result = build_statement_packets_pdf(
        output, pd.DataFrame(), job_name="default_cleanup"
    )
    assert result is None
    assert not output.exists()


def test_build_statement_packets_pdf_multi_page_on_cleaned_fixture(tmp_path: Path) -> None:
    df = _clean_messy_df()
    df.loc[0, "notes"] = "Smith & Sons <VIP> 'Test'"
    output = tmp_path / "statements.pdf"
    result = build_statement_packets_pdf(
        output, df, job_name="default_cleanup"
    )
    assert result is not None
    _assert_valid_pdf(result)
    assert _page_count(result) == len(df)


def test_build_statement_packets_pdf_handles_balance_and_missing_fields(tmp_path: Path) -> None:
    df = pd.DataFrame(
        [
            {
                "id": 1.0,
                "full_name": "Smith & Sons <VIP> 'Test'",
                "email": "a@example.com",
                "phone": "+254712345678",
                "invoice_date": "2026-01-01",
                "due_date": "2026-02-01",
                "amount_due": 1250.5,
                "amount_paid": 500.25,
                "status": "Pending",
                "notes": "A & B < C",
            },
            {"id": 2.0, "full_name": "Jane Doe", "amount_due": 400.0, "status": "Paid"},
        ]
    )
    output = tmp_path / "statements.pdf"
    result = build_statement_packets_pdf(output, df, job_name="default_cleanup")
    assert result is not None
    _assert_valid_pdf(result, min_bytes=200)
    assert _page_count(result) == 2


# ---------------------------------------------------------------------------
# Safety guards
# ---------------------------------------------------------------------------


def test_pdf_reportlab_safety_guard(tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        build_clean_summary_pdf(
            FIXTURES_DIR / "forbidden.pdf",
            job_name="x",
            source_file="x.xlsx",
            metrics={},
            overview=pd.DataFrame(),
            status_counts=pd.DataFrame(),
            review_issues=pd.DataFrame(),
        )
    with pytest.raises(ValueError):
        build_clean_summary_pdf(
            ROOT / "data" / "inbox" / "forbidden.pdf",
            job_name="x",
            source_file="x.xlsx",
            metrics={},
            overview=pd.DataFrame(),
            status_counts=pd.DataFrame(),
            review_issues=pd.DataFrame(),
        )
    with pytest.raises(ValueError):
        build_statement_packets_pdf(
            FIXTURES_DIR / "forbidden_statements.pdf",
            pd.DataFrame({"id": [1]}),
            job_name="x",
        )


# ---------------------------------------------------------------------------
# Optional COM adapter
# ---------------------------------------------------------------------------


def test_excel_com_unavailable_and_safety_guard(tmp_path: Path) -> None:
    assert "win32com" not in __import__("sys").modules
    assert "pythoncom" not in __import__("sys").modules
    assert is_excel_com_available() is False
    with pytest.raises(ExcelComUnavailableError):
        export_workbook_pdf_com(MESSY_FIXTURE, tmp_path / "com.pdf")
    with pytest.raises(ValueError):
        export_workbook_pdf_com(MESSY_FIXTURE, FIXTURES_DIR / "forbidden.pdf")
    with pytest.raises(ValueError):
        export_workbook_pdf_com(MESSY_FIXTURE, ROOT / "data" / "inbox" / "forbidden.pdf")


def test_excel_com_module_has_no_top_level_com_imports() -> None:
    import ast
    import inspect

    tree = ast.parse(inspect.getsource(excel_com))
    for node in tree.body:
        if isinstance(node, (ast.Import, ast.ImportFrom)):
            names = [alias.name for alias in node.names]
            assert not any("win32com" in name or "pythoncom" in name for name in names)
            if isinstance(node, ast.ImportFrom):
                assert "win32com" not in (node.module or "")
                assert "pythoncom" not in (node.module or "")


# ---------------------------------------------------------------------------
# Pipeline wiring
# ---------------------------------------------------------------------------


def test_run_clean_pipeline_reportlab_with_statements(tmp_path: Path) -> None:
    hash_before = _sha256(MESSY_FIXTURE)
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    report = run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        pdf_engine="reportlab",
        generate_statements=True,
    )
    assert report.output_dir is not None
    run_dir = report.output_dir
    summary = report.files[0]
    assert summary.status == "cleaned"
    assert (run_dir / "messy_clients_cleaned.xlsx").is_file()
    summary_pdf = run_dir / "messy_clients_summary.pdf"
    statements_pdf = run_dir / "messy_clients_statements.pdf"
    _assert_valid_pdf(summary_pdf)
    _assert_valid_pdf(statements_pdf)
    assert summary.pdf_paths == [summary_pdf, statements_pdf]

    import openpyxl

    wb = openpyxl.load_workbook(run_dir / "messy_clients_cleaned.xlsx", data_only=False)
    audit_keys = {
        str(row[0].value)
        for row in wb["Audit_Log"].iter_rows(min_row=2, max_col=1)
    }
    assert {"pdf_summary", "pdf_statements"} <= audit_keys
    assert _sha256(MESSY_FIXTURE) == hash_before


def test_run_clean_pipeline_pdf_engine_none_writes_zero_pdfs(tmp_path: Path) -> None:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    report = run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        pdf_engine="none",
        generate_statements=True,
    )
    assert report.output_dir is not None
    assert list(report.output_dir.rglob("*.pdf")) == []
    assert report.files[0].pdf_paths == []


def test_run_clean_pipeline_excel_com_falls_back_to_reportlab(tmp_path: Path) -> None:
    if is_excel_com_available():
        pytest.skip("pywin32 is available; fallback path not exercised")
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    report = run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        pdf_engine="excel-com",
    )
    assert report.output_dir is not None
    summary = report.files[0]
    assert summary.status == "cleaned"
    assert "excel-com unavailable; fell back to reportlab" in summary.message
    fallback_pdf = report.output_dir / "messy_clients_summary.pdf"
    _assert_valid_pdf(fallback_pdf)
    assert fallback_pdf in summary.pdf_paths


def test_run_clean_pipeline_dry_run_writes_zero_pdfs(tmp_path: Path) -> None:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    report = run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        dry_run=True,
        pdf_engine="reportlab",
        generate_statements=True,
    )
    assert report.output_dir is None
    assert not (tmp_path / "out").exists()
    assert report.files[0].pdf_paths == []


def test_run_clean_pipeline_invalid_pdf_engine(tmp_path: Path) -> None:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    with pytest.raises(ValueError):
        run_clean_pipeline(
            config,
            input_path=MESSY_FIXTURE,
            output_base_dir=tmp_path / "out",
            pdf_engine="invalid-engine",
        )


# ---------------------------------------------------------------------------
# CLI smoke test
# ---------------------------------------------------------------------------


def test_cli_clean_with_pdf_engine_and_statements(tmp_path: Path) -> None:
    hash_before = _sha256(MESSY_FIXTURE)
    runner = CliRunner()
    result = runner.invoke(
        app,
        [
            "clean",
            "--input",
            str(MESSY_FIXTURE),
            "--output-dir",
            str(tmp_path / "out"),
            "--pdf-engine",
            "reportlab",
            "--statements",
            "--no-ledger",
        ],
    )
    assert result.exit_code == 0, result.output
    run_dirs = [p for p in (tmp_path / "out").iterdir() if p.is_dir()]
    assert len(run_dirs) == 1
    _assert_valid_pdf(run_dirs[0] / "messy_clients_summary.pdf")
    _assert_valid_pdf(run_dirs[0] / "messy_clients_statements.pdf")
    assert _sha256(MESSY_FIXTURE) == hash_before


def test_fixture_sha256_unchanged(tmp_path: Path) -> None:
    fixture_files = sorted(p for p in FIXTURES_DIR.iterdir() if p.is_file())
    before = {p: _sha256(p) for p in fixture_files}
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        pdf_engine="reportlab",
        generate_statements=True,
    )
    after = {p: _sha256(p) for p in fixture_files}
    assert after == before
