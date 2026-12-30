"""Phase 4 tests: profiling, charts, formatting, and analytics wiring."""

from __future__ import annotations

import hashlib
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from excel_automator.adapters.charts import save_amount_chart_png, save_status_chart_png
from excel_automator.adapters.excel_formatter import (
    format_workbook,
    load_theme,
    sanitize_hyperlinks,
)
from excel_automator.config_models import (
    load_clean_config,
    load_merge_config,
    load_reconcile_config,
)
from excel_automator.core.cleaner import clean_dataframe
from excel_automator.core.dedup import deduplicate_dataframe
from excel_automator.core.profiler import ProfileResult, profile_dataframe
from excel_automator.pipelines.batch_pipeline import (
    run_merge_pipeline,
    run_reconcile_pipeline,
)
from excel_automator.pipelines.clean_pipeline import run_clean_pipeline
from excel_automator.adapters.excel_io import read_table

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"
MESSY_FIXTURE = FIXTURES_DIR / "messy_clients.xlsx"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _all_cell_values(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[str]:
    return [
        str(cell.value)
        for row in ws.iter_rows()
        for cell in row
        if isinstance(cell.value, str)
    ]


def _cf_rules(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[object]:
    rules: list[object] = []
    for cf in ws.conditional_formatting:
        rules.extend(cf.rules)
    return rules


# ---------------------------------------------------------------------------
# Profiler
# ---------------------------------------------------------------------------


def test_profile_dataframe_empty_is_safe() -> None:
    result = profile_dataframe(pd.DataFrame())

    assert isinstance(result, ProfileResult)
    assert list(result.overview.columns) == ["key", "value"]
    assert list(result.column_stats.columns) == [
        "column",
        "non_null_count",
        "blank_count",
        "blank_pct",
        "unique_count",
        "inferred_kind",
    ]
    assert list(result.outliers.columns) == [
        "row_index",
        "column",
        "value",
        "lower_bound",
        "upper_bound",
    ]
    assert list(result.status_counts.columns) == ["status", "count"]
    assert len(result.overview) == 5
    assert len(result.column_stats) == 0
    assert len(result.outliers) == 0
    assert len(result.status_counts) == 0
    assert result.metrics["row_count"] == 0
    assert result.metrics["blank_cell_pct"] == 0


def test_profile_dataframe_iqr_outlier_and_status_counts() -> None:
    df = pd.DataFrame(
        {
            "id": [1, 2, 3, 4, 5],
            "amount": [10.0, 12.0, 14.0, 16.0, 100000.0],
            "status": ["Pending", "Paid", "Pending", "Overdue", "Closed"],
        }
    )
    result = profile_dataframe(df, status_col="status", amount_cols=["amount"])

    overview = dict(zip(result.overview["key"], result.overview["value"]))
    assert overview["row_count"] == 5
    assert overview["column_count"] == 3
    assert overview["sum_amount"] == pytest.approx(100052.0)
    assert overview["mean_amount"] == pytest.approx(20010.4)

    assert len(result.outliers) == 1
    outlier = result.outliers.iloc[0]
    assert outlier["column"] == "amount"
    assert outlier["value"] == 100000.0
    assert outlier["lower_bound"] < 16.0
    assert outlier["upper_bound"] > 16.0

    counts = dict(zip(result.status_counts["status"], result.status_counts["count"]))
    assert counts == {"Pending": 2, "Paid": 1, "Overdue": 1, "Closed": 1}
    assert "numeric" in set(result.column_stats["inferred_kind"])


def test_profile_dataframe_on_cleaned_messy_clients() -> None:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    frame, _ = read_table(MESSY_FIXTURE)
    clean_result = clean_dataframe(frame, config.cleaning)
    dedup_result = deduplicate_dataframe(clean_result.df, config.dedup)

    result = profile_dataframe(
        dedup_result.df,
        status_col="status",
        amount_cols=config.cleaning.currency_columns,
    )
    overview = dict(zip(result.overview["key"], result.overview["value"]))
    assert overview["row_count"] == 21
    assert overview["column_count"] == len(dedup_result.df.columns)
    assert "sum_amount_due" in overview
    assert "mean_amount_due" in overview
    assert len(result.column_stats) == len(dedup_result.df.columns)
    assert set(result.status_counts["status"]) <= {"Pending", "Overdue", "Paid", "Closed"}


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------


def test_save_status_chart_png_magic_bytes_and_empty(tmp_path: Path) -> None:
    empty = pd.DataFrame(columns=["status", "count"])
    assert save_status_chart_png(empty, tmp_path / "empty.png") is None
    assert not (tmp_path / "empty.png").exists()

    counts = pd.DataFrame({"status": ["Pending", "Paid"], "count": [4, 7]})
    output = tmp_path / "status.png"
    result = save_status_chart_png(counts, output)
    assert result == output
    assert output.is_file()
    assert output.read_bytes().startswith(b"\x89PNG")
    assert output.stat().st_size > 100


def test_save_amount_chart_png_missing_or_numeric(tmp_path: Path) -> None:
    df = pd.DataFrame({"status": ["Paid", "Pending"], "amount_due": [100.0, 250.0]})
    assert save_amount_chart_png(df, "missing", "amount_due", tmp_path / "no.png") is None
    assert save_amount_chart_png(df, "status", "missing", tmp_path / "no.png") is None

    output = tmp_path / "amount.png"
    result = save_amount_chart_png(df, "status", "amount_due", output)
    assert result == output
    assert output.read_bytes().startswith(b"\x89PNG")

    text_df = pd.DataFrame({"status": ["Paid"], "amount_due": ["not-a-number"]})
    assert save_amount_chart_png(text_df, "status", "amount_due", tmp_path / "no2.png") is None


# ---------------------------------------------------------------------------
# Hyperlink sanitization / safety guard / theme
# ---------------------------------------------------------------------------


def test_sanitize_hyperlinks_strips_unsafe_scheme_and_keeps_toc_formulas() -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "javascript:alert(1)"
    ws["A2"] = '=HYPERLINK("#\'Summary_KPI\'!A1", "Open Sheet")'
    ws["A3"] = "  https://example.com/report  "

    count = sanitize_hyperlinks(ws)

    assert count == 2
    assert ws["A1"].value == "alert(1)"
    assert ws["A2"].value == '=HYPERLINK("#\'Summary_KPI\'!A1", "Open Sheet")'
    assert ws["A3"].value == "https://example.com/report"


def test_load_theme_strips_hash() -> None:
    theme = load_theme(CONFIGS_DIR / "report_theme.yaml")
    assert theme["primary_navy"] == "1F3A5F"
    assert theme["error_red"] == "F8D7DA"
    assert theme["max_column_width"] == 45
    assert theme["min_column_width"] == 12


def test_format_workbook_refuses_protected_fixture() -> None:
    with pytest.raises(ValueError):
        format_workbook(FIXTURES_DIR / "messy_clients.xlsx")


# ---------------------------------------------------------------------------
# End-to-end clean pipeline
# ---------------------------------------------------------------------------


def test_clean_pipeline_phase4_format_and_analytics(tmp_path: Path) -> None:
    hash_before = _sha256(MESSY_FIXTURE)
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")

    report = run_clean_pipeline(
        config,
        input_path=MESSY_FIXTURE,
        output_base_dir=tmp_path / "out",
        dry_run=False,
    )

    assert report.output_dir is not None
    run_dir = report.output_dir
    output_path = run_dir / "messy_clients_cleaned.xlsx"
    assert output_path.is_file()

    wb = openpyxl.load_workbook(output_path, data_only=False)
    assert wb.sheetnames[0] == "TOC"
    other_sheets = wb.sheetnames[1:]
    toc_values = _all_cell_values(wb["TOC"])
    links = [value for value in toc_values if value.startswith("=HYPERLINK(")]
    assert len(links) >= len(other_sheets)
    for name in other_sheets:
        assert any(f"#{name}" in link or name.replace("'", "''") in link for link in links)

    ws = wb["Cleaned_Data"]
    assert len(ws.tables) >= 1
    assert ws.freeze_panes == "A2"
    assert ws["A1"].fill.fgColor.rgb.endswith("1F3A5F")
    assert len(_cf_rules(ws)) >= 2

    headers = {str(cell.value).strip().lower(): cell.column for cell in ws[1]}
    id_cells = [ws.cell(row=row, column=headers["id"]) for row in range(2, ws.max_row + 1)]
    assert len(id_cells) == 21
    assert all(isinstance(cell.value, int) for cell in id_cells)
    assert all(cell.number_format == "0" for cell in id_cells)
    amount_cells = [
        ws.cell(row=row, column=headers["amount_due"])
        for row in range(2, ws.max_row + 1)
    ]
    assert all(cell.number_format == "#,##0.00" for cell in amount_cells)

    validations = ws.data_validations.dataValidation
    dropdowns = [dv for dv in validations if dv.type == "list"]
    assert len(dropdowns) >= 1
    assert dropdowns[0].showDropDown in (False, None)
    assert "Pending" in str(dropdowns[0].formula1)

    kpi = wb["Summary_KPI"]
    kpi_values = _all_cell_values(kpi)
    assert any(value.startswith("=COUNTA(") for value in kpi_values)
    assert any(value.startswith("=SUM(") for value in kpi_values)
    assert any(value.startswith("=COUNTIF(") for value in kpi_values)
    assert not any("#REF!" in value for value in kpi_values)
    assert len(kpi._charts) >= 1

    png_files = sorted((run_dir / "charts").glob("*.png"))
    assert len(png_files) >= 1
    assert all(path.read_bytes().startswith(b"\x89PNG") for path in png_files)
    assert any("status_chart" in path.name for path in png_files)
    assert any("amount_chart" in path.name for path in png_files)

    assert _sha256(MESSY_FIXTURE) == hash_before


# ---------------------------------------------------------------------------
# End-to-end merge / reconcile pipelines
# ---------------------------------------------------------------------------


def test_merge_pipeline_phase4_formatting(tmp_path: Path) -> None:
    config = load_merge_config(CONFIGS_DIR / "merge_monthly.yaml")
    report = run_merge_pipeline(
        config,
        input_path=FIXTURES_DIR / "monthly_tabs.xlsx",
        output_base_dir=tmp_path / "out",
        all_sheets=True,
        dry_run=False,
    )
    output_path = report.files[0].output_path
    assert output_path is not None

    wb = openpyxl.load_workbook(output_path, data_only=False)
    assert wb.sheetnames[0] == "TOC"
    for name in ("Merged_Data", "Source_Summary"):
        assert len(wb[name].tables) >= 1
        assert wb[name].freeze_panes == "A2"


def test_reconcile_pipeline_phase4_formatting(tmp_path: Path) -> None:
    config = load_reconcile_config(CONFIGS_DIR / "reconcile_sample.yaml")
    report = run_reconcile_pipeline(
        config,
        output_base_dir=tmp_path / "out",
        dry_run=False,
    )
    output_path = report.files[0].output_path
    assert output_path is not None

    wb = openpyxl.load_workbook(output_path, data_only=False)
    assert wb.sheetnames[0] == "TOC"
    for name in ("Reconcile_Summary", "Side_By_Side", "Value_Mismatches", "Only_In_A", "Only_In_B"):
        assert len(wb[name].tables) >= 1

    mismatches = wb["Value_Mismatches"]
    error_fills = [
        mismatches.cell(row=row, column=1).fill.fgColor.rgb
        for row in range(2, mismatches.max_row + 1)
    ]
    assert any(str(color).endswith("F8D7DA") for color in error_fills)

    side = wb["Side_By_Side"]
    headers = {str(cell.value).strip().lower(): cell.column for cell in side[1]}
    status_idx = headers["match_status"]
    mismatch_rows = [
        row for row in range(2, side.max_row + 1)
        if side.cell(row=row, column=status_idx).value == "Value_Mismatch"
    ]
    assert mismatch_rows
    assert all(
        str(side.cell(row=row, column=1).fill.fgColor.rgb).endswith("F8D7DA")
        for row in mismatch_rows
    )
