"""Phase 2A tests: config models, Excel I/O adapters, cleaner, and dedup core."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

import pandas as pd
import pytest
import yaml
from pydantic import ValidationError

from excel_automator.adapters import excel_io
from excel_automator.adapters.excel_io import (
    FileLockedError,
    FormulaProtectionError,
    UnsupportedFileError,
    detect_formulas,
    read_table,
    write_clean_workbook,
)
from excel_automator.config_models import (
    CleanJobConfig,
    CleaningConfig,
    DatesConfig,
    DedupConfig,
    NotifyConfig,
    PhonesConfig,
    load_clean_config,
)
from excel_automator.core.cleaner import CleanResult, clean_dataframe
from excel_automator.core.dedup import DedupResult, deduplicate_dataframe

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"


@pytest.fixture(scope="module")
def clean_config() -> CleanJobConfig:
    return load_clean_config(CONFIGS_DIR / "clean_default.yaml")


@pytest.fixture(scope="module")
def messy_xlsx_table() -> tuple[pd.DataFrame, dict[str, object]]:
    return read_table(FIXTURES_DIR / "messy_clients.xlsx")


@pytest.fixture(scope="module")
def cleaned_fixture(
    messy_xlsx_table: tuple[pd.DataFrame, dict[str, object]],
    clean_config: CleanJobConfig,
) -> CleanResult:
    frame, _ = messy_xlsx_table
    return clean_dataframe(frame, clean_config.cleaning)


@pytest.fixture(scope="module")
def deduped_fixture(
    cleaned_fixture: CleanResult, clean_config: CleanJobConfig
) -> DedupResult:
    return deduplicate_dataframe(cleaned_fixture.df, clean_config.dedup)


# ---------------------------------------------------------------------------
# config_models
# ---------------------------------------------------------------------------


def test_load_clean_default_matches_yaml_schema(clean_config: CleanJobConfig) -> None:
    assert clean_config.job_name == "default_cleanup"
    assert clean_config.mode == "clean"
    assert clean_config.input.path == "data/inbox/"
    assert clean_config.input.extensions == [".xlsx", ".csv"]
    assert clean_config.input.sheet_name is None
    assert clean_config.input.header_row == 0
    assert clean_config.input.protect_formulas is True

    cleaning = clean_config.cleaning
    assert cleaning.trim_whitespace is True
    assert cleaning.drop_blank_rows is True
    assert cleaning.drop_blank_columns is True
    assert cleaning.casing == {"full_name": "title", "email": "lower", "status": "title"}
    assert cleaning.dates.columns == ["invoice_date", "due_date"]
    assert cleaning.dates.output_format == "YYYY-MM-DD"
    assert cleaning.dates.python_strftime() == "%Y-%m-%d"
    assert cleaning.currency_columns == ["amount_due", "amount_paid"]
    assert cleaning.phones.columns == ["phone"]
    assert cleaning.phones.default_country_code == "+254"

    dedup = clean_config.dedup
    assert dedup.exact_keys == ["email", "id"]
    assert dedup.keep == "first"
    assert dedup.fuzzy_keys == ["full_name"]
    assert dedup.fuzzy_threshold == 88

    output = clean_config.output
    assert output.theme_config == "configs/report_theme.yaml"
    assert output.build_toc is True
    assert output.export_json is True
    assert output.pdf_engine == "reportlab"
    assert output.archive_by_status is not None
    assert output.archive_by_status.column == "status"
    assert output.archive_by_status.values == ["Paid", "Closed"]

    assert clean_config.notify.email_enabled is False
    assert clean_config.notify.recipients == []


@pytest.mark.parametrize(
    ("friendly", "expected"),
    [
        ("YYYY-MM-DD", "%Y-%m-%d"),
        ("DD/MM/YYYY", "%d/%m/%Y"),
        ("MM/DD/YYYY", "%m/%d/%Y"),
        ("YYYY/MM/DD", "%Y/%m/%d"),
        ("DD-MM-YYYY", "%d-%m-%Y"),
    ],
)
def test_dates_config_python_strftime(friendly: str, expected: str) -> None:
    assert DatesConfig(output_format=friendly).python_strftime() == expected


def test_config_defaults(clean_config: CleanJobConfig) -> None:
    minimal = CleaningConfig(
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    assert minimal.drop_blank_columns is True
    assert minimal.casing == {}
    assert minimal.currency_columns == []
    assert PhonesConfig().default_country_code == "+254"

    notify = NotifyConfig()
    assert notify.email_enabled is False
    assert notify.recipients == []

    raw = yaml.safe_load((CONFIGS_DIR / "clean_default.yaml").read_text(encoding="utf-8"))
    raw.pop("notify")
    without_notify = CleanJobConfig.model_validate(raw)
    assert without_notify.notify == NotifyConfig()
    assert without_notify.output.pdf_engine == "reportlab"

    first = CleanJobConfig.model_validate(yaml.safe_load((CONFIGS_DIR / "clean_default.yaml").read_text(encoding="utf-8")))
    assert first.cleaning.casing is not clean_config.cleaning.casing
    assert first.dedup.exact_keys is not clean_config.dedup.exact_keys


def test_dedup_threshold_bounds() -> None:
    assert DedupConfig(fuzzy_threshold=0).fuzzy_threshold == 0
    assert DedupConfig(fuzzy_threshold=100).fuzzy_threshold == 100
    with pytest.raises(ValidationError):
        DedupConfig(fuzzy_threshold=101)
    with pytest.raises(ValidationError):
        DedupConfig(fuzzy_threshold=-1)
    with pytest.raises(ValidationError):
        DedupConfig(keep="middle")  # type: ignore[arg-type]


def test_casing_rejects_unknown_action() -> None:
    with pytest.raises(ValidationError):
        CleaningConfig(casing={"full_name": "pascal"})  # type: ignore[arg-type]


def test_load_clean_config_missing_file(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        load_clean_config(tmp_path / "does_not_exist.yaml")


def test_load_clean_config_invalid_yaml(tmp_path: Path) -> None:
    bad = tmp_path / "bad.yaml"
    bad.write_text("job_name: [unterminated\n", encoding="utf-8")
    with pytest.raises(ValueError, match="Invalid YAML"):
        load_clean_config(bad)


def test_load_clean_config_non_mapping_yaml(tmp_path: Path) -> None:
    bad = tmp_path / "list.yaml"
    bad.write_text("- just\n- a list\n", encoding="utf-8")
    with pytest.raises(ValueError, match="mapping"):
        load_clean_config(bad)


def test_load_clean_config_schema_error(tmp_path: Path) -> None:
    bad = tmp_path / "bad_schema.yaml"
    bad.write_text(
        (CONFIGS_DIR / "clean_default.yaml")
        .read_text(encoding="utf-8")
        .replace("fuzzy_threshold: 88", "fuzzy_threshold: 500"),
        encoding="utf-8",
    )
    with pytest.raises(ValidationError):
        load_clean_config(bad)


# ---------------------------------------------------------------------------
# excel_io
# ---------------------------------------------------------------------------


def test_detect_formulas_lists_live_formulas() -> None:
    formulas = detect_formulas(FIXTURES_DIR / "formula_protected.xlsx")
    assert len(formulas) == 6
    assert ("Invoices", "D2", "=B2*C2") in formulas
    assert ("Invoices", "D6", "=SUM(D2:D5)") in formulas
    assert ("Invoices", "D7", "=COUNTA(A2:A5)") in formulas
    assert all(sheet == "Invoices" for sheet, _, _ in formulas)


def test_detect_formulas_csv_returns_empty() -> None:
    assert detect_formulas(FIXTURES_DIR / "messy_clients.csv") == []


def test_detect_formulas_sheet_filter_and_missing_sheet() -> None:
    assert len(detect_formulas(FIXTURES_DIR / "formula_protected.xlsx", "Invoices")) == 6
    with pytest.raises(ValueError, match="not found"):
        detect_formulas(FIXTURES_DIR / "formula_protected.xlsx", "Missing")


def test_detect_formulas_unsupported_extension(tmp_path: Path) -> None:
    path = tmp_path / "notes.txt"
    path.write_text("hello", encoding="utf-8")
    with pytest.raises(UnsupportedFileError):
        detect_formulas(path)


def test_read_table_xlsx_metadata_and_values(
    messy_xlsx_table: tuple[pd.DataFrame, dict[str, object]],
) -> None:
    frame, metadata = messy_xlsx_table
    assert frame.shape == (25, 11)
    assert metadata["source_path"].endswith("messy_clients.xlsx")
    assert metadata["file_type"] == "xlsx"
    assert metadata["sheet_name"] == "Clients"
    assert metadata["encoding"] is None
    assert metadata["row_count"] == 25
    assert metadata["col_count"] == 11
    assert metadata["formula_count"] == 0
    assert metadata["formula_samples"] == []

    jane = frame.loc[frame["email"].str.strip().str.lower() == "jane.doe@example.com"]
    assert len(jane) == 2
    assert jane.iloc[0]["phone"] == "0712345678"
    assert isinstance(jane.iloc[0]["phone"], str)


def test_read_table_protects_formulas_by_default() -> None:
    with pytest.raises(FormulaProtectionError) as exc_info:
        read_table(FIXTURES_DIR / "formula_protected.xlsx")
    message = str(exc_info.value)
    assert "6" in message
    assert "D2" in message
    assert "=B2*C2" in message


def test_read_table_allows_formulas_when_protection_disabled() -> None:
    frame, metadata = read_table(
        FIXTURES_DIR / "formula_protected.xlsx", protect_formulas=False
    )
    assert frame.shape == (6, 4)
    assert metadata["formula_count"] == 6
    assert len(metadata["formula_samples"]) == 3
    assert metadata["formula_samples"][0] == ("Invoices", "D2", "=B2*C2")


def test_read_table_xlsx_specific_sheet() -> None:
    frame, metadata = read_table(FIXTURES_DIR / "monthly_tabs.xlsx", sheet_name="Feb")
    assert metadata["sheet_name"] == "Feb"
    assert frame.shape == (5, 5)
    assert list(frame.columns) == ["full name", "email", "Tel", "Total Due", "status"]


def test_read_table_csv_encoding_and_values() -> None:
    frame, metadata = read_table(FIXTURES_DIR / "messy_clients.csv")
    assert metadata["encoding"] == "cp1252"
    assert metadata["file_type"] == "csv"
    assert metadata["sheet_name"] is None
    assert metadata["row_count"] == 10
    assert metadata["col_count"] == 10
    assert metadata["formula_count"] == 0

    assert frame.loc[0, "full_name"] == "René Dupont"
    assert frame.loc[0, "amount_due"] == "€1,250.00"
    assert "’" in frame.loc[1, "notes"]
    assert frame.loc[1, "amount_due"] == "£300"
    assert frame.loc[0, "phone"] == "0712000001"
    assert pd.api.types.is_string_dtype(frame["phone"])
    assert pd.isna(frame.loc[2, "amount_paid"])


def test_read_table_unsupported_extension(tmp_path: Path) -> None:
    path = tmp_path / "book.xls"
    path.write_bytes(b"fake")
    with pytest.raises(UnsupportedFileError):
        read_table(path)


def test_read_table_missing_file(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        read_table(tmp_path / "missing.xlsx")


def test_read_table_csv_locked_file(monkeypatch: pytest.MonkeyPatch) -> None:
    def raise_locked(*args: object, **kwargs: object) -> None:
        raise PermissionError("locked by Excel")

    monkeypatch.setattr(excel_io.pd, "read_csv", raise_locked)
    with pytest.raises(FileLockedError, match="Excel"):
        read_table(FIXTURES_DIR / "messy_clients.csv")


def test_read_table_xlsx_locked_file(monkeypatch: pytest.MonkeyPatch) -> None:
    def raise_locked(*args: object, **kwargs: object) -> None:
        raise PermissionError("locked by Excel")

    monkeypatch.setattr(excel_io.openpyxl, "load_workbook", raise_locked)
    with pytest.raises(FileLockedError, match="Excel"):
        read_table(FIXTURES_DIR / "messy_clients.xlsx")


def test_write_clean_workbook_round_trip(tmp_path: Path) -> None:
    output = tmp_path / "nested" / "clean_output.xlsx"
    clients = pd.DataFrame({"id": [1, 2], "name": ["Alice", "Bob"]})
    summary = pd.DataFrame({"metric": ["rows"], "value": [2]})
    result = write_clean_workbook(output, {"Clients": clients, "Summary": summary})
    assert result == output
    assert output.is_file()

    with pd.ExcelFile(output, engine="openpyxl") as excel:
        assert excel.sheet_names == ["Clients", "Summary"]
    written = pd.read_excel(output, sheet_name="Clients", engine="openpyxl")
    assert written["name"].tolist() == ["Alice", "Bob"]
    assert written["id"].tolist() == [1, 2]


@pytest.mark.parametrize(
    "relative",
    [
        "tests/fixtures/_should_not_be_written.xlsx",
        "data/inbox/_should_not_be_written.xlsx",
    ],
)
def test_write_clean_workbook_refuses_raw_input_dirs(relative: str) -> None:
    target = ROOT / relative
    with pytest.raises(ValueError, match="protected"):
        write_clean_workbook(target, {"Sheet": pd.DataFrame({"a": [1]})})
    assert not target.exists()


def test_write_clean_workbook_requires_sheets(tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        write_clean_workbook(tmp_path / "empty.xlsx", {})


# ---------------------------------------------------------------------------
# cleaner: fixture integration
# ---------------------------------------------------------------------------


def test_clean_fixture_metrics(cleaned_fixture: CleanResult) -> None:
    assert cleaned_fixture.metrics == {
        "rows_in": 25,
        "rows_out": 23,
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
    }
    assert all(isinstance(value, int) for value in cleaned_fixture.metrics.values())


def test_clean_fixture_structure_and_whitespace(cleaned_fixture: CleanResult) -> None:
    frame = cleaned_fixture.df
    assert len(frame) == 23
    assert "unused_blank_col" not in frame.columns
    assert list(frame.columns) == [
        "id",
        "full_name",
        "email",
        "phone",
        "invoice_date",
        "due_date",
        "amount_due",
        "amount_paid",
        "status",
        "notes",
        "_raw_due_date",
        "_raw_phone",
    ]
    assert frame.index.tolist() == list(range(23))

    unique = frame.drop_duplicates(subset=["id"]).copy()
    unique["_id_int"] = unique["id"].astype(int)
    by_id = unique.set_index("_id_int")
    assert by_id.loc[1, "full_name"] == "Jane Doe"
    assert by_id.loc[1, "email"] == "jane.doe@example.com"
    assert by_id.loc[1, "notes"] == "Leading/trailing spaces"
    assert by_id.loc[2, "full_name"] == "Peter Kamau"
    assert by_id.loc[2, "notes"] == "NBSP at end; zero-width char"
    assert by_id.loc[8, "full_name"] == "Brian Ochieng"
    assert by_id.loc[10, "full_name"] == "David Kiprono"
    assert by_id.loc[16, "full_name"] == "Kevin Otieno"

    text_values = [
        value
        for column in frame.columns
        if column not in {"_raw_due_date", "_raw_phone"}
        for value in frame[column].tolist()
        if isinstance(value, str)
    ]
    assert all("\u200b" not in value for value in text_values)
    assert all("\u00a0" not in value for value in text_values)
    assert all(value == value.strip() for value in text_values)
    assert all("  " not in value for value in text_values)


def test_clean_fixture_dates(cleaned_fixture: CleanResult) -> None:
    frame = cleaned_fixture.df
    unique = frame.drop_duplicates(subset=["id"]).copy()
    unique["_id_int"] = unique["id"].astype(int)
    by_id = unique.set_index("_id_int")
    assert by_id.loc[1, "invoice_date"] == "2026-12-01"
    assert by_id.loc[1, "due_date"] == "2026-12-31"
    assert by_id.loc[2, "invoice_date"] == "2026-12-01"
    assert by_id.loc[2, "due_date"] == "2026-12-31"
    assert by_id.loc[3, "invoice_date"] == "2026-12-05"
    assert by_id.loc[3, "due_date"] == "2027-01-04"
    assert by_id.loc[9, "invoice_date"] == "2027-02-01"
    assert by_id.loc[9, "due_date"] == "2027-03-01"
    assert by_id.loc[12, "invoice_date"] == "2026-12-12"
    assert by_id.loc[12, "due_date"] == "2026-12-31"
    assert by_id.loc[14, "invoice_date"] == "2026-06-15"
    assert pd.isna(by_id.loc[4, "due_date"])
    assert by_id.loc[4, "_raw_due_date"] == "TBD"
    assert "_raw_invoice_date" not in frame.columns

    valid_dates = frame["invoice_date"].dropna().tolist() + frame["due_date"].dropna().tolist()
    assert len(valid_dates) == 45
    assert all(
        len(value) == 10 and value[4] == "-" and value[7] == "-"
        for value in valid_dates
    )


def test_clean_fixture_currency_and_phones(cleaned_fixture: CleanResult) -> None:
    frame = cleaned_fixture.df
    unique = frame.drop_duplicates(subset=["id"]).copy()
    unique["_id_int"] = unique["id"].astype(int)
    by_id = unique.set_index("_id_int")
    assert by_id.loc[1, "amount_due"] == 4500.0
    assert by_id.loc[1, "amount_paid"] == 1500.0
    assert by_id.loc[2, "amount_due"] == 1200.0
    assert by_id.loc[3, "amount_due"] == 3000.0
    assert pd.isna(by_id.loc[3, "amount_paid"])
    assert by_id.loc[4, "amount_due"] == 2750.5
    assert pd.isna(by_id.loc[11, "amount_due"])
    assert by_id.loc[11, "amount_paid"] == 0.0
    assert "_raw_amount_due" not in frame.columns
    assert "_raw_amount_paid" not in frame.columns
    assert pd.api.types.is_numeric_dtype(frame["amount_due"])
    assert pd.api.types.is_numeric_dtype(frame["amount_paid"])

    assert by_id.loc[1, "phone"] == "+254712345678"
    assert by_id.loc[2, "phone"] == "+254712345678"
    assert by_id.loc[3, "phone"] == "+254712345678"
    assert by_id.loc[4, "phone"] == "+254110223344"
    assert by_id.loc[10, "phone"] == "+254711111111"
    assert by_id.loc[12, "phone"] == "+254722000111"
    assert by_id.loc[18, "phone"] == "+254701234567"
    assert by_id.loc[19, "phone"] == "+254733555777"
    assert pd.isna(by_id.loc[11, "phone"])
    assert by_id.loc[11, "_raw_phone"] == "12345"

    phones = frame["phone"].dropna().tolist()
    assert len(phones) == 22
    assert all(phone.startswith("+254") and len(phone) == 13 for phone in phones)


def test_clean_fixture_review_issues(cleaned_fixture: CleanResult) -> None:
    issues = cleaned_fixture.review_issues
    assert list(issues.columns) == [
        "row_index",
        "column",
        "issue_type",
        "original_value",
        "suggested_value",
        "details",
    ]
    assert len(issues) == 2

    date_issue = issues.loc[issues["issue_type"] == "invalid_date"].iloc[0]
    assert date_issue["row_index"] == 3
    assert date_issue["column"] == "due_date"
    assert date_issue["original_value"] == "TBD"
    assert pd.isna(date_issue["suggested_value"])
    assert "due_date" in date_issue["details"]
    assert cleaned_fixture.df.loc[date_issue["row_index"], "id"] == 4.0

    phone_issue = issues.loc[issues["issue_type"] == "invalid_phone"].iloc[0]
    assert phone_issue["row_index"] == 11
    assert phone_issue["column"] == "phone"
    assert phone_issue["original_value"] == "12345"
    assert pd.isna(phone_issue["suggested_value"])
    assert cleaned_fixture.df.loc[phone_issue["row_index"], "id"] == 11.0


def test_clean_does_not_mutate_caller_dataframe(
    messy_xlsx_table: tuple[pd.DataFrame, dict[str, object]],
    clean_config: CleanJobConfig,
) -> None:
    frame, _ = messy_xlsx_table
    before_columns = list(frame.columns)
    before_shape = frame.shape
    before_first_name = frame.loc[0, "full_name"]
    before_phone = frame.loc[0, "phone"]
    clean_dataframe(frame, clean_config.cleaning)
    assert list(frame.columns) == before_columns
    assert frame.shape == before_shape
    assert frame.loc[0, "full_name"] == before_first_name == "  jane DOE  "
    assert frame.loc[0, "phone"] == before_phone == "0712345678"


# ---------------------------------------------------------------------------
# cleaner: focused synthetic tests
# ---------------------------------------------------------------------------


def test_clean_trim_blank_rows_and_blank_columns() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 2, None, None],
            "name": ["  alice\u00a0  SMITH  ", "\u200b bob   jones \ufeff", None, "   "],
            "email": [" ALICE@Example.com ", "bob@example.com", None, " "],
            "unused": [None, None, None, None],
        }
    )
    config = CleaningConfig(
        trim_whitespace=True,
        drop_blank_rows=True,
        drop_blank_columns=True,
        casing={"name": "title", "email": "lower"},
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert result.metrics["rows_in"] == 4
    assert result.metrics["rows_out"] == 2
    assert result.metrics["blank_rows_removed"] == 2
    assert result.metrics["blank_cols_removed"] == 1
    assert "unused" not in result.df.columns
    assert result.df["name"].tolist() == ["Alice Smith", "Bob Jones"]
    assert result.df["email"].tolist() == ["alice@example.com", "bob@example.com"]
    assert result.df["id"].tolist() == [1, 2]
    assert result.metrics["casing_cells_changed"] == 3
    assert result.review_issues.empty


def test_clean_trim_disabled_keeps_whitespace() -> None:
    frame = pd.DataFrame({"name": ["  a   b  ", "c"]})
    config = CleaningConfig(
        trim_whitespace=False,
        drop_blank_rows=True,
        drop_blank_columns=True,
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert result.df["name"].tolist() == ["  a   b  ", "c"]
    assert result.metrics["whitespace_cells_cleaned"] == 0


def test_clean_drop_blank_columns_can_be_disabled() -> None:
    frame = pd.DataFrame({"id": [1, 2], "empty": [None, None]})
    config = CleaningConfig(
        drop_blank_columns=False,
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert "empty" in result.df.columns
    assert result.metrics["blank_cols_removed"] == 0


def test_clean_casing_actions_skip_nulls() -> None:
    frame = pd.DataFrame(
        {
            "name": ["john o'NEIL", None, "", "  "],
            "code": ["abc", "DEF", None, "ghi"],
        }
    )
    config = CleaningConfig(
        trim_whitespace=False,
        drop_blank_rows=False,
        drop_blank_columns=False,
        casing={"name": "title", "code": "upper"},
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert result.df.loc[0, "name"] == "John O'Neil"
    assert pd.isna(result.df.loc[1, "name"])
    assert result.df.loc[0, "code"] == "ABC"
    assert result.df.loc[1, "code"] == "DEF"
    assert result.df.loc[3, "code"] == "GHI"
    assert result.metrics["casing_cells_changed"] == 3


def test_clean_dates_formats_and_flagging() -> None:
    frame = pd.DataFrame(
        {
            "native": [date(2026, 1, 2), datetime(2026, 3, 4, 10, 30), None],
            "txt": ["12/25/2026", "31/12/2026", "TBD"],
            "iso": ["2026-07-08", "2026/07/09", ""],
        }
    )
    config = CleaningConfig(
        dates=DatesConfig(columns=["native", "txt", "iso"]),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert result.df["native"].tolist()[0] == "2026-01-02"
    assert result.df["native"].tolist()[1] == "2026-03-04"
    assert pd.isna(result.df["native"].iloc[2])
    assert result.df["txt"].tolist()[0] == "2026-12-25"
    assert result.df["txt"].tolist()[1] == "2026-12-31"
    assert pd.isna(result.df["txt"].iloc[2])
    assert result.df["iso"].tolist()[0] == "2026-07-08"
    assert result.df["iso"].tolist()[1] == "2026-07-09"
    assert pd.isna(result.df["iso"].iloc[2])

    assert "_raw_native" not in result.df.columns
    assert "_raw_iso" not in result.df.columns
    assert result.df["_raw_txt"].tolist()[2] == "TBD"
    assert result.metrics["dates_parsed"] == 6
    assert result.metrics["dates_flagged"] == 1
    assert len(result.review_issues) == 1
    issue = result.review_issues.iloc[0]
    assert issue["row_index"] == 2
    assert issue["column"] == "txt"
    assert issue["issue_type"] == "invalid_date"
    assert issue["original_value"] == "TBD"


def test_clean_dates_day_first_and_custom_output_format() -> None:
    frame = pd.DataFrame({"when": ["05/06/2026", "25/06/2026", "12/25/2026"]})
    config = CleaningConfig(
        dates=DatesConfig(columns=["when"], output_format="DD/MM/YYYY"),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    assert result.df["when"].tolist() == ["05/06/2026", "25/06/2026", "25/12/2026"]
    assert result.metrics["dates_parsed"] == 3
    assert result.metrics["dates_flagged"] == 0


def test_clean_currency_variants_and_flagging() -> None:
    frame = pd.DataFrame(
        {
            "amounts": [
                "(500)",
                "KES 4,500.00",
                "€1,250.50",
                "£300",
                "USD 99.99",
                "1,200",
                None,
                "not money",
                2500,
                2500.75,
            ]
        }
    )
    config = CleaningConfig(
        drop_blank_rows=False,
        drop_blank_columns=False,
        currency_columns=["amounts"],
        dates=DatesConfig(),
        phones=PhonesConfig(),
    )
    result = clean_dataframe(frame, config)
    values = result.df["amounts"].tolist()
    assert values[0] == -500.0
    assert values[1] == 4500.0
    assert values[2] == 1250.5
    assert values[3] == 300.0
    assert values[4] == 99.99
    assert values[5] == 1200.0
    assert pd.isna(values[6])
    assert pd.isna(values[7])
    assert values[8] == 2500.0
    assert values[9] == 2500.75

    assert result.metrics["currency_parsed"] == 8
    assert result.metrics["currency_flagged"] == 1
    assert result.df["_raw_amounts"].tolist()[7] == "not money"
    issue = result.review_issues.iloc[0]
    assert issue["row_index"] == 7
    assert issue["column"] == "amounts"
    assert issue["issue_type"] == "invalid_currency"
    assert issue["original_value"] == "not money"


def test_clean_phones_variants_and_flagging() -> None:
    frame = pd.DataFrame(
        {
            "phone": [
                "0712345678",
                "0110 223 344",
                "254712345678",
                "+254 712 345 678",
                "712345678",
                "112345678",
                712345678.0,
                254712345678.0,
                None,
                "12345",
                "+254733000111",
                "(071) 234-5678",
            ]
        }
    )
    config = CleaningConfig(
        drop_blank_rows=False,
        drop_blank_columns=False,
        dates=DatesConfig(),
        phones=PhonesConfig(columns=["phone"]),
    )
    result = clean_dataframe(frame, config)
    phones = result.df["phone"].tolist()
    expected = [
        "+254712345678",
        "+254110223344",
        "+254712345678",
        "+254712345678",
        "+254712345678",
        "+254112345678",
        "+254712345678",
        "+254712345678",
    ]
    for position, expected_phone in enumerate(expected):
        assert phones[position] == expected_phone
    assert pd.isna(phones[8])
    assert pd.isna(phones[9])
    assert phones[10] == "+254733000111"
    assert phones[11] == "+254712345678"

    assert result.metrics["phones_normalized"] == 10
    assert result.metrics["phones_flagged"] == 1
    assert result.df["_raw_phone"].tolist()[9] == "12345"
    issue = result.review_issues.iloc[0]
    assert issue["row_index"] == 9
    assert issue["column"] == "phone"
    assert issue["issue_type"] == "invalid_phone"
    assert issue["original_value"] == "12345"


# ---------------------------------------------------------------------------
# dedup
# ---------------------------------------------------------------------------


def test_dedup_fixture_exact_dedup(deduped_fixture: DedupResult) -> None:
    assert deduped_fixture.metrics["exact_removed_count"] == 2
    assert len(deduped_fixture.exact_duplicates_removed) == 2
    assert len(deduped_fixture.df) == 21
    assert deduped_fixture.df.index.tolist() == list(range(21))

    removed_emails = set(deduped_fixture.exact_duplicates_removed["email"].tolist())
    assert removed_emails == {"jane.doe@example.com", "mary.otieno@example.com"}

    remaining_emails = deduped_fixture.df["email"].tolist()
    assert remaining_emails.count("jane.doe@example.com") == 1
    assert remaining_emails.count("mary.otieno@example.com") == 1
    assert "jane.doe2@example.com" in remaining_emails


def test_dedup_fixture_fuzzy_review(deduped_fixture: DedupResult) -> None:
    review = deduped_fixture.fuzzy_review
    assert deduped_fixture.metrics == {
        "exact_removed_count": 2,
        "fuzzy_group_count": 4,
        "fuzzy_candidate_rows": 8,
    }
    assert len(review) == 8
    assert list(review.columns) == [
        "match_group_id",
        "similarity_score",
        "row_index",
        "issue_type",
        "full_name",
        "id",
        "email",
    ]
    assert (review["issue_type"] == "fuzzy_duplicate").all()
    assert (review["similarity_score"] >= 88).all()
    assert set(review["match_group_id"]) == {
        "FG-001",
        "FG-002",
        "FG-003",
        "FG-004",
    }

    by_name = {
        name: set(group["match_group_id"])
        for name, group in review.groupby("full_name")
    }
    assert "John Mwangi" in by_name and "Jon Mwangi" in by_name
    assert by_name["John Mwangi"] == by_name["Jon Mwangi"]
    assert by_name["Amina Hassan"] == by_name["Amina Hasan"]
    assert len(by_name["Jane Doe"]) == 1
    assert len(by_name["Peter Kamau"]) == 1
    assert len(by_name) == 6

    frame = deduped_fixture.df
    for _, issue in review.iterrows():
        row_index = int(issue["row_index"])
        assert row_index in frame.index
        assert frame.loc[row_index, "full_name"] == issue["full_name"]
        assert frame.loc[row_index, "email"] == issue["email"]
        assert frame.loc[row_index, "id"] == issue["id"]


def test_dedup_never_deletes_fuzzy_matches() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 2, 3, 4, 5],
            "email": [
                "john@example.com",
                "jon@example.com",
                "amina@example.com",
                "amina2@example.com",
                "other@example.com",
            ],
            "full_name": [
                "John Mwangi",
                "Jon Mwangi",
                "Amina Hassan",
                "Amina Hasan",
                "Unrelated Person",
            ],
            "note": ["a", "b", "c", "d", "e"],
        }
    )
    config = DedupConfig(exact_keys=["email"], fuzzy_keys=["full_name"], fuzzy_threshold=88)
    result = deduplicate_dataframe(frame, config)
    assert len(result.df) == 5
    assert result.metrics["exact_removed_count"] == 0
    assert result.metrics["fuzzy_group_count"] == 2
    assert result.metrics["fuzzy_candidate_rows"] == 4
    assert set(result.fuzzy_review["row_index"]) == {0, 1, 2, 3}
    assert "Unrelated Person" not in result.fuzzy_review["full_name"].tolist()


def test_dedup_blank_keys_are_never_exact_duplicates() -> None:
    frame = pd.DataFrame(
        {
            "id": [None, None, 1, 1, 2, 3],
            "email": [None, None, "a@example.com", "A@EXAMPLE.COM ", None, ""],
            "full_name": ["No Key A", "No Key B", "Alice", "Alice Dup", "No Email A", "No Email B"],
        }
    )
    config = DedupConfig(exact_keys=["email", "id"], keep="first", fuzzy_keys=[])
    result = deduplicate_dataframe(frame, config)
    assert result.metrics["exact_removed_count"] == 1
    assert len(result.df) == 5
    assert result.exact_duplicates_removed["full_name"].tolist() == ["Alice Dup"]
    assert result.df["full_name"].tolist() == [
        "No Key A",
        "No Key B",
        "Alice",
        "No Email A",
        "No Email B",
    ]
    assert len(result.fuzzy_review) == 0
    assert result.metrics["fuzzy_group_count"] == 0
    assert result.metrics["fuzzy_candidate_rows"] == 0


def test_dedup_keep_last() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 2, 3],
            "email": ["a@x.com", "A@X.COM", "b@x.com"],
            "full_name": ["First", "Second", "Other"],
        }
    )
    config = DedupConfig(exact_keys=["email"], keep="last", fuzzy_keys=[])
    result = deduplicate_dataframe(frame, config)
    assert result.metrics["exact_removed_count"] == 1
    assert result.exact_duplicates_removed["full_name"].tolist() == ["First"]
    assert result.df["full_name"].tolist() == ["Second", "Other"]
    assert result.df["id"].tolist() == [2, 3]


def test_dedup_empty_exact_keys_compares_all_non_raw_columns() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 1, 2],
            "email": ["a@x.com", "a@x.com", "b@x.com"],
            "_raw_email": ["x", "y", None],
        }
    )
    config = DedupConfig(exact_keys=[], keep="first", fuzzy_keys=[])
    result = deduplicate_dataframe(frame, config)
    assert result.metrics["exact_removed_count"] == 1
    assert len(result.df) == 2
    assert result.df["email"].tolist() == ["a@x.com", "b@x.com"]


def test_dedup_fuzzy_skips_rows_with_all_fuzzy_keys_blank() -> None:
    frame = pd.DataFrame(
        {
            "id": [1, 2, 3, 4],
            "full_name": [None, "   ", "John Mwangi", "Jon Mwangi"],
        }
    )
    config = DedupConfig(exact_keys=["id"], fuzzy_keys=["full_name"], fuzzy_threshold=88)
    result = deduplicate_dataframe(frame, config)
    assert result.metrics["fuzzy_group_count"] == 1
    assert result.metrics["fuzzy_candidate_rows"] == 2
    assert set(result.fuzzy_review["row_index"]) == {2, 3}
    assert result.df["id"].tolist() == [1, 2, 3, 4]


def test_dedup_fuzzy_threshold_controls_grouping() -> None:
    frame = pd.DataFrame({"id": [1, 2], "full_name": ["John Mwangi", "Jon Mwangi"]})
    loose = deduplicate_dataframe(
        frame,
        DedupConfig(exact_keys=["id"], fuzzy_keys=["full_name"], fuzzy_threshold=88),
    )
    assert loose.metrics["fuzzy_group_count"] == 1
    strict = deduplicate_dataframe(
        frame,
        DedupConfig(exact_keys=["id"], fuzzy_keys=["full_name"], fuzzy_threshold=100),
    )
    assert strict.metrics["fuzzy_group_count"] == 0
    assert strict.metrics["fuzzy_candidate_rows"] == 0
    assert len(strict.fuzzy_review) == 0


def test_dedup_fuzzy_keys_missing_from_frame() -> None:
    frame = pd.DataFrame({"id": [1, 2], "full_name": ["Jane Doe", "Jane Doe"]})
    config = DedupConfig(exact_keys=["id"], fuzzy_keys=["not_a_column"], fuzzy_threshold=88)
    result = deduplicate_dataframe(frame, config)
    assert result.metrics["exact_removed_count"] == 0
    assert result.metrics["fuzzy_group_count"] == 0
    assert result.metrics["fuzzy_candidate_rows"] == 0
    assert len(result.fuzzy_review) == 0


def test_dedup_does_not_mutate_caller_dataframe(
    cleaned_fixture: CleanResult, clean_config: CleanJobConfig
) -> None:
    frame = cleaned_fixture.df
    before_shape = frame.shape
    before_columns = list(frame.columns)
    deduplicate_dataframe(frame, clean_config.dedup)
    assert frame.shape == before_shape
    assert list(frame.columns) == before_columns
