"""Phase 1 smoke tests for the excel-automator scaffold."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest
import yaml

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"

REQUIRED_DIRS = [
    "configs",
    "data/inbox",
    "data/processing",
    "data/output",
    "data/processed",
    "data/quarantine",
    "src/excel_automator",
    "src/excel_automator/core",
    "src/excel_automator/adapters",
    "src/excel_automator/pipelines",
    "scripts",
    "tests/fixtures",
]

REQUIRED_FILES = [
    "AGENTS.md",
    "pyproject.toml",
    ".env.example",
    ".gitignore",
    "README.md",
    "configs/clean_default.yaml",
    "configs/merge_monthly.yaml",
    "configs/reconcile_sample.yaml",
    "configs/report_theme.yaml",
    "scripts/generate_fixtures.py",
    "src/excel_automator/__init__.py",
    "src/excel_automator/cli.py",
    "src/excel_automator/config_models.py",
    "src/excel_automator/core/__init__.py",
    "src/excel_automator/adapters/__init__.py",
    "src/excel_automator/pipelines/__init__.py",
    "tests/test_phase1_scaffold.py",
]

YAML_CONFIGS = [
    "clean_default.yaml",
    "merge_monthly.yaml",
    "reconcile_sample.yaml",
    "report_theme.yaml",
]

FIXTURE_FILES = [
    "messy_clients.xlsx",
    "messy_clients.csv",
    "formula_protected.xlsx",
    "reconcile_a.xlsx",
    "reconcile_b.xlsx",
    "monthly_tabs.xlsx",
]


def _load_yaml(name: str) -> dict:
    text = (CONFIGS_DIR / name).read_text(encoding="utf-8")
    data = yaml.safe_load(text)
    assert isinstance(data, dict), f"{name} did not parse to a mapping"
    return data


@pytest.mark.parametrize("rel_path", REQUIRED_DIRS)
def test_required_directories_exist(rel_path: str) -> None:
    assert (ROOT / rel_path).is_dir(), f"missing directory: {rel_path}"


@pytest.mark.parametrize("rel_path", REQUIRED_FILES)
def test_required_files_exist(rel_path: str) -> None:
    assert (ROOT / rel_path).is_file(), f"missing file: {rel_path}"


def test_agents_md_is_clean_rules_document() -> None:
    text = (ROOT / "AGENTS.md").read_text(encoding="utf-8")
    assert text.strip(), "AGENTS.md is empty"
    assert "<function=" not in text
    assert "<parameter=" not in text
    assert "</function>" not in text

    lowered = text.lower()
    required_phrases = [
        "core/",
        "adapters/",
        "pipelines/",
        "never overwrite raw input files",
        "timestamped",
        "review_queue",
        "generate_fixtures.py",
        ".env",
        "pandas",
        "is_string_dtype",
        "win32com",
        "pywin32_postinstall",
        "utf-8-sig",
        "cp1252",
        "latin1",
        "permissionerror",
        "pytest.exe",
        "+254",
        "reportlab",
        "smtp",
    ]
    for phrase in required_phrases:
        assert phrase in lowered, f"AGENTS.md missing rule phrase: {phrase!r}"


def test_env_example_has_no_secrets() -> None:
    text = (ROOT / ".env.example").read_text(encoding="utf-8")
    assert "SMTP_HOST=smtp.gmail.com" in text
    assert "SMTP_PORT=587" in text
    assert "SMTP_USE_TLS=true" in text
    for line in text.splitlines():
        if line.startswith(("SMTP_PASSWORD=", "SMTP_USERNAME=", "SMTP_FROM=")):
            assert line.split("=", 1)[1].strip() == "", f"secret placeholder not empty: {line}"


@pytest.mark.parametrize("config_name", YAML_CONFIGS)
def test_yaml_configs_exist_and_parse(config_name: str) -> None:
    path = CONFIGS_DIR / config_name
    assert path.is_file(), f"missing config: {config_name}"
    data = _load_yaml(config_name)
    assert data, f"config is empty: {config_name}"


def test_locked_defaults() -> None:
    clean = _load_yaml("clean_default.yaml")
    assert clean["cleaning"]["phones"]["default_country_code"] == "+254"
    assert clean["output"]["pdf_engine"] == "reportlab"
    assert clean["notify"]["email_enabled"] is False
    assert clean["input"]["protect_formulas"] is True
    assert clean["dedup"]["fuzzy_threshold"] == 88
    assert clean["output"]["archive_by_status"]["column"] == "status"

    reconcile = _load_yaml("reconcile_sample.yaml")
    assert reconcile["key_columns"] == ["id"]
    assert reconcile["compare_columns"] == ["amount_due", "status"]

    theme = _load_yaml("report_theme.yaml")
    assert theme["primary_navy"] == "#1F3A5F"
    assert theme["font"] == "Calibri"


@pytest.fixture(scope="module")
def generated_fixtures() -> subprocess.CompletedProcess[str]:
    script = ROOT / "scripts" / "generate_fixtures.py"
    result = subprocess.run(
        [sys.executable, str(script)],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert result.returncode == 0, f"fixture script failed:\n{result.stderr}"
    return result


def test_generate_fixtures_creates_all_six_files(
    generated_fixtures: subprocess.CompletedProcess[str],
) -> None:
    for name in FIXTURE_FILES:
        path = FIXTURES_DIR / name
        assert path.is_file(), f"missing fixture: {name}"
        assert path.stat().st_size > 0, f"empty fixture: {name}"
    for name in FIXTURE_FILES:
        assert name in generated_fixtures.stdout, f"summary missing {name}"


def test_formula_protected_xlsx_has_live_formulas(
    generated_fixtures: subprocess.CompletedProcess[str],
) -> None:
    wb = openpyxl.load_workbook(FIXTURES_DIR / "formula_protected.xlsx", data_only=False)
    try:
        formulas = [
            cell.value
            for ws in wb.worksheets
            for row in ws.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
    finally:
        wb.close()

    assert "=B2*C2" in formulas
    assert "=SUM(D2:D5)" in formulas
    assert "=COUNTA(A2:A5)" in formulas


def test_messy_clients_csv_encoding_fallback(
    generated_fixtures: subprocess.CompletedProcess[str],
) -> None:
    path = FIXTURES_DIR / "messy_clients.csv"
    raw = path.read_bytes()

    with pytest.raises(UnicodeDecodeError):
        raw.decode("utf-8")

    text = raw.decode("cp1252")
    assert "René" in text
    assert "€" in text
    assert "£" in text
    assert "’" in text


def test_messy_clients_xlsx_structure(
    generated_fixtures: subprocess.CompletedProcess[str],
) -> None:
    wb = openpyxl.load_workbook(FIXTURES_DIR / "messy_clients.xlsx", data_only=True)
    try:
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        max_row = ws.max_row
    finally:
        wb.close()

    assert headers[:10] == [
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
    ]
    assert headers[10] == "unused_blank_col"
    assert max_row == 26  # header + 25 data rows


def _cli_executable() -> Path:
    name = "excel-automator.exe" if sys.platform == "win32" else "excel-automator"
    return Path(sys.executable).parent / name


def test_cli_version_command() -> None:
    exe = _cli_executable()
    if exe.exists():
        result = subprocess.run(
            [str(exe), "version"],
            capture_output=True,
            text=True,
            timeout=60,
        )
        assert result.returncode == 0, result.stderr
        stdout = result.stdout
    else:
        from typer.testing import CliRunner

        from excel_automator.cli import app

        result = CliRunner().invoke(app, ["version"])
        assert result.exit_code == 0, result.output
        stdout = result.stdout

    assert "excel-automator 0.1.0" in stdout
    assert "0.1.0" in stdout
