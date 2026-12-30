"""Phase 6 tests: SQLite ledger, file routing, SMTP notifications, and CLI ops."""

from __future__ import annotations

import hashlib
import shutil
import smtplib
from pathlib import Path
from typing import Any

import pytest
from typer.testing import CliRunner

from excel_automator.adapters import notifier
from excel_automator.adapters.file_router import (
    _is_protected_fixture_path,
    _unique_destination,
    move_file_safely,
    sha256_file,
)
from excel_automator.adapters.notifier import NotifyResult, send_run_notification
from excel_automator.adapters.run_ledger import (
    has_successful_hash,
    init_ledger,
    list_runs,
    record_run,
)
from excel_automator.cli import app
from excel_automator.config_models import (
    NotifyConfig,
    load_clean_config,
    load_merge_config,
    load_reconcile_config,
)
from excel_automator.pipelines.batch_pipeline import (
    run_merge_pipeline,
    run_reconcile_pipeline,
)
from excel_automator.pipelines.clean_pipeline import run_clean_pipeline

ROOT = Path(__file__).resolve().parents[1]
CONFIGS_DIR = ROOT / "configs"
FIXTURES_DIR = ROOT / "tests" / "fixtures"
MESSY_FIXTURE = FIXTURES_DIR / "messy_clients.xlsx"
FORMULA_FIXTURE = FIXTURES_DIR / "formula_protected.xlsx"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# ---------------------------------------------------------------------------
# run_ledger
# ---------------------------------------------------------------------------


def test_run_ledger_init_record_list_and_hash(tmp_path: Path) -> None:
    db = tmp_path / "ledger.db"
    assert init_ledger(db) == db.resolve()
    assert list_runs(db) == []
    assert has_successful_hash(db, "abc") is False

    first = record_run(
        db,
        mode="clean",
        job_name="default_cleanup",
        source_path="data/inbox/a.xlsx",
        source_sha256="aaa",
        status="cleaned",
        rows_in=25,
        rows_out=21,
        output_path="data/output/a_cleaned.xlsx",
        pdf_paths=["data/output/a_summary.pdf"],
        message="Wrote a_cleaned.xlsx",
    )
    second = record_run(
        db,
        mode="merge",
        job_name="monthly_merge",
        source_path="tests/fixtures/monthly_tabs.xlsx",
        source_sha256="bbb",
        status="merged",
        rows_out=15,
    )
    third = record_run(
        db,
        mode="clean",
        job_name="default_cleanup",
        source_path="data/inbox/b.xlsx",
        source_sha256="ccc",
        status="error",
        message="Failed",
    )
    assert (first, second, third) == (1, 2, 3)

    runs = list_runs(db)
    assert [row["id"] for row in runs] == [3, 2, 1]
    assert [row["mode"] for row in list_runs(db, mode="clean")] == ["clean", "clean"]
    assert runs[2]["source_sha256"] == "aaa"
    assert '"data/output/a_summary.pdf"' in runs[2]["pdf_paths"]
    assert runs[0]["rows_out"] is None
    assert has_successful_hash(db, "aaa", mode="clean") is True
    assert has_successful_hash(db, "aaa", mode="merge") is False
    assert has_successful_hash(db, "ccc", mode="clean") is False


def test_run_ledger_missing_db_and_safety_guard(tmp_path: Path) -> None:
    missing = tmp_path / "nonexistent.db"
    assert list_runs(missing) == []
    assert has_successful_hash(missing, "anything") is False
    with pytest.raises(ValueError):
        init_ledger(FIXTURES_DIR / "forbidden.db")
    with pytest.raises(ValueError):
        record_run(
            ROOT / "data" / "inbox" / "forbidden.db",
            mode="clean",
            job_name="x",
            source_path="x.xlsx",
            status="cleaned",
        )


# ---------------------------------------------------------------------------
# file_router
# ---------------------------------------------------------------------------


def test_sha256_file_deterministic(tmp_path: Path) -> None:
    target = tmp_path / "sample.bin"
    target.write_bytes(b"excel-automator" * 10000)
    expected = hashlib.sha256(target.read_bytes()).hexdigest()
    assert sha256_file(target) == expected
    assert sha256_file(str(target)) == expected


def test_unique_destination_collision_suffixes(tmp_path: Path) -> None:
    dest = tmp_path / "processed"
    dest.mkdir()
    (dest / "report.xlsx").write_bytes(b"original")
    assert _unique_destination(dest, "report.xlsx").name == "report_1.xlsx"
    (dest / "report_1.xlsx").write_bytes(b"first copy")
    assert _unique_destination(dest, "report.xlsx").name == "report_2.xlsx"


def test_move_file_safely_quarantine_and_reason(tmp_path: Path) -> None:
    src = tmp_path / "inbox" / "bad.xlsx"
    src.parent.mkdir(parents=True)
    src.write_bytes(b"data")
    quarantine = tmp_path / "quarantine"
    destination = move_file_safely(src, quarantine, reason="Formula protection error")
    assert destination == quarantine / "bad.xlsx"
    assert destination.read_bytes() == b"data"
    assert not src.exists()
    sidecar = quarantine / "bad.xlsx.reason.txt"
    assert sidecar.is_file()
    assert sidecar.read_text(encoding="utf-8") == "Formula protection error"


def test_file_router_refuses_fixtures_including_traversal(tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        move_file_safely(MESSY_FIXTURE, tmp_path / "processed")
    traversal = FIXTURES_DIR / ".." / "fixtures" / "messy_clients.xlsx"
    assert _is_protected_fixture_path(traversal) is True
    with pytest.raises(ValueError):
        move_file_safely(traversal, tmp_path / "processed")


# ---------------------------------------------------------------------------
# notifier
# ---------------------------------------------------------------------------


def test_notifier_skips_when_disabled_or_no_recipients(tmp_path: Path) -> None:
    result = send_run_notification(
        NotifyConfig(email_enabled=False, recipients=["ops@example.com"]),
        subject="s",
        body="b",
    )
    assert result == NotifyResult(False, "Email skipped (email_enabled is False in config).")

    result = send_run_notification(
        NotifyConfig(email_enabled=True, recipients=[]),
        subject="s",
        body="b",
    )
    assert result == NotifyResult(False, "Email skipped (no recipients configured).")


def test_notifier_skips_when_smtp_env_missing(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    for key in ("SMTP_HOST", "SMTP_PORT", "SMTP_USERNAME", "SMTP_PASSWORD", "SMTP_FROM"):
        monkeypatch.delenv(key, raising=False)
    result = send_run_notification(
        NotifyConfig(email_enabled=True, recipients=["ops@example.com"]),
        subject="s",
        body="b",
    )
    assert result.sent is False
    assert "missing SMTP env vars" in result.message
    assert "SMTP_HOST" in result.message


class _FakeSMTP:
    instances: list[_FakeSMTP] = []

    def __init__(self, host: str, port: int, timeout: int = 15) -> None:
        self.host = host
        self.port = port
        self.timeout = timeout
        self.started_tls = False
        self.logged_in: tuple[str, str] | None = None
        self.sent_messages: list[Any] = []
        _FakeSMTP.instances.append(self)

    def __enter__(self) -> _FakeSMTP:
        return self

    def __exit__(self, *args: Any) -> None:
        return None

    def starttls(self, context: Any = None) -> None:
        self.started_tls = True

    def login(self, user: str, password: str) -> None:
        self.logged_in = (user, password)

    def send_message(self, message: Any) -> None:
        self.sent_messages.append(message)


def test_notifier_sends_with_starttls_and_attachment(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    _FakeSMTP.instances = []
    monkeypatch.setenv("SMTP_HOST", "smtp.example.com")
    monkeypatch.setenv("SMTP_PORT", "587")
    monkeypatch.setenv("SMTP_USERNAME", "sender@example.com")
    monkeypatch.setenv("SMTP_PASSWORD", "super-secret-value")
    monkeypatch.setenv("SMTP_FROM", "sender@example.com")
    monkeypatch.setenv("SMTP_USE_TLS", "true")
    monkeypatch.setattr(notifier.smtplib, "SMTP", _FakeSMTP)

    attachment = tmp_path / "report.pdf"
    attachment.write_bytes(b"%PDF-1.4 sample")
    missing = tmp_path / "does_not_exist.pdf"
    result = send_run_notification(
        NotifyConfig(email_enabled=True, recipients=["ops@example.com"]),
        subject="Clean done",
        body="All good",
        attachments=[attachment, missing],
    )
    assert result.sent is True
    assert len(_FakeSMTP.instances) == 1
    smtp = _FakeSMTP.instances[0]
    assert smtp.started_tls is True
    assert smtp.logged_in == ("sender@example.com", "super-secret-value")
    assert len(smtp.sent_messages) == 1
    msg = smtp.sent_messages[0]
    assert msg["Subject"] == "Clean done"
    assert len(msg.get_payload()) == 2
    assert "super-secret-value" not in result.message


def test_notifier_handles_smtp_exception_without_leaking_password(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class _FailingSMTP(_FakeSMTP):
        def send_message(self, message: Any) -> None:
            raise smtplib.SMTPException("auth failed for super-secret-value")

    monkeypatch.setenv("SMTP_HOST", "smtp.example.com")
    monkeypatch.setenv("SMTP_PORT", "587")
    monkeypatch.setenv("SMTP_USERNAME", "sender@example.com")
    monkeypatch.setenv("SMTP_PASSWORD", "super-secret-value")
    monkeypatch.setenv("SMTP_FROM", "sender@example.com")
    monkeypatch.setattr(notifier.smtplib, "SMTP", _FailingSMTP)

    result = send_run_notification(
        NotifyConfig(email_enabled=True, recipients=["ops@example.com"]),
        subject="Clean done",
        body="All good",
    )
    assert result.sent is False
    assert result.message.startswith("Email failed:")
    assert "super-secret-value" not in result.message
    assert "***" in result.message


# ---------------------------------------------------------------------------
# End-to-end clean pipeline routing & ledger
# ---------------------------------------------------------------------------


def test_clean_pipeline_move_files_ledger_and_skip_seen(tmp_path: Path) -> None:
    hash_before = {p.name: _sha256(p) for p in FIXTURES_DIR.iterdir() if p.is_file()}
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    inbox = tmp_path / "inbox"
    inbox.mkdir()
    ledger = tmp_path / "ledger.db"
    clean_inbox = inbox / "messy_clients.xlsx"
    shutil.copy2(MESSY_FIXTURE, clean_inbox)
    clean_hash = _sha256(clean_inbox)
    shutil.copy2(FORMULA_FIXTURE, inbox / "formula_protected.xlsx")

    report = run_clean_pipeline(
        config,
        input_path=inbox,
        output_base_dir=tmp_path / "output",
        move_files=True,
        ledger_path=ledger,
        processing_dir=tmp_path / "processing",
        processed_dir=tmp_path / "processed",
        quarantine_dir=tmp_path / "quarantine",
    )
    assert report.output_dir is not None
    assert not list(inbox.iterdir())
    assert not list((tmp_path / "processing").iterdir())
    assert (tmp_path / "processed" / "messy_clients.xlsx").is_file()
    quarantined = tmp_path / "quarantine" / "formula_protected.xlsx"
    assert quarantined.is_file()
    assert (tmp_path / "quarantine" / "formula_protected.xlsx.reason.txt").is_file()

    rows = list_runs(ledger)
    assert len(rows) == 2
    by_name = {Path(row["source_path"]).name: row for row in rows}
    assert by_name["messy_clients.xlsx"]["status"] == "cleaned"
    assert by_name["messy_clients.xlsx"]["source_sha256"] == clean_hash
    assert by_name["formula_protected.xlsx"]["status"] == "skipped"
    assert has_successful_hash(ledger, clean_hash, mode="clean") is True

    fresh_copy = inbox / "messy_clients.xlsx"
    shutil.copy2(MESSY_FIXTURE, fresh_copy)
    assert _sha256(fresh_copy) == clean_hash
    repeat = run_clean_pipeline(
        config,
        input_path=inbox,
        output_base_dir=tmp_path / "output",
        move_files=True,
        skip_seen=True,
        ledger_path=ledger,
        processing_dir=tmp_path / "processing",
        processed_dir=tmp_path / "processed",
        quarantine_dir=tmp_path / "quarantine",
    )
    assert repeat.files[0].status == "skipped"
    assert repeat.files[0].message == "Already processed (matching SHA-256 in ledger)"
    assert len(list_runs(ledger)) == 3
    assert {p.name: _sha256(p) for p in FIXTURES_DIR.iterdir() if p.is_file()} == hash_before


def test_clean_pipeline_move_files_refuses_fixtures(tmp_path: Path) -> None:
    hash_before = _sha256(MESSY_FIXTURE)
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    with pytest.raises(ValueError):
        run_clean_pipeline(
            config,
            input_path=MESSY_FIXTURE,
            output_base_dir=tmp_path / "output",
            move_files=True,
        )
    assert _sha256(MESSY_FIXTURE) == hash_before


def test_clean_pipeline_dry_run_writes_no_ledger_or_moves(tmp_path: Path) -> None:
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    inbox = tmp_path / "inbox"
    inbox.mkdir()
    shutil.copy2(MESSY_FIXTURE, inbox / "messy_clients.xlsx")
    ledger = tmp_path / "ledger.db"

    report = run_clean_pipeline(
        config,
        input_path=inbox,
        output_base_dir=tmp_path / "output",
        dry_run=True,
        ledger_path=ledger,
        move_files=True,
        skip_seen=True,
        processing_dir=tmp_path / "processing",
        processed_dir=tmp_path / "processed",
        quarantine_dir=tmp_path / "quarantine",
    )
    assert report.dry_run is True
    assert not ledger.exists()
    assert (inbox / "messy_clients.xlsx").is_file()
    assert not (tmp_path / "processing").exists()
    assert not (tmp_path / "output").exists()


# ---------------------------------------------------------------------------
# Batch pipelines ledger
# ---------------------------------------------------------------------------


def test_merge_and_reconcile_pipelines_log_to_ledger(tmp_path: Path) -> None:
    ledger = tmp_path / "ledger.db"
    merge_config = load_merge_config(CONFIGS_DIR / "merge_monthly.yaml")
    run_merge_pipeline(
        merge_config,
        input_path=FIXTURES_DIR / "monthly_tabs.xlsx",
        output_base_dir=tmp_path / "out",
        all_sheets=True,
        ledger_path=ledger,
    )
    reconcile_config = load_reconcile_config(CONFIGS_DIR / "reconcile_sample.yaml")
    run_reconcile_pipeline(
        reconcile_config,
        output_base_dir=tmp_path / "out",
        ledger_path=ledger,
    )
    rows = list_runs(ledger)
    modes = {row["mode"] for row in rows}
    statuses = {row["status"] for row in rows}
    assert modes == {"merge", "reconcile"}
    assert "merged" in statuses
    assert "reconciled" in statuses
    assert all(row["source_sha256"] for row in rows)


# ---------------------------------------------------------------------------
# CLI smoke tests
# ---------------------------------------------------------------------------


def test_cli_clean_no_ledger_dry_run(tmp_path: Path) -> None:
    result = CliRunner().invoke(
        app,
        [
            "clean",
            "--input",
            str(MESSY_FIXTURE),
            "--no-ledger",
            "--dry-run",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "DRY RUN" in result.output


def test_cli_merge_enriched_table(tmp_path: Path) -> None:
    result = CliRunner().invoke(
        app,
        [
            "merge",
            "--input",
            str(FIXTURES_DIR / "monthly_tabs.xlsx"),
            "--all-sheets",
            "--no-ledger",
            "--dry-run",
        ],
    )
    assert result.exit_code == 0, result.output
    assert "15" in result.output
    assert "3" in result.output


def test_cli_reconcile_enriched_table(tmp_path: Path) -> None:
    result = CliRunner().invoke(
        app,
        ["reconcile", "--no-ledger", "--dry-run"],
    )
    assert result.exit_code == 0, result.output
    assert "reconcile_a.xlsx" in result.output
    assert "reconcile_b.xlsx" in result.output
    assert "12" in result.output
    assert "6" in result.output
    assert "2" in result.output


def test_cli_history_missing_db(tmp_path: Path) -> None:
    missing = tmp_path / "missing.db"
    result = CliRunner().invoke(app, ["history", "--ledger-db", str(missing)])
    assert result.exit_code == 0, result.output
    assert "No recorded runs yet." in result.output
    assert not missing.exists()


def test_cli_history_reads_recorded_runs(tmp_path: Path) -> None:
    db = tmp_path / "ledger.db"
    record_run(
        db,
        mode="clean",
        job_name="default_cleanup",
        source_path="messy_clients.xlsx",
        source_sha256="deadbeef",
        status="cleaned",
        rows_in=25,
        rows_out=21,
        output_path="data/output/run/messy_clients_cleaned.xlsx",
    )
    result = CliRunner().invoke(app, ["history", "--ledger-db", str(db), "--mode", "clean"])
    assert result.exit_code == 0, result.output
    assert "default_cleanup" in result.output
    assert "cleaned" in result.output


def test_fixture_sha256_unchanged() -> None:
    expected = {
        "messy_clients.xlsx": _sha256(MESSY_FIXTURE),
        "formula_protected.xlsx": _sha256(FORMULA_FIXTURE),
    }
    config = load_clean_config(CONFIGS_DIR / "clean_default.yaml")
    CliRunner().invoke(
        app,
        ["clean", "--input", str(MESSY_FIXTURE), "--no-ledger", "--dry-run"],
    )
    run_clean_pipeline(config, input_path=MESSY_FIXTURE, dry_run=True)
    assert _sha256(MESSY_FIXTURE) == expected["messy_clients.xlsx"]
    assert _sha256(FORMULA_FIXTURE) == expected["formula_protected.xlsx"]
