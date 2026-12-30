"""SQLite run ledger for excel-automator (Phase 6).

Stores one row per processed source with its SHA-256 so repeated identical
inputs can be detected. Uses only the Python standard library.
"""

from __future__ import annotations

import json
import sqlite3
from contextlib import closing
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_PROTECTED_DIRS = (
    _PROJECT_ROOT / "tests" / "fixtures",
    _PROJECT_ROOT / "data" / "inbox",
)
_SUCCESS_STATUSES = ("cleaned", "merged", "reconciled")

_SCHEMA = """
CREATE TABLE IF NOT EXISTS runs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    run_at TEXT NOT NULL,
    mode TEXT NOT NULL,
    job_name TEXT NOT NULL,
    source_path TEXT NOT NULL,
    source_sha256 TEXT,
    status TEXT NOT NULL,
    rows_in INTEGER,
    rows_out INTEGER,
    output_path TEXT,
    pdf_paths TEXT,
    message TEXT
)
"""


def _guard_protected_path(db_path: Path) -> None:
    resolved = db_path.resolve()
    for protected in _PROTECTED_DIRS:
        resolved_protected = protected.resolve()
        if resolved == resolved_protected or resolved.is_relative_to(resolved_protected):
            raise ValueError(
                f"Refusing to create/write ledger DB in protected directory "
                f"{resolved_protected}: {db_path}"
            )


def _connect(db_path: str | Path) -> sqlite3.Connection:
    target = Path(db_path)
    _guard_protected_path(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(target))
    conn.row_factory = sqlite3.Row
    return conn


def init_ledger(db_path: str | Path) -> Path:
    """Create the ledger directory and ``runs`` table if needed; return the DB path."""
    target = Path(db_path)
    with closing(_connect(target)) as conn:
        with conn:
            conn.execute(_SCHEMA)
    return target.resolve()


def record_run(
    db_path: str | Path,
    *,
    mode: str,
    job_name: str,
    source_path: str | Path,
    source_sha256: str | None = None,
    status: str,
    rows_in: int | None = None,
    rows_out: int | None = None,
    output_path: str | Path | None = None,
    pdf_paths: Iterable[str | Path] | None = None,
    message: str = "",
) -> int:
    """Insert one run record and return its integer row id."""
    init_ledger(db_path)
    encoded_pdfs = (
        json.dumps([str(path) for path in pdf_paths]) if pdf_paths is not None else ""
    )
    run_at = datetime.now(timezone.utc).isoformat(timespec="seconds")
    with closing(_connect(db_path)) as conn:
        with conn:
            cursor = conn.execute(
                """
                INSERT INTO runs (
                    run_at, mode, job_name, source_path, source_sha256,
                    status, rows_in, rows_out, output_path, pdf_paths, message
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    run_at,
                    str(mode),
                    str(job_name),
                    str(source_path),
                    source_sha256,
                    str(status),
                    rows_in,
                    rows_out,
                    str(output_path) if output_path is not None else None,
                    encoded_pdfs,
                    str(message),
                ),
            )
            return int(cursor.lastrowid)


def has_successful_hash(
    db_path: str | Path, source_sha256: str, *, mode: str = "clean"
) -> bool:
    """Return ``True`` if a successful run with this hash exists in the ledger."""
    target = Path(db_path)
    if not target.is_file():
        return False
    _guard_protected_path(target)
    placeholders = ",".join("?" for _ in _SUCCESS_STATUSES)
    with closing(_connect(target)) as conn:
        row = conn.execute(
            f"SELECT 1 FROM runs WHERE source_sha256 = ? AND mode = ? "
            f"AND status IN ({placeholders}) LIMIT 1",
            (source_sha256, mode, *_SUCCESS_STATUSES),
        ).fetchone()
    return row is not None


def list_runs(
    db_path: str | Path, *, limit: int = 20, mode: str | None = None
) -> list[dict[str, Any]]:
    """Return recent ledger rows, newest first."""
    target = Path(db_path)
    if not target.is_file():
        return []
    _guard_protected_path(target)
    capped = max(1, int(limit))
    with closing(_connect(target)) as conn:
        if mode is not None:
            rows = conn.execute(
                "SELECT * FROM runs WHERE mode = ? ORDER BY id DESC LIMIT ?",
                (str(mode), capped),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM runs ORDER BY id DESC LIMIT ?", (capped,)
            ).fetchall()
    return [dict(row) for row in rows]
