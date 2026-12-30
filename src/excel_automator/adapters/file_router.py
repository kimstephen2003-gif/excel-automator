"""SHA-256 hashing and safe inbox file routing for excel-automator (Phase 6)."""

from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_FIXTURES_DIR = _PROJECT_ROOT / "tests" / "fixtures"
_CHUNK_SIZE = 64 * 1024

PROCESSING_DIR = Path("data/processing")
PROCESSED_DIR = Path("data/processed")
QUARANTINE_DIR = Path("data/quarantine")


def sha256_file(path: str | Path) -> str:
    """Return the hex SHA-256 digest of ``path`` using 64 KB chunks."""
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for block in iter(lambda: handle.read(_CHUNK_SIZE), b""):
            digest.update(block)
    return digest.hexdigest()


def _is_protected_fixture_path(path: Path) -> bool:
    resolved = path.resolve()
    protected = _FIXTURES_DIR.resolve()
    return resolved == protected or resolved.is_relative_to(protected)


def _unique_destination(dest_dir: Path, filename: str) -> Path:
    candidate = dest_dir / filename
    if not candidate.exists():
        return candidate
    stem = Path(filename).stem
    suffix = Path(filename).suffix
    counter = 1
    while True:
        candidate = dest_dir / f"{stem}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def move_file_safely(
    src: str | Path,
    dest_dir: str | Path,
    *,
    reason: str | None = None,
) -> Path:
    """Move ``src`` into ``dest_dir`` without overwriting existing files."""
    source = Path(src)
    if _is_protected_fixture_path(source):
        raise ValueError(f"Refusing to move protected fixture file: {source}")
    target_dir = Path(dest_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    destination = _unique_destination(target_dir, source.name)
    shutil.move(str(source), str(destination))
    if reason is not None:
        sidecar = destination.with_name(f"{destination.name}.reason.txt")
        sidecar.write_text(str(reason), encoding="utf-8")
    return destination
