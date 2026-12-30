"""Optional isolated pywin32 Excel COM PDF exporter for excel-automator (Phase 5).

Windows-only extra. COM modules are imported lazily so this adapter can be
imported safely on any platform without pywin32 installed.
"""

from __future__ import annotations

import os
from importlib.util import find_spec
from pathlib import Path
from typing import Any
import sys

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_PROTECTED_DIRS = (
    _PROJECT_ROOT / "tests" / "fixtures",
    _PROJECT_ROOT / "data" / "inbox",
)

_UNAVAILABLE_MSG = (
    "excel-com is an optional Windows-only extra and is not available in this "
    "environment; install pywin32 in a system Python or use pdf_engine: reportlab."
)


class ExcelComUnavailableError(RuntimeError):
    """Raised when Excel COM automation is unavailable or fails."""


def _guard_protected_path(target: Path) -> None:
    resolved = target.resolve()
    for protected in _PROTECTED_DIRS:
        resolved_protected = protected.resolve()
        if resolved == resolved_protected or resolved.is_relative_to(resolved_protected):
            raise ValueError(
                f"Refusing to write PDF into protected directory "
                f"{resolved_protected}: {target}"
            )


def is_excel_com_available() -> bool:
    """Return ``True`` only on Windows with both pywin32 COM modules present."""
    if sys.platform != "win32":
        return False
    try:
        win32com_spec = find_spec("win32com.client")
    except (ModuleNotFoundError, ImportError, ValueError):
        return False
    if win32com_spec is None:
        return False
    try:
        pythoncom_spec = find_spec("pythoncom")
    except (ModuleNotFoundError, ImportError, ValueError):
        return False
    return pythoncom_spec is not None


def _lazy_com_modules() -> tuple[Any, Any]:
    try:
        import pythoncom
        import win32com.client
    except (ImportError, ModuleNotFoundError, OSError) as exc:
        raise ExcelComUnavailableError(f"{_UNAVAILABLE_MSG} ({exc})") from exc
    return pythoncom, win32com.client


def export_workbook_pdf_com(
    workbook_path: str | Path,
    pdf_path: str | Path,
    *,
    sheet_names: list[str] | None = None,
) -> Path:
    """Export ``workbook_path`` to ``pdf_path`` via Excel COM; never save the workbook."""
    target = Path(pdf_path).resolve()
    _guard_protected_path(target)
    source = Path(workbook_path).resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Workbook not found: {source}")
    if not is_excel_com_available():
        raise ExcelComUnavailableError(_UNAVAILABLE_MSG)

    pythoncom, win32com_client = _lazy_com_modules()
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target.with_name(f"{target.name}.tmp.pdf")
    excel: Any = None
    wb: Any = None
    co_initialized = False
    try:
        pythoncom.CoInitialize()
        co_initialized = True
        try:
            excel = win32com_client.DispatchEx("Excel.Application")
        except Exception as exc:
            raise ExcelComUnavailableError(
                f"{_UNAVAILABLE_MSG} (COM dispatch failed: {exc})"
            ) from exc
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(source), ReadOnly=True)
        if sheet_names:
            wanted = {str(name).lower() for name in sheet_names}
            for sheet in wb.Worksheets:
                sheet.Visible = -1 if str(sheet.Name).lower() in wanted else 0
        wb.ExportAsFixedFormat(0, str(tmp_path))
        os.replace(tmp_path, target)
        return target
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        if co_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
