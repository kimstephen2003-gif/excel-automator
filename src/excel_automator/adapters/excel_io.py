"""Excel/CSV file I/O adapters for excel-automator (Phase 2A)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

CSV_ENCODINGS = ("utf-8-sig", "cp1252", "latin1")
SUPPORTED_EXCEL_EXTENSIONS = {".xlsx", ".xlsm"}
SUPPORTED_EXTENSIONS = SUPPORTED_EXCEL_EXTENSIONS | {".csv"}

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_PROTECTED_OUTPUT_DIRS = (
    _PROJECT_ROOT / "tests" / "fixtures",
    _PROJECT_ROOT / "data" / "inbox",
)


class FormulaProtectionError(Exception):
    """Raised when formulas are detected and formula protection is enabled."""


class FileLockedError(Exception):
    """Raised when a file cannot be accessed because it is open in Excel."""


class UnsupportedFileError(Exception):
    """Raised when a file extension is not supported by the reader."""


def _resolve_target_sheet(workbook: openpyxl.Workbook, sheet_name: str | None) -> str | None:
    if sheet_name is None:
        return workbook.sheetnames[0] if workbook.sheetnames else None
    if sheet_name not in workbook.sheetnames:
        raise ValueError(
            f"Sheet {sheet_name!r} not found; available sheets: {workbook.sheetnames}"
        )
    return sheet_name


def detect_formulas(
    path: str | Path, sheet_name: str | None = None
) -> list[tuple[str, str, str]]:
    """Return ``(sheet_title, cell_coordinate, formula_string)`` for every formula cell."""
    file_path = Path(path)
    extension = file_path.suffix.lower()
    if extension == ".csv":
        return []
    if extension not in SUPPORTED_EXCEL_EXTENSIONS:
        raise UnsupportedFileError(
            f"Unsupported file type {extension!r} for formula detection: {file_path}"
        )

    try:
        workbook = openpyxl.load_workbook(
            file_path, data_only=False, read_only=True
        )
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot open {file_path} - it may be open in Excel. "
            "Close the file in Excel and try again."
        ) from exc

    formulas: list[tuple[str, str, str]] = []
    try:
        if sheet_name is not None:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(
                    f"Sheet {sheet_name!r} not found in {file_path.name}; "
                    f"available sheets: {workbook.sheetnames}"
                )
            worksheets = [workbook[sheet_name]]
        else:
            worksheets = list(workbook.worksheets)

        for worksheet in worksheets:
            for row in worksheet.iter_rows():
                for cell in row:
                    value = cell.value
                    if isinstance(value, str) and value.startswith("="):
                        formulas.append((worksheet.title, cell.coordinate, value))
    finally:
        workbook.close()
    return formulas


def _read_csv_with_fallback(
    file_path: Path, header_row: int
) -> tuple[pd.DataFrame, str]:
    last_error: UnicodeDecodeError | None = None
    for encoding in CSV_ENCODINGS:
        try:
            frame = pd.read_csv(
                file_path,
                encoding=encoding,
                dtype=str,
                keep_default_na=False,
                header=header_row,
            )
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
        except PermissionError as exc:
            raise FileLockedError(
                f"Cannot read {file_path} - it may be open in Excel. "
                "Close the file in Excel and try again."
            ) from exc
        return frame, encoding

    raise ValueError(
        f"Could not decode CSV file {file_path} with any of {CSV_ENCODINGS}: {last_error}"
    )


def _empty_strings_to_none(frame: pd.DataFrame) -> pd.DataFrame:
    data: dict[Any, list[Any]] = {}
    for column in frame.columns:
        values = frame[column].tolist()
        data[column] = [
            None if isinstance(value, str) and value == "" else value
            for value in values
        ]
    return pd.DataFrame(data, columns=frame.columns)


def read_table(
    path: str | Path,
    *,
    sheet_name: str | None = None,
    header_row: int = 0,
    protect_formulas: bool = True,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Read an Excel sheet or CSV file into a DataFrame plus metadata."""
    file_path = Path(path)
    extension = file_path.suffix.lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise UnsupportedFileError(
            f"Unsupported file type {extension!r} for {file_path}. "
            "Supported extensions: .xlsx, .xlsm, .csv"
        )
    if not file_path.is_file():
        raise FileNotFoundError(f"Input file not found: {file_path}")

    metadata: dict[str, Any] = {
        "source_path": str(file_path),
        "file_type": extension.lstrip("."),
        "sheet_name": None,
        "encoding": None,
        "row_count": 0,
        "col_count": 0,
        "formula_count": 0,
        "formula_samples": [],
    }

    if extension in SUPPORTED_EXCEL_EXTENSIONS:
        formulas = detect_formulas(file_path, sheet_name)
        metadata["formula_count"] = len(formulas)
        metadata["formula_samples"] = formulas[:3]

        if protect_formulas and formulas:
            sample_text = "; ".join(
                f"{sheet}!{coord}: {formula}" for sheet, coord, formula in formulas[:3]
            )
            raise FormulaProtectionError(
                f"{file_path.name} contains {len(formulas)} formula cell(s) and "
                f"protect_formulas is enabled. First {min(3, len(formulas))}: "
                f"{sample_text}"
            )

        try:
            workbook = openpyxl.load_workbook(
                file_path, read_only=True, data_only=False
            )
        except PermissionError as exc:
            raise FileLockedError(
                f"Cannot read {file_path} - it may be open in Excel. "
                "Close the file in Excel and try again."
            ) from exc
        try:
            resolved_sheet = _resolve_target_sheet(workbook, sheet_name)
        finally:
            workbook.close()
        metadata["sheet_name"] = resolved_sheet

        try:
            frame = pd.read_excel(
                file_path,
                sheet_name=resolved_sheet if resolved_sheet is not None else 0,
                header=header_row,
                engine="openpyxl",
                keep_default_na=True,
            )
        except PermissionError as exc:
            raise FileLockedError(
                f"Cannot read {file_path} - it may be open in Excel. "
                "Close the file in Excel and try again."
            ) from exc
    else:
        frame, encoding = _read_csv_with_fallback(file_path, header_row)
        frame = _empty_strings_to_none(frame)
        metadata["encoding"] = encoding

    metadata["row_count"] = int(len(frame))
    metadata["col_count"] = int(len(frame.columns))
    return frame, metadata


def write_clean_workbook(
    output_path: str | Path, sheets: dict[str, pd.DataFrame]
) -> Path:
    """Write named DataFrames to an .xlsx workbook without touching raw inputs."""
    target = Path(output_path)
    resolved_target = target.resolve()

    for protected_dir in _PROTECTED_OUTPUT_DIRS:
        resolved_dir = protected_dir.resolve()
        if resolved_target == resolved_dir or resolved_target.is_relative_to(resolved_dir):
            raise ValueError(
                f"Refusing to write output inside protected raw-input directory "
                f"{resolved_dir}: {target}"
            )

    if not sheets:
        raise ValueError("No sheets provided to write_clean_workbook")

    target.parent.mkdir(parents=True, exist_ok=True)

    try:
        with pd.ExcelWriter(target, engine="openpyxl") as writer:
            for sheet_name, frame in sheets.items():
                frame.to_excel(writer, sheet_name=sheet_name, index=False)
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot write {target} - it may be open in Excel. "
            "Close the file in Excel and try again."
        ) from exc

    return target


def read_all_sheets(
    path: str | Path, *, header_row: int = 0, protect_formulas: bool = True
) -> dict[str, tuple[pd.DataFrame, dict[str, Any]]]:
    """Read every non-empty sheet of an Excel file (or a CSV as a single sheet)."""
    file_path = Path(path)
    extension = file_path.suffix.lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise UnsupportedFileError(
            f"Unsupported file type {extension!r} for {file_path}. "
            "Supported extensions: .xlsx, .xlsm, .csv"
        )
    if not file_path.is_file():
        raise FileNotFoundError(f"Input file not found: {file_path}")

    if extension == ".csv":
        frame, metadata = read_table(
            file_path, header_row=header_row, protect_formulas=protect_formulas
        )
        return {file_path.stem: (frame, metadata)}

    formulas = detect_formulas(file_path)
    if protect_formulas and formulas:
        sample_text = "; ".join(
            f"{sheet}!{coord}: {formula}"
            for sheet, coord, formula in formulas[:3]
        )
        raise FormulaProtectionError(
            f"{file_path.name} contains {len(formulas)} formula cell(s) and "
            f"protect_formulas is enabled. First {min(3, len(formulas))}: "
            f"{sample_text}"
        )

    try:
        workbook = openpyxl.load_workbook(
            file_path, read_only=True, data_only=False
        )
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot read {file_path} - it may be open in Excel. "
            "Close the file in Excel and try again."
        ) from exc

    result: dict[str, tuple[pd.DataFrame, dict[str, Any]]] = {}
    try:
        for worksheet in workbook.worksheets:
            if worksheet.max_row is None or worksheet.max_row <= 1:
                continue
            sheet_name = worksheet.title
            frame, metadata = read_table(
                file_path,
                sheet_name=sheet_name,
                header_row=header_row,
                protect_formulas=protect_formulas,
            )
            result[sheet_name] = (frame, metadata)
    finally:
        workbook.close()
    return result
