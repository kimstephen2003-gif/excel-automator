"""Excel workbook formatter for excel-automator (Phase 4).

Applies theme styling, Excel Tables, conditional formatting, dropdown
data validations, a linked TOC, hyperlink sanitization, and clean number
/ID/date formats to an .xlsx workbook.
"""

from __future__ import annotations

import os
import re
from pathlib import Path
from typing import Any

import pandas as pd
import yaml
from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

_PROJECT_ROOT = Path(__file__).resolve().parents[3]
_PROTECTED_DIRS = (
    _PROJECT_ROOT / "tests" / "fixtures",
    _PROJECT_ROOT / "data" / "inbox",
)

_DEFAULT_THEME: dict[str, Any] = {
    "primary_navy": "1F3A5F",
    "accent_slate": "3B6E8C",
    "soft_alt_row": "F4F6F9",
    "warn_amber": "FFF3CD",
    "error_red": "F8D7DA",
    "font": "Calibri",
    "header_size": 11,
    "body_size": 10,
    "max_column_width": 45,
    "min_column_width": 12,
}

_COLOR_KEYS = ("primary_navy", "accent_slate", "soft_alt_row", "warn_amber", "error_red")
_CURRENCY_HEADERS = {"amount_due", "amount_paid", "amount", "total_due", "value_a", "value_b"}
_DATE_HEADERS = {"invoice_date", "due_date"}
_UNSAFE_SCHEME_RE = re.compile(r"^\s*(javascript|vbscript)\s*:", re.IGNORECASE)
_TABLE_NAME_RE = re.compile(r"[^A-Za-z0-9_]")
_REF_RANGE_RE = re.compile(r"([A-Z]+)(\d+):([A-Z]+)(\d+)")


# ---------------------------------------------------------------------------
# Theme loading
# ---------------------------------------------------------------------------


def load_theme(path: str | Path | None = "configs/report_theme.yaml") -> dict[str, Any]:
    """Load the theme mapping, stripping leading ``#`` from hex colors."""
    theme = dict(_DEFAULT_THEME)
    if path is None:
        path = "configs/report_theme.yaml"
    config_path = Path(path)
    if not config_path.is_file():
        return theme
    try:
        raw_text = config_path.read_text(encoding="utf-8")
    except OSError:
        return theme
    try:
        data = yaml.safe_load(raw_text)
    except yaml.YAMLError:
        return theme
    if not isinstance(data, dict):
        return theme
    for key in theme:
        if key in data:
            theme[key] = data[key]
    for key in _COLOR_KEYS:
        value = theme[key]
        if isinstance(value, str) and value.startswith("#"):
            theme[key] = value.lstrip("#")
    return theme


# ---------------------------------------------------------------------------
# Hyperlink sanitization
# ---------------------------------------------------------------------------


def sanitize_hyperlinks(ws: Any) -> int:
    """Strip unsafe URL schemes and stray whitespace on http(s) URLs."""
    sanitized = 0
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if not isinstance(value, str) or value.startswith("="):
                continue
            match = _UNSAFE_SCHEME_RE.match(value)
            if match is not None:
                stripped = value[match.end():].strip()
                cell.value = stripped
                sanitized += 1
                continue
            if "http://" in value or "https://" in value:
                stripped = value.strip()
                if stripped != value:
                    cell.value = stripped
                    sanitized += 1
    return sanitized


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------


def _solid_fill(color: str) -> PatternFill:
    return PatternFill(start_color=color, end_color=color, fill_type="solid")


def _col_index(letter: str) -> int:
    result = 0
    for char in letter.upper():
        result = result * 26 + (ord(char) - 64)
    return result


def _parse_ref(ref: str) -> tuple[int, int, int, int] | None:
    """Parse a range like ``A1:C5`` (optionally sheet-qualified)."""
    text = str(ref)
    if "!" in text:
        text = text.split("!", 1)[1]
    match = _REF_RANGE_RE.match(text.strip())
    if match is None:
        return None
    return (
        _col_index(match.group(1)),
        int(match.group(2)),
        _col_index(match.group(3)),
        int(match.group(4)),
    )


def _header_row(ws: Any) -> list[Any]:
    if ws.max_row is None or ws.max_row < 1 or ws.max_column is None:
        return []
    return [ws.cell(row=1, column=col).value for col in range(1, ws.max_column + 1)]


def _find_status_column(ws: Any) -> int | None:
    for idx, header in enumerate(_header_row(ws), start=1):
        if isinstance(header, str) and header.strip().lower() == "status":
            return idx
    return None


# ---------------------------------------------------------------------------
# Styling
# ---------------------------------------------------------------------------


def _style_worksheet(ws: Any, theme: dict[str, Any], *, skip_alt: bool) -> None:
    if ws.max_row is None or ws.max_row < 1:
        return
    for cell in ws[1]:
        cell.fill = _solid_fill(theme["primary_navy"])
        cell.font = Font(
            bold=True,
            color="FFFFFF",
            name=theme["font"],
            size=int(theme["header_size"]),
        )
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    if 1 in ws.row_dimensions:
        ws.row_dimensions[1].height = 22.0
    for row_index in range(2, ws.max_row + 1):
        for cell in ws[row_index]:
            cell.font = Font(name=theme["font"], size=int(theme["body_size"]))
            if not skip_alt and row_index % 2 == 0:
                cell.fill = _solid_fill(theme["soft_alt_row"])
    ws.freeze_panes = "A2"


def _apply_number_formats(ws: Any) -> None:
    headers = _header_row(ws)
    if not headers:
        return
    max_row = ws.max_row if ws.max_row is not None else 0
    for col_idx, header in enumerate(headers, start=1):
        if header is None:
            continue
        normalized = str(header).strip().lower()
        if normalized == "id":
            for row in range(2, max_row + 1):
                cell = ws.cell(row=row, column=col_idx)
                value = cell.value
                if isinstance(value, float) and not pd.isna(value) and float(value).is_integer():
                    cell.value = int(value)
                cell.number_format = "0"
        elif normalized in _CURRENCY_HEADERS:
            for row in range(2, max_row + 1):
                ws.cell(row=row, column=col_idx).number_format = "#,##0.00"
        elif normalized in _DATE_HEADERS:
            for row in range(2, max_row + 1):
                ws.cell(row=row, column=col_idx).number_format = "yyyy-mm-dd"


def _autofit_column_widths(
    ws: Any, theme: dict[str, Any], *, is_table: bool = False
) -> None:
    if ws.max_column is None or ws.max_column < 1:
        return
    min_width = int(theme.get("min_column_width", 12))
    max_width = int(theme.get("max_column_width", 45))
    arrow_padding = 4 if is_table else 0
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row in range(1, (ws.max_row or 0) + 1):
            value = ws.cell(row=row, column=col_idx).value
            if value is None:
                continue
            text = str(value)
            if len(text) > max_len:
                max_len = len(text)
        width = max(min_width, min(max_width, max_len + 2 + arrow_padding))
        ws.column_dimensions[get_column_letter(col_idx)].width = width
        if ws.title != "TOC" and max_len + 2 > max_width:
            for row in range(2, (ws.max_row or 0) + 1):
                cell = ws.cell(row=row, column=col_idx)
                if isinstance(cell.value, str) and not cell.value.startswith("="):
                    cell.alignment = Alignment(vertical="top", wrap_text=True)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------


def _sanitize_table_name(name: str) -> str:
    text = _TABLE_NAME_RE.sub("_", str(name))
    if not text or not (text[0].isalpha() or text[0] == "_"):
        text = f"_{text}"
    return text


def _add_table(ws: Any, table_name: str, used_names: set[str]) -> str | None:
    if ws.max_row is None or ws.max_row < 2:
        return None
    headers = _header_row(ws)
    if not headers or any(not isinstance(header, str) for header in headers):
        return None
    name = _sanitize_table_name(table_name)
    base = name
    counter = 1
    while name in used_names:
        counter += 1
        name = f"{base}_{counter}"
    used_names.add(name)
    first_col = 1
    last_col = ws.max_column if ws.max_column is not None else 1
    ref = f"{get_column_letter(first_col)}1:{get_column_letter(last_col)}{ws.max_row}"
    table = Table(
        displayName=name,
        ref=ref,
        tableStyleInfo=TableStyleInfo(name="TableStyleMedium2", showRowStripes=True),
    )
    ws.add_table(table)
    return name


# ---------------------------------------------------------------------------
# Conditional formatting / data validation
# ---------------------------------------------------------------------------


def _fill_row(ws: Any, row_index: int, color: str) -> None:
    max_col = ws.max_column if ws.max_column is not None else 0
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_index, column=col)
        if cell.value is not None:
            cell.fill = _solid_fill(color)


def _apply_status_conditional_formatting(ws: Any, theme: dict[str, Any]) -> None:
    status_idx = _find_status_column(ws)
    if status_idx is None or ws.max_row is None or ws.max_row < 2:
        return
    col_letter = get_column_letter(status_idx)
    last_row = ws.max_row
    for value, color in (("Overdue", theme["error_red"]), ("Pending", theme["warn_amber"])):
        rule = CellIsRule(
            operator="equal",
            formula=[f'"{value}"'],
            fill=_solid_fill(color),
        )
        ws.conditional_formatting.add(f"{col_letter}2:{col_letter}{last_row}", rule)


def _apply_sheet_conditional_formatting(ws: Any, theme: dict[str, Any]) -> None:
    title = ws.title
    max_row = ws.max_row if ws.max_row is not None else 0

    if title == "Value_Mismatches":
        for row in range(2, max_row + 1):
            _fill_row(ws, row, theme["error_red"])
        return

    if title in ("Side_By_Side",):
        match_idx = None
        for idx, header in enumerate(_header_row(ws), start=1):
            if isinstance(header, str) and header.strip().lower() == "match_status":
                match_idx = idx
                break
        if match_idx is not None:
            for row in range(2, max_row + 1):
                value = ws.cell(row=row, column=match_idx).value
                if value == "Value_Mismatch":
                    _fill_row(ws, row, theme["error_red"])
        return

    if title in ("Only_In_A", "Only_In_B"):
        for row in range(2, max_row + 1):
            _fill_row(ws, row, theme["warn_amber"])
        return

    if title == "Review_Queue":
        issue_idx = None
        for idx, header in enumerate(_header_row(ws), start=1):
            if isinstance(header, str) and header.strip().lower() == "issue_type":
                issue_idx = idx
                break
        if issue_idx is None and _header_row(ws):
            issue_idx = 1
        if issue_idx is not None and max_row >= 2 and (ws.max_column or 0) >= 1:
            issue_col = get_column_letter(issue_idx)
            row_range = f"A2:{get_column_letter(ws.max_column)}{max_row}"
            ws.conditional_formatting.add(
                row_range,
                FormulaRule(
                    formula=[f'${issue_col}2="fuzzy_duplicate"'],
                    fill=_solid_fill(theme["warn_amber"]),
                ),
            )
            ws.conditional_formatting.add(
                row_range,
                FormulaRule(
                    formula=[f'LEFT(${issue_col}2,8)="invalid_"'],
                    fill=_solid_fill(theme["error_red"]),
                ),
            )
        for row in range(2, max_row + 1):
            value = ws.cell(row=row, column=issue_idx).value if issue_idx else None
            if value == "fuzzy_duplicate":
                _fill_row(ws, row, theme["warn_amber"])
            elif isinstance(value, str) and value.startswith("invalid_"):
                _fill_row(ws, row, theme["error_red"])


def _apply_status_conditional_formatting_all(ws: Any, theme: dict[str, Any]) -> None:
    _apply_status_conditional_formatting(ws, theme)
    _apply_sheet_conditional_formatting(ws, theme)


def _apply_status_dropdown(ws: Any, values: list[str]) -> None:
    status_idx = _find_status_column(ws)
    if status_idx is None or ws.max_row is None or ws.max_row < 2:
        return
    col_letter = get_column_letter(status_idx)
    last_row = ws.max_row
    dv = DataValidation(type="list", formula1='"' + ",".join(values) + '"')
    dv.allow_blank = True
    dv.showDropDown = False
    dv.sqref = f"{col_letter}2:{col_letter}{last_row}"
    ws.add_data_validation(dv)


# ---------------------------------------------------------------------------
# TOC
# ---------------------------------------------------------------------------


def _ref_max_col(ref: str) -> int:
    parsed = _parse_ref(ref)
    if parsed is None:
        return 0
    return parsed[2]


def _ref_max_row(ref: str) -> int:
    parsed = _parse_ref(ref)
    if parsed is None:
        return 0
    return parsed[3]


def _create_toc(wb: Any) -> None:
    if "TOC" in wb.sheetnames:
        wb.remove(wb["TOC"])
    originals = list(wb.worksheets)
    for ws in originals:
        wb.remove(ws)
    toc = wb.create_sheet("TOC")
    for ws in originals:
        wb._add_sheet(ws)
    toc.cell(row=1, column=1, value="Sheet")
    toc.cell(row=1, column=2, value="Rows")
    toc.cell(row=1, column=3, value="Columns")
    toc.cell(row=1, column=4, value="Jump Link")
    for row_index, ws in enumerate(originals, start=2):
        escaped = str(ws.title).replace("'", "''")
        formula = f'=HYPERLINK("#\'{escaped}\'!A1", "Open Sheet")'
        toc.cell(row=row_index, column=1, value=ws.title)
        toc.cell(
            row=row_index,
            column=2,
            value=int(ws.max_row) if (ws.max_row or 0) else 0,
        )
        toc.cell(
            row=row_index,
            column=3,
            value=int(ws.max_column) if (ws.max_column or 0) else 0,
        )
        toc.cell(row=row_index, column=4, value=formula)


def _add_back_link(ws: Any) -> None:
    max_col = 0
    for table in ws.tables.values():
        if table.ref:
            max_col = max(max_col, _ref_max_col(table.ref))
    if not ws.tables:
        if ws.max_column is None or ws.max_column < 1:
            return
        max_col = ws.max_column
    col = max_col + 1
    if col > 1:
        label = "<- Back to TOC"
        ws.cell(row=1, column=col, value=label)
        ws.column_dimensions[get_column_letter(col)].width = len(label) + 2


# ---------------------------------------------------------------------------
# Chart image embedding
# ---------------------------------------------------------------------------


def _embed_chart_images(wb: Any, paths: list[Path]) -> None:
    if "Summary_KPI" not in wb.sheetnames:
        return
    ws = wb["Summary_KPI"]
    if len(ws.tables) > 0:
        table = next(iter(ws.tables.values()))
        anchor_row = _ref_max_row(table.ref) + 2
    else:
        anchor_row = (ws.max_row or 1) + 1
    for offset, path in enumerate(paths):
        image = Image(str(path))
        anchor = f"A{anchor_row + offset * 36}"
        ws.add_image(image, anchor=anchor)


# ---------------------------------------------------------------------------
# Formula promotion
# ---------------------------------------------------------------------------


def _promote_formula_strings(ws: Any) -> None:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                if cell.data_type != "f":
                    cell.data_type = "f"


# ---------------------------------------------------------------------------
# format_workbook
# ---------------------------------------------------------------------------


def _guard_protected_path(target: Path) -> None:
    resolved = target.resolve()
    for protected in _PROTECTED_DIRS:
        resolved_protected = protected.resolve()
        if resolved == resolved_protected or resolved.is_relative_to(resolved_protected):
            raise ValueError(
                f"Refusing to modify protected raw-input directory "
                f"{resolved_protected}: {target}"
            )


def format_workbook(
    workbook_path: str | Path,
    *,
    theme_path: str | Path | None = "configs/report_theme.yaml",
    build_toc: bool = False,
    table_sheets: list[str] | None = None,
    status_dropdown_sheets: list[str] | None = None,
    status_values: list[str] | None = None,
    chart_png_paths: list[Path] | None = None,
) -> Path:
    """Format an .xlsx workbook in place (atomically)."""
    target = Path(workbook_path)
    _guard_protected_path(target)
    theme = load_theme(theme_path)

    table_sheets = list(table_sheets) if table_sheets else []
    status_dropdown_sheets = list(status_dropdown_sheets) if status_dropdown_sheets else []
    if status_values is None:
        status_values = ["Pending", "Overdue", "Paid", "Closed"]
    status_values = list(status_values)
    chart_png_paths = list(chart_png_paths) if chart_png_paths else []

    wb = load_workbook(target, data_only=False)

    used_table_names: set[str] = set()
    for ws in wb.worksheets:
        for name in ws.tables.keys():
            used_table_names.add(str(name))

    if build_toc:
        _create_toc(wb)

    table_sheet_set = set(table_sheets)
    for ws in wb.worksheets:
        _style_worksheet(ws, theme, skip_alt=(ws.title in table_sheet_set))
        _apply_number_formats(ws)
        _autofit_column_widths(ws, theme, is_table=ws.title in table_sheet_set)
        if ws.title in table_sheet_set:
            _add_table(ws, ws.title, used_table_names)
        _apply_status_conditional_formatting_all(ws, theme)
        if ws.title in status_dropdown_sheets:
            _apply_status_dropdown(ws, status_values)

    for ws in wb.worksheets:
        if ws.title != "TOC":
            _add_back_link(ws)

    if chart_png_paths:
        _embed_chart_images(wb, chart_png_paths)

    for ws in wb.worksheets:
        if ws.title != "TOC":
            sanitize_hyperlinks(ws)
            _promote_formula_strings(ws)

    tmp_path = target.with_name(f"{target.name}.tmp")
    try:
        wb.save(tmp_path)
        os.replace(tmp_path, target)
    except Exception:
        if tmp_path.exists():
            tmp_path.unlink()
        raise
    return target
