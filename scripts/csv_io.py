"""Read an uploaded employee sheet (CSV or Excel) into rows of clean text.

Headers are matched ignoring case, surrounding spaces, and '_' versus ' ', so
'Emp_Code' and 'Emp Code' are the same column.
"""
from __future__ import annotations

import csv
import io
import zipfile
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

REQUIRED_COLUMNS = [
    "Emp Code", "Name", "Letter_on_Date", "Effective_From_Date", "Rating_Grade", "Designation",
    "Gross_Salary", "CTC_Yearly", "CTC_Monthly",
    "Basic_Salary_Yearly", "Basic_Salary_Monthly",
    "HRA_Yearly", "HRA_Monthly",
    "Other_Allowance_Yearly", "Other_Allowance_Monthly",
    "EPF_Yearly", "EPF_Monthly",
]
OPTIONAL_COLUMNS = ["Bonus"]
# All that a letter without salary figures (has_salary: false) needs.
LETTER_ONLY_COLUMNS = ["Emp Code", "Name", "Letter_on_Date", "Effective_From_Date", "Designation"]


def _key(header) -> str:
    return " ".join(("" if header is None else str(header)).replace("_", " ").split()).casefold()


_CANONICAL = {_key(c): c for c in REQUIRED_COLUMNS + OPTIONAL_COLUMNS}

EXCEL_DATE_FORMAT = "%d %B %Y"


def _canonical_header(header) -> str:
    return _CANONICAL.get(_key(header), "" if header is None else str(header).strip())


def _to_rows(table: list[list]) -> tuple[list[dict], list[str]]:
    if not table:
        raise ValueError("The file is empty.")
    columns = [_canonical_header(h) for h in table[0]]
    rows = []
    for values in table[1:]:
        row = {col: "" if v is None else str(v).strip() for col, v in zip(columns, values) if col}
        if any(row.values()):
            rows.append(row)
    return rows, columns


def _read_csv(data: bytes) -> list[list]:
    # Excel's "CSV UTF-8" and plain "CSV" exports differ; plain carries raw 0xA0 bytes.
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError("Could not read the CSV's text encoding. Save it again as CSV from Excel.")
    return list(csv.reader(io.StringIO(text, newline="")))


def _excel_cell(value):
    if isinstance(value, (datetime, date)):
        return value.strftime(EXCEL_DATE_FORMAT)
    if isinstance(value, float):
        # Formula cells hold unrounded salaries behind a whole-rupee display; match what HR sees.
        return str(Decimal(repr(value)).quantize(Decimal(1), rounding=ROUND_HALF_UP))
    return value


def _read_excel(data: bytes) -> tuple[list[list], str]:
    try:
        # data_only: read the saved result of a formula, not its text.
        workbook = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as e:
        raise ValueError(f"Could not open the Excel file: {e}") from e
    for sheet in workbook.worksheets:
        table = [list(r) for r in sheet.iter_rows(values_only=True)]
        headers = {_key(h) for h in (table[0] if table else [])}
        if {"emp code", "name"} <= headers:
            return [table[0]] + [[_excel_cell(v) for v in r] for r in table[1:]], sheet.title
    names = ", ".join(repr(s.title) for s in workbook.worksheets)
    raise ValueError(f"No sheet in this workbook has the 'Emp Code' and 'Name' columns. Sheets found: {names}.")


def read_employee_file(source: str | Path | bytes, filename: str | None = None) -> tuple[list[dict], list[str], str | None]:
    """Return (rows, column names, Excel sheet name or None)."""
    if isinstance(source, (str, Path)):
        filename = filename or str(source)
        source = Path(source).read_bytes()
    if (filename or "").lower().endswith(".xlsx"):
        table, sheet = _read_excel(source)
    else:
        table, sheet = _read_csv(source), None
    rows, columns = _to_rows(table)
    return rows, columns, sheet


def missing_columns(columns: list[str], has_salary: bool = True) -> list[str]:
    return [c for c in (REQUIRED_COLUMNS if has_salary else LETTER_ONLY_COLUMNS) if c not in columns]
