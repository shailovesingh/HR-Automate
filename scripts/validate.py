"""Validate employee rows before any docx is touched.

Produces valid rows (carrying every derived value generation needs) and
rejected rows (each with a specific reason). One bad row never blocks another.
Bonus amounts are typed in by HR after the letter is made, so the Bonus column
is never used in a letter; a non-zero value only produces a warning.
"""
from __future__ import annotations

import argparse
import csv
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import yaml

sys.path.insert(0, str(Path(__file__).parent))
from csv_io import missing_columns, read_employee_file  # noqa: E402
import formatting  # noqa: E402

REPO_ROOT = Path(__file__).parent.parent
FIELD_MAPPING_PATH = REPO_ROOT / "config" / "field_mapping.yaml"

REQUIRED_TEXT_COLUMNS = ["Emp Code", "Name", "Designation"]
MONEY_COLUMNS = [
    "Basic_Salary_Yearly", "Basic_Salary_Monthly",
    "HRA_Yearly", "HRA_Monthly",
    "Other_Allowance_Yearly", "Other_Allowance_Monthly",
    "EPF_Yearly", "EPF_Monthly",
    "Gross_Salary", "CTC_Yearly", "CTC_Monthly",
]
ROUNDING_TOLERANCE = 1


@dataclass
class RowResult:
    emp_code: str
    name: str
    ok: bool
    reason: Optional[str] = None
    warnings: list = field(default_factory=list)
    row: dict = field(default_factory=dict)
    derived: dict = field(default_factory=dict)


def load_field_mapping(path: Path = FIELD_MAPPING_PATH) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def _reconcile(label: str, actual: int, expected: int, warnings: list) -> Optional[str]:
    """Return a rejection reason, or None. A Re 1 rounding gap only warns."""
    gap = abs(actual - expected)
    if gap > ROUNDING_TOLERANCE:
        return f"{label}: expected {expected:,} but the sheet says {actual:,}"
    if gap:
        warnings.append(f"{label}: expected {expected:,} but the sheet says {actual:,} (Re 1 rounding, sheet figure used)")
    return None


def validate_row(row: dict, mapping: dict, has_salary: bool = True) -> RowResult:
    emp_code = (row.get("Emp Code") or "").strip()
    name = (row.get("Name") or "").strip()

    def reject(reason: str) -> RowResult:
        return RowResult(emp_code, name, False, reason, row=row)

    for col in REQUIRED_TEXT_COLUMNS + (["Rating_Grade"] if has_salary else []):
        if not (row.get(col) or "").strip():
            return reject(f"missing required field: {col!r}")

    try:
        derived = {
            "effective_date": formatting.parse_effective_date(row.get("Effective_From_Date")),
            "letter_date": formatting.parse_letter_date(row.get("Letter_on_Date")),
        }
    except ValueError as e:
        return reject(str(e))
    if not has_salary:
        return RowResult(emp_code, name, True, None, [], row, derived)

    money: dict[str, int] = {}
    for col in MONEY_COLUMNS:
        try:
            money[col] = formatting.parse_money(row.get(col))
        except ValueError as e:
            return reject(f"bad value in {col!r}: {e}")

    try:
        derived.update(money=money, rating_text=formatting.clean_rating(row.get("Rating_Grade")))
    except ValueError as e:
        return reject(str(e))

    warnings: list[str] = []
    components = sum(money[c] for c in ("Basic_Salary_Yearly", "HRA_Yearly", "Other_Allowance_Yearly", "EPF_Yearly"))
    for label, actual, expected in (
        ("CTC_Yearly vs Basic + HRA + Other Allowance + EPF", money["CTC_Yearly"], components),
        ("Gross_Salary vs CTC_Yearly", money["Gross_Salary"], money["CTC_Yearly"]),
        ("CTC_Monthly vs CTC_Yearly / 12", money["CTC_Monthly"], int(money["CTC_Yearly"] / 12 + 0.5)),
    ):
        reason = _reconcile(label, actual, expected, warnings)
        if reason:
            return reject(f"CTC reconciliation failed. {reason}")

    bonus = (row.get("Bonus") or "").strip()
    if bonus:
        try:
            if formatting.parse_money(bonus):
                warnings.append(f"Bonus {bonus} in the sheet is ignored: type the bonus into the letter by hand")
        except ValueError as e:
            return reject(f"bad value in 'Bonus': {e}")

    return RowResult(emp_code, name, True, None, warnings, row, derived)


def validate_rows(rows: list[dict], mapping: dict, has_salary: bool = True) -> tuple[list[RowResult], list[RowResult]]:
    results = [validate_row(row, mapping, has_salary) for row in rows]

    code_counts: dict[str, int] = {}
    for r in results:
        if r.emp_code:
            code_counts[r.emp_code] = code_counts.get(r.emp_code, 0) + 1
    for r in results:
        if r.ok and code_counts.get(r.emp_code, 0) > 1:
            r.ok = False
            r.reason = f"duplicate Emp Code {r.emp_code!r} appears {code_counts[r.emp_code]} times in the input"

    return [r for r in results if r.ok], [r for r in results if not r.ok]


def write_validation_report(valid: list[RowResult], rejected: list[RowResult], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    # utf-8-sig so Excel shows non-English names correctly.
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["Emp Code", "Name", "Status", "Reason", "Warning"])
        for r in valid:
            writer.writerow([r.emp_code, r.name, "VALID", "", "; ".join(r.warnings)])
        for r in rejected:
            writer.writerow([r.emp_code, r.name, "REJECTED", r.reason, ""])


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--csv", required=True, help="CSV or .xlsx file")
    parser.add_argument("--report", default=str(REPO_ROOT / "output" / "validation_report.csv"))
    mapping = load_field_mapping()
    parser.add_argument("--template", choices=list(mapping["templates"]), help="letter type (changes what is required)")
    args = parser.parse_args()

    has_salary = mapping["templates"].get(args.template, {}).get("has_salary", True)
    rows, columns, _ = read_employee_file(args.csv)
    missing = missing_columns(columns, has_salary)
    if missing:
        raise SystemExit(f"Missing required columns: {missing}")
    valid, rejected = validate_rows(rows, mapping, has_salary)
    write_validation_report(valid, rejected, Path(args.report))
    print(f"Validated {len(rows)} rows: {len(valid)} valid, {len(rejected)} rejected. Report: {args.report}")


if __name__ == "__main__":
    main()
