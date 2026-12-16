"""Command-line version of the app: validate, generate, report."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from csv_io import missing_columns, read_employee_file  # noqa: E402
from generate_letters import DEFAULT_OUTPUT_ROOT, generate_run  # noqa: E402
from validate import load_field_mapping, validate_rows  # noqa: E402


def main() -> None:
    mapping = load_field_mapping()
    run_cfg = mapping["run_level_config"]
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--csv", required=True, help="CSV or .xlsx file")
    parser.add_argument("--template", required=True, choices=list(mapping["templates"]))
    parser.add_argument("--location", default=run_cfg["location"]["default"])
    parser.add_argument("--financial-year", default=run_cfg["financial_year"]["default"])
    parser.add_argument("--output-root", default=str(DEFAULT_OUTPUT_ROOT))
    args = parser.parse_args()

    has_salary = mapping["templates"][args.template].get("has_salary", True)
    rows, columns, _ = read_employee_file(args.csv)
    missing = missing_columns(columns, has_salary)
    if missing:
        raise SystemExit(f"Missing required columns: {missing}")

    valid, rejected = validate_rows(rows, mapping, has_salary)
    run_dir, generated, rejected = generate_run(
        valid, rejected, args.template, args.location, args.financial_year, mapping, Path(args.output_root)
    )
    for name in generated:
        print(f"GENERATED {name}")
    for r in valid:
        for warning in r.warnings:
            print(f"WARNING {r.emp_code} ({r.name}): {warning}")
    for r in rejected:
        print(f"REJECTED {r.emp_code} ({r.name}): {r.reason}")
    print(f"\n{len(generated)} letter(s), {len(rejected)} rejected. Saved to {run_dir}")


if __name__ == "__main__":
    main()
