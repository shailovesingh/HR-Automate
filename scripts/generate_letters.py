"""Generate one personalized appraisal letter DOCX per validated employee."""
from __future__ import annotations

import re
import sys
from datetime import datetime
from itertools import count
from pathlib import Path
from typing import Callable

sys.path.insert(0, str(Path(__file__).parent))
from docx_runsafe import DocxDocument, get_run_text, qn, runsafe_replace  # noqa: E402
import formatting  # noqa: E402
from validate import REPO_ROOT, RowResult, write_validation_report  # noqa: E402

DEFAULT_OUTPUT_ROOT = REPO_ROOT / "output"

FORMATTERS: dict[str, Callable] = {
    "text": lambda v, ctx: str(v).strip(),
    "date_letter": lambda v, ctx: formatting.format_letter_date(ctx["letter_date"], ctx["letter_date_format"]),
    "date_effective": lambda v, ctx: formatting.format_effective_date(ctx["effective_date"], ctx["effective_date_format"]),
    "rating_text": lambda v, ctx: ctx["rating_text"],
    "ctc": lambda v, ctx: formatting.format_ctc(v, ctx["ctc_format"]),
    "currency_inr": lambda v, ctx: formatting.format_currency_inr(v),
}


def build_substitution_values(
    result: RowResult, mapping: dict, template: dict, location: str, financial_year: str, tokens: set[str]
) -> dict[str, str]:
    money = result.derived.get("money", {})
    ctx = {
        **result.derived,
        "letter_date_format": template["letter_date_format"],
        "effective_date_format": template.get("effective_date_format", "%d %B %Y"),
        "ctc_format": template.get("ctc_format"),
    }
    run_level = {"location": location, "financial_year": financial_year}
    values = {}
    for name, spec in mapping["placeholders"].items():
        if f"{{{{{name}}}}}" not in tokens:
            continue
        if spec["source"] == "csv_column":
            column = spec["column"]
            raw = money[column] if column in money else result.row[column]
        elif spec["source"] == "run_level_config":
            raw = run_level[spec["key"]]
        elif spec["source"] == "fixed_value":
            raw = mapping["fixed_values"][spec["key"]]
        else:
            raise ValueError(f"unknown placeholder source {spec['source']!r} for {name}")
        values[f"{{{{{name}}}}}"] = FORMATTERS[spec.get("format", "text")](raw, ctx)
    return values


def substitute_all(doc: DocxDocument, values: dict[str, str]) -> None:
    tokens = doc.extract_all_placeholders()
    unmapped = tokens - set(values)
    if unmapped:
        raise ValueError(f"template tokens with no mapping: {sorted(unmapped)}")
    paragraphs = list(doc.root.iter(qn("p")))
    for p in paragraphs:
        text = "".join(get_run_text(r) for r in p.findall(qn("r")))
        for token in tokens:
            if token in text:
                runsafe_replace(p, token, values[token])
    leftover = doc.extract_all_placeholders()
    if leftover:
        raise ValueError(f"tokens left unfilled in the letter: {sorted(leftover)}")


def safe_filename(emp_code: str, name: str, prefix: str = "Appraisal") -> str:
    # Name and Emp Code come from an uploaded file, so nothing here may form a path.
    return re.sub(r"[^\w.-]+", "_", f"{prefix}_{emp_code}_{name}") + ".docx"


def _new_run_folder(output_root: Path, name: str) -> Path:
    """Two runs in the same second must not share a folder or crash."""
    for attempt in count(1):
        run_dir = output_root / (name if attempt == 1 else f"{name}_{attempt}")
        try:
            run_dir.mkdir(parents=True)
            return run_dir
        except FileExistsError:
            continue


def generate_run(
    valid: list[RowResult],
    rejected: list[RowResult],
    template_key: str,
    location: str,
    financial_year: str,
    mapping: dict,
    output_root: Path = DEFAULT_OUTPUT_ROOT,
) -> tuple[Path, list[str], list[RowResult]]:
    """Write letters and the report to a new output/<timestamp>_<template>/ folder.

    Returns (folder, generated file names, every rejected row including any that failed here).
    """
    template = mapping["templates"][template_key]
    template_path = REPO_ROOT / template["file"]
    run_dir = _new_run_folder(output_root, f"{datetime.now():%Y-%m-%d_%H%M%S}_{template_key}")

    generated: list[str] = []
    written: list[RowResult] = []
    rejected = list(rejected)
    for result in valid:
        out_path = run_dir / safe_filename(result.emp_code, result.name, template.get("file_prefix", "Appraisal"))
        try:
            if out_path.exists():
                raise ValueError(f"file name {out_path.name} is already used by another employee in this run")
            doc = DocxDocument.load(str(template_path))
            tokens = doc.extract_all_placeholders()
            substitute_all(doc, build_substitution_values(result, mapping, template, location, financial_year, tokens))
            doc.save(str(out_path))
        except ValueError as e:
            result.ok, result.reason = False, str(e)
            rejected.append(result)
            continue
        generated.append(out_path.name)
        written.append(result)

    write_validation_report(written, rejected, run_dir / "validation_report.csv")
    return run_dir, generated, rejected
