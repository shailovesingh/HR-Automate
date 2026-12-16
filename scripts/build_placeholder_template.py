"""Build reference/templates/<key>.docx from HR's letters in FGHJKL/.

Run with no arguments to build all, or name the letter types to build.

Every employee-specific value is replaced with a {{TOKEN}}. If an expected value
isn't found, or any source employee's detail survives, this fails loudly rather
than producing a template that leaks one person's salary into another's letter.
A human must compare each result with its source letter before trusting it.

`replacements(key)` is also what tests/test_templates.py uses to prove that a
template filled with its own source values reproduces the source letter.
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from docx_runsafe import DocxDocument, get_run_text, qn, runsafe_replace_required, set_run_text  # noqa: E402
from validate import REPO_ROOT, load_field_mapping  # noqa: E402

LOCATION = "Noida, India"

# Literal text as it reads in each source letter.
#   top: name (P4, P9), code (P5), date (P2), fy (P13), rating (P13), ctc (P15),
#        effective (P15), designation (P17)
#   cells: table row label -> (Yearly, Monthly or None)
# A letter with a different layout gives its own `paragraphs` list and has no cells.
SOURCES = {
    "non_bonus": {
        "name": "XY", "code": "XYZ", "date": "27-Apr-26", "fy": "2025-2026", "rating": "Meets Expectations",
        "ctc": "615742", "effective": "01 April 2026", "designation": "DevOps Specialist",
        "cells": {
            "Basic Salary": ("INR307,871", "INR25,656"), "HRA": ("INR153,935", "INR12,828"),
            "Other Allowance": ("INR110,735", "INR9,228"), "EPF": ("INR43200", "INR3600"),
            "Gross Salary": ("INR615742", "INR38,539"),
        },
    },
    "performance": {
        "name": "XY", "code": "XYZ", "date": "28-Apr-26", "fy": "2025-2026", "rating": "Exceeds Expectation",
        "ctc": "2100000", "effective": "01 April 2026", "designation": "Lead",
        "bonus_label": "Performance Bonus",
        "cells": {
            "Basic Salary": ("INR1,022,500", "INR85,208"), "HRA": ("INR511,250", "INR42,604"),
            "Other Allowance": ("INR468,050", "INR39,004"), "EPF": ("INR43200", "INR3600"),
            "Performance Bonus": ("INR55000", None), "Gross Salary": ("INR2100000", "INR170417"),
        },
    },
    "company_performance": {
        "name": "AY", "code": "XYZ", "date": "28-Apr-26", "fy": "2025-2026", "rating": "Exceeds Expectation",
        "ctc": "1981827", "effective": "01 April 2026", "designation": "Lead DevOps Specialist",
        "bonus_label": "Company Performance Bonus",
        "cells": {
            "Basic Salary": ("INR940,914", "INR78,409"), "HRA": ("INR470,457", "INR39,205"),
            "Other Allowance": ("INR427,257", "INR35,605"), "EPF": ("INR43200", "INR3600"),
            "Company Performance Bonus": ("INR100000", None), "Gross Salary": ("INR1981827", "INR156819"),
        },
    },
    "fixed": {
        "name": "XY", "code": "XYZ", "date": "18 November 2025", "fy": "2024-2025", "rating": "Meets Expectation",
        "ctc": "2300,000", "effective": "01 October 2025", "designation": "Sr DevOps Specialist",
        "bonus_label": "Fixed Bonus",
        "cells": {
            "Basic Salary": ("INR880,000", "INR73,333"), "HRA": ("INR440,000", "INR36,667"),
            "Other Allowance": ("INR836,800", "INR69,733"), "EPF": ("INR43,200", "INR3,600"),
            "Fixed Bonus": ("INR100,000", None), "Gross Salary": ("INR2,300,000", "INR183,333"),
        },
    },
    "retention": {
        "name": "XY", "code": "XYZ", "date": "18 November 2026", "fy": "2025-2026", "rating": "Exceed Expectations",
        "ctc": "1,350,000", "effective": "01 October 2026", "designation": "Backend Developer",
        "bonus_label": "Service commitment Bonus", "footnote_amount": "3,50,000",
        "cells": {
            "Basic Salary": ("INR500,000", "INR41,667"), "HRA": ("INR250,000", "INR20,833"),
            "Other Allowance": ("INR178,000", "INR14,833"), "EPF": ("INR72,000", "INR6,000"),
            "Service commitment Bonus": ("INR350,000", "INR29,167"), "Gross Salary": ("INR1,350,000", "INR112,500"),
        },
    },
    "progression": {
        "name": "XYZ", "code": "OT- 000",
        "paragraphs": [
            (3, "May 14, 2026", "{{LETTER_DATE}}"),
            (5, "XYZ", "{{EMPLOYEE_NAME}}"),
            (6, "OT- 000", "{{EMP_CODE}}"),
            (7, LOCATION, "{{LOCATION}}"),
            (11, "Regional Sales Manager - West", "{{DESIGNATION}}"),
            (11, "01 Oct \u201826", "{{EFFECTIVE_DATE}}"),
        ],
    },
}

CELL_TOKENS = {
    "Basic Salary": ("{{BASIC_YEARLY}}", "{{BASIC_MONTHLY}}"),
    "HRA": ("{{HRA_YEARLY}}", "{{HRA_MONTHLY}}"),
    "Other Allowance": ("{{OTHER_ALLOWANCE_YEARLY}}", "{{OTHER_ALLOWANCE_MONTHLY}}"),
    "EPF": ("{{EPF_YEARLY}}", "{{EPF_MONTHLY}}"),
    "Gross Salary": ("{{GROSS_YEARLY}}", "{{GROSS_MONTHLY}}"),
}
BONUS_TOKENS = ("{{BONUS_YEARLY}}", "{{BONUS_MONTHLY}}")
FOOTNOTE_TOKEN = "{{SCB_FOOTNOTE_AMOUNT}}"


def replacements(key: str) -> dict:
    """Everything that turns the source letter into a template, as plain data."""
    v = SOURCES[key]
    if "paragraphs" in v:
        return {"paragraphs": v["paragraphs"], "cells": [], "footnote": []}
    paragraphs = [
        (2, v["date"], "{{LETTER_DATE}}"),
        (4, v["name"], "{{EMPLOYEE_NAME}}"),
        (5, v["code"], "{{EMP_CODE}}"),
        (6, LOCATION, "{{LOCATION}}"),
        (9, v["name"], "{{EMPLOYEE_NAME}}"),
        (13, v["fy"], "{{FINANCIAL_YEAR}}"),
        (13, v["rating"], "{{RATING_TEXT}}"),
        (15, v["ctc"], "{{CTC_AMOUNT}}"),
        (15, v["effective"], "{{EFFECTIVE_DATE}}"),
        (17, v["designation"], "{{DESIGNATION}}"),
    ]
    cells = []
    for label, (yearly, monthly) in v["cells"].items():
        tokens = BONUS_TOKENS if label == v.get("bonus_label") else CELL_TOKENS[label]
        cells.append((label, 1, yearly, tokens[0]))
        if monthly is not None:
            cells.append((label, 2, monthly, tokens[1]))
    footnote = [(v["footnote_amount"], FOOTNOTE_TOKEN)] if "footnote_amount" in v else []
    return {"paragraphs": paragraphs, "cells": cells, "footnote": footnote}


def token_values(key: str) -> dict[str, str]:
    """Each token mapped to the literal the source letter had there."""
    r = replacements(key)
    values = {token: old for _, old, token in r["paragraphs"]}
    values.update({token: old for _, _, old, token in r["cells"]})
    values.update({token: old for old, token in r["footnote"]})
    return values


def row_label(tc) -> str:
    text = "".join(get_run_text(r) for p in tc.findall(qn("p")) for r in p.findall(qn("r")))
    return " ".join(text.replace("*", " ").split())


def cell_text(tc) -> str:
    return "".join(get_run_text(r) for p in tc.findall(qn("p")) for r in p.findall(qn("r"))).strip()


def fill_cell(tc, expected: str, token: str, where: str) -> None:
    """Put the token on the cell's LAST text run. In 'INR' + '3714688' the digits run has the
    table's normal formatting, while some letters give the 'INR' run an oversized font."""
    if cell_text(tc) != expected:
        raise ValueError(f"{where}: expected {expected!r}, found {cell_text(tc)!r}")
    runs = [r for r in tc.find(qn("p")).findall(qn("r")) if get_run_text(r).strip()]
    for run in runs[:-1]:
        set_run_text(run, "")
    set_run_text(runs[-1], token)


def build(key: str, source: Path, output: Path) -> None:
    doc = DocxDocument.load(str(source))
    plan = replacements(key)
    paragraphs = doc.body_paragraphs()
    for index, old, token in plan["paragraphs"]:
        runsafe_replace_required(paragraphs[index], old, token, f"{key} P{index}")

    for old, token in plan["footnote"]:
        footnote = next(p for p in paragraphs if "Service Commitment Bonus amount of" in
                        "".join(get_run_text(r) for r in p.findall(qn("r"))))
        runsafe_replace_required(footnote, old, token, f"{key} footnote")

    rows = {}
    for tr in (doc.tables()[0].findall(qn("tr")) if plan["cells"] else []):
        cells = tr.findall(qn("tc"))
        rows[row_label(cells[0])] = cells
    for label, col, old, token in plan["cells"]:
        if label not in rows:
            raise ValueError(f"{key}: no table row labelled {label!r}, found {sorted(rows)}")
        fill_cell(rows[label][col], old, token, f"{key} {label} col {col}")

    output.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output))
    self_check(key, output)


def _present(value: str, text: str) -> bool:
    return re.search(rf"(?<![A-Za-z0-9]){re.escape(value)}(?![A-Za-z0-9])", text) is not None


def self_check(key: str, output: Path) -> None:
    values = token_values(key)
    doc = DocxDocument.load(str(output))
    found = doc.extract_all_placeholders()
    if found != set(values):
        raise SystemExit(f"{key}: token mismatch. Missing {sorted(set(values) - found)}, unexpected {sorted(found - set(values))}")

    visible = "\n".join("".join(get_run_text(r) for r in p.findall(qn("r"))) for p in doc.root.iter(qn("p")))
    for token, literal in values.items():
        if token != "{{LOCATION}}" and _present(literal, visible):
            raise SystemExit(f"{key}: source value {literal!r} survived in the letter text")
    with zipfile.ZipFile(output) as z:
        for part in z.namelist():
            if part.endswith((".xml", ".rels")):
                raw = z.read(part).decode("utf-8", errors="ignore")
                for leak in (SOURCES[key]["name"], SOURCES[key]["code"]):
                    if _present(leak, raw):
                        raise SystemExit(f"{key}: {leak!r} survived in {part}")


def main() -> None:
    templates = load_field_mapping()["templates"]
    for key in sys.argv[1:] or templates:
        spec = templates[key]
        output = REPO_ROOT / spec["file"]
        build(key, REPO_ROOT / spec["source"], output)
        print(f"Built and self-checked {output}")


if __name__ == "__main__":
    main()
