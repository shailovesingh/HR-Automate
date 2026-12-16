# AGENTS.md — Appraisal Letter Automation

## Mission

Automate OpsTree HR's annual appraisal-letter generation. Input: an Excel/CSV
of employee appraisal + salary data, and the company's existing DOCX
appraisal-letter template. Output: one personalized DOCX per valid employee,
visually and structurally identical to the existing company letter.

This is a **deterministic data-pipeline problem**, not an AI problem. Do not
introduce an LLM anywhere in the letter-generation path (no wording
generation, no "smart" field guessing, no summarization inside the pipeline).
Every value that lands in a letter must be traceable to an explicit rule in
`config/field_mapping.yaml`. If you ever catch yourself about to hardcode a
guess about what a field means, stop and ask the user instead.

## Source-of-truth files

- `FGHJKL/` — HR's five latest letters and the **only** acceptable
  visual/structural references: Non Bonus, Performance Bonus (paid quarterly),
  Company Performance Bonus (paid at Year End), Fixed Bonus, Retention. They may
  hold real salaries and are git-ignored. `config/field_mapping.yaml` lists which
  file is which. (`Appraisal letter/` is HR's older set, no longer used.)
  `FGHJKL/Progression Letter.docx` is a sixth type: a promotion letter, not an appraisal.
- `reference/templates/<key>.docx` — placeholder templates built from those
  letters by `scripts/build_placeholder_template.py`.
- `Appraisal Automate (1).xlsx` — HR's blank sheet (one dummy row, sheet
  `Appraisal Base sheet`). `reference/Automate-_Shailov_Sheet1_.csv` is older
  example data in the old layout. Treat real files as a superset with the same
  columns; do not assume a fixed number of rows or these employees.

Never redesign the letter. Never change fixed company wording. Never convert
output to PDF — DOCX only, openable directly in Microsoft Word.

## Known landmines

1. **Run-splitting**: Word frequently splits one visible word across multiple
   `<w:r>` XML runs. Naive `paragraph.text.replace()` silently fails to find
   text. Substitution must merge/rebuild runs safely and preserve each run's
   `rPr` (font, size, bold, color) exactly (`runsafe_replace`).
2. **The employee name appears twice** (top block + "Dear <name>,"). Both
   must update together.
3. **`mc:Ignorable` names prefixes in an attribute value.** ElementTree drops
   namespace declarations it thinks are unused, leaving a file LibreOffice opens
   but Word may refuse. `DocxDocument.save` restores the source's root tag, and
   `tests/test_templates.py` guards it. A LibreOffice render is not proof a
   letter opens in Word. One source (Fixed Bonus) reuses the prefix `wp14` for two
   namespaces, which `_register_namespaces_from_bytes` tolerates.
4. **Column meanings**:
   - `Gross_Salary` fills the CTC sentence and Gross Yearly; `CTC_Monthly` fills
     Gross Monthly. Both come straight from the sheet.
   - `Gross Salary_Yearly` / `Gross_Salary_Monthly` are hard-coded leftovers. Never
     read them.
   - `Bonus` is **never used**: HR types bonus amounts into the letter by hand
     after generating it. Bonus letters carry `[ENTER AMOUNT]` markers. A non-zero
     `Bonus` in the sheet only produces a warning.
   - `Rating_Grade` is natural language: printed exactly as typed in the sheet, never normalized.
   - Dates contain stray non-breaking spaces. Clean first.
5. **CTC reconciliation**: `Basic + HRA + Other Allowance + EPF == CTC_Yearly`,
   `Gross_Salary == CTC_Yearly`, `CTC_Monthly == CTC_Yearly / 12`. A Re 1 gap is
   rounding from the sheet's formulas: use the sheet's figure and warn. Anything
   larger rejects the row. Never rebalance.
6. **Each letter prints dates and CTC in its own style** (`letter_date_format`,
   `effective_date_format`, `ctc_format` per template in the config). Don't unify them.
7. **Progression Letter** (`has_salary: false`): only `Emp_Code`, `Name`, `Letter_on_Date`,
   `Effective_From_Date`, `Designation` are read. `Designation` is the NEW role. Salary
   columns are ignored, so points 4 and 5 apply to the appraisal letters only.

## Architecture

HR runs `streamlit run app.py` from this folder on their own computer. The app
listens on localhost only (`.streamlit/config.toml`) because it handles salaries.
`README.md` is the user-facing guide.

- `app.py` — choose letter type, upload CSV/Excel, review, generate, ZIP download.
- `scripts/csv_io.py` — reads uploads into clean rows (picks the sheet by its headers).
- `scripts/validate.py` — valid and rejected lists with specific reasons. One bad
  row never blocks another.
- `scripts/generate_letters.py` — fills a fresh template per employee and writes
  to `output/<timestamp>_<template>/` with `validation_report.csv`.
- `scripts/run_all.py` — the same flow from the command line.
- `scripts/build_placeholder_template.py` — rebuilds the templates. A human must
  compare the results with the source letters before trusting them.
- `scripts/inspect_template.py` — writes `analysis/template_structure.md`.

Setup: `uv venv .venv && uv pip install --python .venv/bin/python -r requirements.txt`.
Tests: `.venv/bin/python -m unittest discover -s tests`.

## Non-negotiables

- DOCX output only, directly openable in Word. No PDF anywhere in the
  pipeline.
- Preserve fonts, sizes, paragraph styles, table borders/alignment, margins,
  header, footer, signature block, confidentiality section, and overall
  page structure exactly as in the source template.
- Do not rewrite or rephrase fixed company wording (including apparent typos,
  such as Fixed Bonus's footnote ending "...at the end of the year based.").
  Report them to HR instead.
- Do not invent or silently "correct" salary values.
- No LLM calls in the validation or generation path.
- Every field's source must be explicit in `field_mapping.yaml` — no
  mapping decisions buried only in Python logic.
- A record with bad data must be skipped with a clear reason, never
  guessed into a letter.

## Decisions (resolved with the user; do not reopen without asking)

- One letter type per upload. The sheet has no letter-type column.
- No bonus calculation anywhere: HR fills bonus amounts by hand and edits nothing else
  (CTC, Gross Salary etc. come from the sheet). Bonus cells show `[ENTER AMOUNT]`.
- The Progression Letter uses the same column names as the appraisal sheet.
- The old Bi-annually letter is gone; Retention (with the Service Commitment
  Bonus footnote) is one of the five.
- Location and financial year are entered per run, not fixed.
- Ratings are printed as typed in the sheet. Fixed/Retention date and CTC styles are intended.
- Table money is always `INR1,234,567`.

## Working style

- Inspect before implementing. Read the actual template XML and the actual
  sheet columns yourself; do not assume from this document alone.
- Ask before guessing on anything ambiguous.
- Small, verifiable steps: get placeholder-ization right and
  human-verified before writing the generation loop.
- Write tests for the run-safe text substitution helper specifically —
  it's the single most likely place for silent formatting corruption.
