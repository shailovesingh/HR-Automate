# Appraisal Letters

A small app for HR. Pick a letter type (an appraisal letter or a progression letter), upload the
employee sheet (Excel or CSV), and get one personalized Word letter per employee, ready to open in
Microsoft Word.

Everything runs on your own computer. Nothing is sent anywhere, and no AI is involved:
every value in a letter comes from the sheet or from a rule written down in
`config/field_mapping.yaml`.

## For HR

### Start the app

Open a terminal in this folder and run:

```
.venv/bin/streamlit run app.py
```

(On Windows: `.venv\Scripts\streamlit run app.py`.) Your browser opens the app. It can only
be opened from this computer. To stop it, press `Ctrl+C` in the terminal.

First time on a new computer? See [Setting up](#setting-up).

### Make letters

1. **Choose the letter type.** One type per upload: everyone in the file gets the same letter.
   - **Non Bonus**
   - **Performance Bonus** (bonus paid quarterly)
   - **Company Performance Bonus** (bonus paid at year end)
   - **Fixed Bonus**
   - **Retention** (includes the Service Commitment Bonus note)
   - **Progression Letter** (promotion; see [below](#progression-letter))
2. **Check the location and financial year** (they start as `Noida, India` and `2025-2026`).
3. **Upload the sheet** (`.xlsx` or `.csv`).
4. **Read the check screen.** It shows who is ready, who is ready with a warning, and who is
   rejected and why. Rejected employees get no letter until their row is fixed in the sheet.
5. **Click Generate.** The app shows the exact folder where the letters were saved, and a
   **Download all as ZIP** button.

Letters are saved in `output/<date-time>_<letter type>/`, next to a `validation_report.csv`
that lists every employee and any warning or rejection reason.

### Progression Letter

This announces a promotion and has no salary figures. It needs only these columns:

| Column | Notes |
|---|---|
| `Emp_Code`, `Name` | Required text |
| `Designation` | The **new** role, for example `Regional Sales Manager - West` |
| `Letter_on_Date` | Printed like `May 14, 2026` |
| `Effective_From_Date` | Printed like `01 Oct ‘26` |

You can upload the full appraisal sheet too: the other columns are ignored. There is no financial
year and nothing to fill in by hand. **Check that `Designation` holds the new role**, not the old
one; the app can't tell them apart. Files are named `Progression_<code>_<name>.docx`.

### Bonus letters need one manual step

The sheet's `Bonus` column is not used. After generating a bonus letter, open each letter in
Word and type the bonus amount over every **`[ENTER AMOUNT]`** marker (one in the table for most
bonus letters; Retention has three: the table's Yearly and Monthly cells and the footnote).
Nothing else needs editing: CTC, Gross Salary and the rest come from the sheet.

Search the letter for `[ENTER AMOUNT]` before sending: if you find it, the letter is not finished.
Non Bonus letters need nothing.

### What the sheet must contain

This section is for the five appraisal letters. The data goes on the sheet named `Appraisal Base sheet` (if a workbook has several sheets, the
app uses the first one that has the `Emp_Code` and `Name` columns, and tells you which).
Column names are matched ignoring capitals and `_` versus a space.

| Column | Notes |
|---|---|
| `Emp_Code`, `Name`, `Designation` | Required text |
| `Letter_on_Date` | `12 March 2026` or `27-Apr-26` |
| `Effective_From_Date` | `01 April 2026` |
| `Rating_Grade` | Free text, printed in the letter exactly as written (for example `Meets Expectation`) |
| `Gross_Salary`, `CTC_Yearly`, `CTC_Monthly` | Whole rupees (decimals are rounded the way Excel shows them) |
| `Basic_Salary_Yearly` / `_Monthly`, `HRA_Yearly` / `_Monthly`, `Other_Allowance_Yearly` / `_Monthly`, `EPF_Yearly` / `_Monthly` | The salary table |
| `Bonus` | Optional and ignored; a non-zero value only shows a warning |

Other columns (including `Gross Salary_Yearly` and `Gross_Salary_Monthly`) are never read.

### Why a row is rejected or warned

Rejected (no letter):
- a required value is missing or not a number, or a date is not a real date
- the rating is empty
- the same `Emp_Code` appears twice
- the numbers don't add up by more than Re 1: `Basic + HRA + Other Allowance + EPF` must equal
  `CTC_Yearly`, `Gross_Salary` must equal `CTC_Yearly`, and `CTC_Monthly` must equal `CTC_Yearly / 12`

Warning (letter is made, please look): a gap of exactly Re 1, which is normal rounding in the
sheet's formulas. The letter uses the sheet's figure.

## Setting up

You need [uv](https://docs.astral.sh/uv/) (it installs everything else):

```
uv venv .venv
uv pip install --python .venv/bin/python -r requirements.txt
```

(On Windows use `.venv\Scripts\python` instead of `.venv/bin/python`.)

## For developers

### Folder map

| Path | What it is |
|---|---|
| `app.py` | The Streamlit app |
| `FGHJKL/` | HR's six source letters (git-ignored: may hold real salaries) |
| `reference/templates/` | The six letters with `{{TOKENS}}` instead of one person's values |
| `config/field_mapping.yaml` | Every token's source and format, letter types |
| `scripts/` | `csv_io.py` reads the upload, `validate.py` checks rows, `generate_letters.py` fills templates, `docx_runsafe.py` edits Word files safely, `build_placeholder_template.py` rebuilds the templates, `run_all.py` is the command-line version |
| `analysis/template_structure.md` | Where every value sits in each letter (generated) |
| `tests/` | Unit tests |
| `output/` | Generated letters (git-ignored) |

### When HR sends new letters

1. Put them in `FGHJKL/` and update `source`, `has_bonus`, `has_salary`, `letter_date_format`,
   `effective_date_format`, `ctc_format` in `config/field_mapping.yaml`.
2. Update `SOURCES` in `scripts/build_placeholder_template.py` with the exact text each letter
   contains (name, code, date, amounts, ...).
3. Run `.venv/bin/python scripts/build_placeholder_template.py` (or add letter keys to rebuild
   only those). It fails loudly if a value isn't
   found or one person's detail is left behind.
4. Run `.venv/bin/python scripts/inspect_template.py`, then the tests.
5. Open each rebuilt letter in Word and compare it with HR's original.

### Tests

```
.venv/bin/python -m unittest discover -s tests
```

The template test fills each template with its own source values and requires the result to match
HR's letter text exactly, so a broken template can't pass.

### Things to know

- **Word is stricter than LibreOffice.** `mc:Ignorable` in `word/document.xml` names prefixes that must
  stay declared; `DocxDocument.save` restores the original root tag and a test guards it.
  Always open one letter per type in real Word after changing anything in `docx_runsafe.py`.
- Word splits words across runs. Never use `paragraph.text.replace`; use `runsafe_replace`.
- Letters keep HR's formatting quirks (for example an oversized "INR" in some Gross Salary cells).
  Template cells take the formatting of their last text run.
- The CSV may not be UTF-8 (Excel's plain CSV carries raw `0xA0` bytes); `csv_io.py` tries UTF-8, then cp1252.
- Uploaded names and codes become file names, so they are sanitized in `safe_filename`.
- The app listens on localhost only (`.streamlit/config.toml`) because it handles salaries. Don't
  expose it on a network without adding a login.
- Salary sheets, HR's letters and generated output are git-ignored; keep it that way.
- No LLM anywhere in validation or generation. See `CLAUDE.md` for the project rules.
