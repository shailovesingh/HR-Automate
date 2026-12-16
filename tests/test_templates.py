"""Templates must reproduce HR's letters, and generated letters must be Word-safe and correct."""
import io
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
from build_placeholder_template import token_values  # noqa: E402
from csv_io import missing_columns, read_employee_file  # noqa: E402
from docx_runsafe import DocxDocument, get_run_text, qn  # noqa: E402
from generate_letters import _new_run_folder, generate_run, safe_filename, substitute_all  # noqa: E402
from validate import REPO_ROOT, load_field_mapping, validate_rows  # noqa: E402

MAPPING = load_field_mapping()
MARKER = MAPPING["fixed_values"]["bonus_marker"]
MARKERS_PER_TEMPLATE = {"non_bonus": 0, "performance": 1, "company_performance": 1, "fixed": 1, "retention": 3}

BASE_ROW = {
    "Emp Code": "OT-000", "Name": "Test Person", "Letter_on_Date": "12\xa0March\xa02026\xa0",
    "Effective_From_Date": "\xa001\xa0April\xa02026", "Rating_Grade": "Meets Expectation", "Designation": "Lead DevOps Specialist",
    "Gross_Salary": "2200000", "Bonus": "0", "CTC_Yearly": "2200000", "CTC_Monthly": "183333",
    "Basic_Salary_Yearly": "1100000", "Basic_Salary_Monthly": "91667", "HRA_Yearly": "550000", "HRA_Monthly": "45833",
    "Other_Allowance_Yearly": "478000", "Other_Allowance_Monthly": "39833", "EPF_Yearly": "72000", "EPF_Monthly": "6000",
}


def letter_text(path):
    doc = DocxDocument.load(str(path))
    return [" ".join("".join(get_run_text(r) for r in p.findall(qn("r"))).split()) for p in doc.root.iter(qn("p"))]


class Generated(unittest.TestCase):
    def generate(self, key, row=BASE_ROW, **kwargs):
        valid, rejected = validate_rows([row], MAPPING)
        self.assertEqual([r.reason for r in rejected], [])
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        return generate_run(valid, rejected, key, kwargs.get("location", "Noida, India"),
                            kwargs.get("financial_year", "2025-2026"), MAPPING, Path(tmp.name))


@unittest.skipUnless((REPO_ROOT / "FGHJKL").exists(), "HR's source letters aren't in this checkout")
class TestRoundTrip(unittest.TestCase):
    def test_each_template_filled_with_its_own_values_reproduces_its_source(self):
        for key, spec in MAPPING["templates"].items():
            with self.subTest(template=key):
                doc = DocxDocument.load(str(REPO_ROOT / spec["file"]))
                substitute_all(doc, token_values(key))
                with tempfile.TemporaryDirectory() as tmp:
                    out = Path(tmp) / "out.docx"
                    doc.save(str(out))
                    self.assertEqual(letter_text(out), letter_text(REPO_ROOT / spec["source"]))


class TestStylesAndMarkers(Generated):
    def test_each_letter_prints_in_its_own_style(self):
        expected = {
            "non_bonus": ("12-Mar-26", "CTC INR 2200000"),
            "performance": ("12-Mar-26", "CTC INR 2200000"),
            "company_performance": ("12-Mar-26", "CTC INR 2200000"),
            "fixed": ("12 March 2026", "INR 2,200,000 CTC"),
            "retention": ("12 March 2026", "INR 2,200,000 CTC"),
        }
        for key, (date_text, ctc_text) in expected.items():
            with self.subTest(template=key):
                run_dir, generated, _ = self.generate(key)
                lines = letter_text(run_dir / generated[0])
                self.assertIn(date_text, lines)
                self.assertTrue(any(ctc_text in line and "with effect from 01 April 2026" in line for line in lines), lines[:20])

    def test_bonus_letters_carry_markers_and_non_bonus_none(self):
        for key, count in MARKERS_PER_TEMPLATE.items():
            with self.subTest(template=key):
                run_dir, generated, _ = self.generate(key)
                joined = "\n".join(letter_text(run_dir / generated[0]))
                self.assertEqual(joined.count(MARKER), count)
                self.assertEqual(MAPPING["templates"][key]["has_bonus"], count > 0)

    def test_salary_table_comes_straight_from_the_sheet(self):
        for key in MARKERS_PER_TEMPLATE:
            with self.subTest(template=key):
                run_dir, generated, _ = self.generate(key)
                lines = letter_text(run_dir / generated[0])
                for expected in ("INR1,100,000", "INR91,667", "INR550,000", "INR478,000", "INR72,000", "INR6,000", "INR2,200,000", "INR183,333"):
                    self.assertIn(expected, lines)

    def test_run_level_values_and_ratings_reach_the_letter(self):
        run_dir, generated, _ = self.generate("non_bonus", location="Pune, India", financial_year="2026-2027")
        joined = "\n".join(letter_text(run_dir / generated[0]))
        self.assertIn("Pune, India", joined)
        self.assertIn("financial year 2026-2027", joined)
        self.assertIn("“Meets Expectation”", joined)


PROMOTION_ROW = {
    "Emp Code": "OT-000", "Name": "Test Person", "Letter_on_Date": "14 May 2026",
    "Effective_From_Date": "\xa001\xa0October\xa02026", "Designation": "Regional Sales Manager - West",
}


class TestProgressionLetter(Generated):
    def test_five_columns_are_enough_and_dates_keep_the_letters_style(self):
        valid, rejected = validate_rows([PROMOTION_ROW], MAPPING, has_salary=False)
        self.assertEqual([r.reason for r in rejected], [])
        with tempfile.TemporaryDirectory() as tmp:
            run_dir, generated, failed = generate_run(valid, [], "progression", "Pune, India", "2025-2026", MAPPING, Path(tmp))
            self.assertEqual((generated, failed), (["Progression_OT-000_Test_Person.docx"], []))
            lines = letter_text(run_dir / generated[0])
        joined = "\n".join(lines)
        self.assertIn("May 14, 2026", lines)
        self.assertIn("Pune, India", lines)
        self.assertIn("promoted to Regional Sales Manager - West with effect from 01 Oct \u201826.", joined)
        self.assertNotIn("INR", joined)
        self.assertNotIn(MARKER, joined)

    def test_salary_columns_are_ignored_when_present(self):
        row = {**BASE_ROW, "Gross_Salary": "junk", "CTC_Monthly": "", "Rating_Grade": ""}
        valid, rejected = validate_rows([row], MAPPING, has_salary=False)
        self.assertEqual((len(valid), rejected), (1, []))
        self.assertEqual(valid[0].warnings, [])

    def test_bad_rows_are_still_rejected(self):
        for field, value in (("Designation", ""), ("Name", ""), ("Effective_From_Date", "31 April 2026"), ("Letter_on_Date", "soon")):
            with self.subTest(field=field):
                _, rejected = validate_rows([{**PROMOTION_ROW, field: value}], MAPPING, has_salary=False)
                self.assertIn(field, rejected[0].reason)
        _, rejected = validate_rows([PROMOTION_ROW, PROMOTION_ROW], MAPPING, has_salary=False)
        self.assertIn("duplicate", rejected[0].reason)

    def test_appraisal_letters_still_require_salary(self):
        self.assertIn("Gross_Salary", missing_columns(list(PROMOTION_ROW)))
        self.assertEqual(missing_columns(list(PROMOTION_ROW), has_salary=False), [])
        _, rejected = validate_rows([PROMOTION_ROW], MAPPING)
        self.assertEqual(len(rejected), 1)


class TestWordCompatibility(Generated):
    def test_every_ignorable_prefix_stays_declared(self):
        # Word refuses a file whose mc:Ignorable names an undeclared prefix.
        for key in MAPPING["templates"]:
            with self.subTest(template=key):
                run_dir, generated, _ = self.generate(key)
                with zipfile.ZipFile(run_dir / generated[0]) as z:
                    xml = z.read("word/document.xml").decode("utf-8")
                    self.assertIsNone(z.testzip())
                root = re.search(r"<w:document\b[^>]*>", xml).group(0)
                declared = re.findall(r"xmlns:([\w-]+)=", root)
                for prefix in re.search(r'mc:Ignorable="([^"]*)"', root).group(1).split():
                    self.assertIn(prefix, declared)
                self.assertNotIn("{{", xml)


class TestGeneration(Generated):
    def test_uploaded_name_cannot_escape_the_folder(self):
        self.assertEqual(safe_filename("../../etc", "a/b\\c d"), "Appraisal_.._.._etc_a_b_c_d.docx")
        run_dir, generated, _ = self.generate("non_bonus", {**BASE_ROW, "Name": "../../evil"})
        self.assertEqual((run_dir / generated[0]).parent, run_dir)

    def test_same_second_runs_get_separate_folders(self):
        with tempfile.TemporaryDirectory() as tmp:
            first = _new_run_folder(Path(tmp), "2026_x")
            second = _new_run_folder(Path(tmp), "2026_x")
            self.assertNotEqual(first, second)


class TestReading(unittest.TestCase):
    def test_header_aliases_and_spacing(self):
        rows, columns, sheet = read_employee_file(b"Emp_Code, BONUS ,gross_salary\r\nOT-1,0,5\r\n", "x.csv")
        self.assertEqual(rows, [{"Emp Code": "OT-1", "Bonus": "0", "Gross_Salary": "5"}])
        self.assertIsNone(sheet)
        self.assertIn("Name", missing_columns(columns))

    def test_csv_encodings(self):
        for data in ("Name\nJosé\n".encode("utf-8-sig"), "Name\nJosé\n".encode("cp1252")):
            self.assertEqual(read_employee_file(data, "x.csv")[0], [{"Name": "José"}])

    def test_excel_picks_the_sheet_with_the_columns(self):
        from datetime import datetime
        wb = Workbook()
        wb.active.title = "Salary Structure"
        wb.active.append(["", "Yearly", "Monthly"])
        wb.active.append(["Cost To Company", 2200000, 183333.33])
        data = wb.create_sheet("Appraisal Base sheet")
        data.append(["Emp_Code", "Name", "Letter_on_Date", "Basic_Salary_Yearly"])
        data.append(["OT-1", "Varun", datetime(2026, 3, 12), 1244999.5])
        buffer = io.BytesIO()
        wb.save(buffer)
        rows, _, sheet = read_employee_file(buffer.getvalue(), "x.xlsx")
        self.assertEqual(sheet, "Appraisal Base sheet")
        self.assertEqual(rows[0]["Letter_on_Date"], "12 March 2026")
        self.assertEqual(rows[0]["Basic_Salary_Yearly"], "1245000")

    def test_excel_without_the_columns_names_the_sheets(self):
        wb = Workbook()
        wb.active.title = "Notes"
        wb.active.append(["a", "b"])
        buffer = io.BytesIO()
        wb.save(buffer)
        with self.assertRaises(ValueError) as ctx:
            read_employee_file(buffer.getvalue(), "x.xlsx")
        self.assertIn("Notes", str(ctx.exception))

    def test_bad_excel_gives_a_readable_error(self):
        with self.assertRaises(ValueError):
            read_employee_file(b"not really excel", "x.xlsx")

    @unittest.skipUnless((REPO_ROOT / "Appraisal Automate (1).xlsx").exists(), "HR's workbook isn't in this checkout")
    def test_hr_workbook_is_readable_and_valid_for_every_template(self):
        rows, columns, sheet = read_employee_file(REPO_ROOT / "Appraisal Automate (1).xlsx")
        self.assertEqual(sheet, "Appraisal Base sheet")
        self.assertEqual(missing_columns(columns), [])
        valid, rejected = validate_rows(rows, MAPPING)
        self.assertEqual([r.reason for r in rejected], [])
        self.assertEqual(len(valid), 1)
        self.assertEqual(valid[0].derived["rating_text"], "Meets Expectation")
        for key in MAPPING["templates"]:
            with self.subTest(template=key), tempfile.TemporaryDirectory() as tmp:
                _, generated, failed = generate_run(valid, [], key, "Noida, India", "2025-2026", MAPPING, Path(tmp))
                self.assertEqual((len(generated), failed), (1, []))


if __name__ == "__main__":
    unittest.main()
