"""Drives app.py through select, upload, check, generate, using CSV and Excel."""
import csv
import io
import shutil
import sys
import unittest
import zipfile
from pathlib import Path

from openpyxl import Workbook
from streamlit.testing.v1 import AppTest

sys.path.insert(0, str(Path(__file__).parent))
from test_templates import BASE_ROW, REPO_ROOT  # noqa: E402

GOOD = {**BASE_ROW, "Emp Code": "OT-011", "Name": "Rahul Dubey"}
BAD = {**BASE_ROW, "Emp Code": "OT-999", "Name": "Broken Row", "Gross_Salary": "1"}


def csv_upload(rows):
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=list(GOOD))
    writer.writeheader()
    writer.writerows(rows)
    return ("employees.csv", buffer.getvalue().encode("utf-8"), "text/csv")


def excel_upload(rows):
    wb = Workbook()
    wb.active.append(list(GOOD))
    for row in rows:
        wb.active.append(list(row.values()))
    buffer = io.BytesIO()
    wb.save(buffer)
    return ("employees.xlsx", buffer.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


class TestApp(unittest.TestCase):
    def start(self, template_key, upload):
        at = AppTest.from_file(str(REPO_ROOT / "app.py"), default_timeout=60).run()
        self.assertFalse(at.exception)
        at.radio[0].set_value(template_key).run()
        at.file_uploader[0].set_value(upload).run()
        self.assertFalse(at.exception)
        return at

    def generate(self, at):
        at.button[0].click().run()
        self.assertFalse(at.exception)
        run_dir = at.session_state["result"]["dir"]
        self.addCleanup(shutil.rmtree, run_dir, ignore_errors=True)
        return run_dir

    def test_five_letter_types_offered(self):
        at = AppTest.from_file(str(REPO_ROOT / "app.py"), default_timeout=60).run()
        self.assertEqual(at.radio[0].options, ["Non Bonus", "Performance Bonus", "Company Performance Bonus", "Fixed Bonus", "Retention"])

    def test_bonus_letter_shows_the_manual_step_and_non_bonus_does_not(self):
        at = AppTest.from_file(str(REPO_ROOT / "app.py"), default_timeout=60).run()
        self.assertEqual(len(at.warning), 0)
        at.radio[0].set_value("retention").run()
        self.assertIn("[ENTER AMOUNT]", at.warning[0].value)

    def test_good_and_bad_rows_from_each_file_type(self):
        for upload in (csv_upload([GOOD, BAD]), excel_upload([GOOD, BAD])):
            with self.subTest(file=upload[0]):
                at = self.start("performance", upload)
                self.assertEqual([m.value for m in at.metric], ["1", "0", "1"])
                self.assertEqual(at.button[0].disabled, False)
                run_dir = self.generate(at)
                self.assertTrue((run_dir / "Appraisal_OT-011_Rahul_Dubey.docx").exists())
                self.assertFalse((run_dir / "Appraisal_OT-999_Broken_Row.docx").exists())
                self.assertIn(str(run_dir), [c.value for c in at.code])
                names = zipfile.ZipFile(io.BytesIO(at.session_state["result"]["zip"])).namelist()
                self.assertIn("validation_report.csv", names)
                self.assertIn("Appraisal_OT-011_Rahul_Dubey.docx", names)

    def test_rerun_does_not_generate_again(self):
        at = self.start("non_bonus", csv_upload([GOOD]))
        run_dir = self.generate(at)
        at.run()
        self.assertEqual(at.session_state["result"]["dir"], run_dir)
        self.assertEqual(at.button[0].disabled, True)

    def test_missing_column_is_named(self):
        at = self.start("fixed", ("x.csv", b"Emp Code,Name\nOT-1,A\n", "text/csv"))
        self.assertTrue(any("CTC_Yearly" in e.value for e in at.error))
        self.assertEqual(len(at.button), 0)


if __name__ == "__main__":
    unittest.main()
