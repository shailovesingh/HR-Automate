import sys
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
from validate import load_field_mapping, validate_row, validate_rows  # noqa: E402

MAPPING = load_field_mapping()

BASE_ROW = {
    "Emp Code": "OT-001",
    "Name": "Test Employee",
    "Letter_on_Date": "27-Apr-26",
    "Effective_From_Date": "\xa001\xa0April\xa02026",
    "Rating_Grade": "Meets Expectation",
    "Designation": "Engineer",
    "Gross_Salary": "1000000",
    "Bonus": "0",
    "CTC_Yearly": "1000000",
    "CTC_Monthly": "83333",
    "Basic_Salary_Yearly": "500000",
    "Basic_Salary_Monthly": "41667",
    "HRA_Yearly": "250000",
    "HRA_Monthly": "20833",
    "Other_Allowance_Yearly": "200000",
    "Other_Allowance_Monthly": "16667",
    "EPF_Yearly": "50000",
    "EPF_Monthly": "4167",
    "Gross Salary_Yearly": "999999",  # hard-coded leftover, must never be read
    "Gross_Salary_Monthly": "INR1",
}


def check(**overrides):
    return validate_row({**BASE_ROW, **overrides}, MAPPING)


class TestReconciliation(unittest.TestCase):
    def test_exact_row_has_no_warning(self):
        result = check()
        self.assertTrue(result.ok, result.reason)
        self.assertEqual(result.warnings, [])

    def test_re_1_off_warns_and_keeps_sheet_figure(self):
        result = check(Gross_Salary="1000001")
        self.assertTrue(result.ok, result.reason)
        self.assertEqual(len(result.warnings), 1)
        self.assertIn("Re 1", result.warnings[0])
        self.assertEqual(result.derived["money"]["Gross_Salary"], 1000001)

    def test_rs_2_off_rejected(self):
        for field in ({"Gross_Salary": "1000002"}, {"CTC_Yearly": "1000002", "Gross_Salary": "1000002"}, {"CTC_Monthly": "83335"}):
            with self.subTest(field=field):
                result = check(**field)
                self.assertFalse(result.ok)
                self.assertIn("CTC reconciliation failed", result.reason)

    def test_never_reads_the_leftover_gross_columns(self):
        self.assertTrue(check(**{"Gross Salary_Yearly": "1", "Gross_Salary_Monthly": "x"}).ok)


class TestBonusIsNotCalculated(unittest.TestCase):
    def test_zero_or_missing_bonus_is_fine(self):
        for bonus in ("0", "", "  "):
            with self.subTest(bonus=bonus):
                result = check(Bonus=bonus)
                self.assertTrue(result.ok, result.reason)
                self.assertEqual(result.warnings, [])

    def test_nonzero_bonus_only_warns_and_never_changes_the_figures(self):
        result = check(Bonus="200000")
        self.assertTrue(result.ok, result.reason)
        self.assertIn("ignored", result.warnings[0])
        self.assertEqual(result.derived["money"]["Gross_Salary"], 1000000)

    def test_unreadable_bonus_rejected(self):
        self.assertFalse(check(Bonus="lots").ok)


class TestFieldChecks(unittest.TestCase):
    def test_bad_fields_rejected_with_the_cause_named(self):
        for overrides, expected in (
            ({"Name": ""}, "Name"),
            ({"Rating_Grade": ""}, "Rating_Grade"),
            ({"Effective_From_Date": "31 February 2026"}, "Effective_From_Date"),
            ({"Letter_on_Date": "someday"}, "Letter_on_Date"),
            ({"HRA_Yearly": ""}, "HRA_Yearly"),
        ):
            with self.subTest(overrides=overrides):
                result = check(**overrides)
                self.assertFalse(result.ok)
                self.assertIn(expected, result.reason)

    def test_rating_is_kept_exactly_and_both_date_styles_accepted(self):
        for rating in ("Meets Expectations", "Meets Expectation", "Outstanding work"):
            self.assertEqual(check(Rating_Grade=rating).derived["rating_text"], rating)
        for letter_date in ("12\xa0March\xa02026\xa0", "12-Mar-26", " 12 March 2026"):
            self.assertEqual(check(Letter_on_Date=letter_date).derived["letter_date"], date(2026, 3, 12))
        self.assertEqual(check().derived["effective_date"], "01 April 2026")


class TestRows(unittest.TestCase):
    def test_duplicate_emp_code_rejects_both(self):
        valid, rejected = validate_rows([dict(BASE_ROW), dict(BASE_ROW)], MAPPING)
        self.assertEqual(valid, [])
        self.assertEqual(len(rejected), 2)
        self.assertIn("duplicate Emp Code", rejected[0].reason)

    def test_one_bad_row_does_not_block_others(self):
        good = {**BASE_ROW, "Emp Code": "OT-001", "Name": "Good"}
        bad = {**BASE_ROW, "Emp Code": "OT-002", "Name": "Bad", "Gross_Salary": "999999999"}
        valid, rejected = validate_rows([good, bad], MAPPING)
        self.assertEqual([r.name for r in valid], ["Good"])
        self.assertEqual([r.name for r in rejected], ["Bad"])


if __name__ == "__main__":
    unittest.main()
