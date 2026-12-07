import sys
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
import formatting  # noqa: E402

class TestDates(unittest.TestCase):
    def test_effective_date_cleaned_and_zero_padded(self):
        self.assertEqual(formatting.parse_effective_date("\xa001\xa0April\xa02026"), "01 April 2026")
        self.assertEqual(formatting.parse_effective_date("1 April 2026"), "01 April 2026")

    def test_impossible_or_unknown_dates_rejected(self):
        for bad in ("31 February 2026", "2026-07-24", "24 Julyy 2026", "\xa0\xa0", None):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                formatting.parse_effective_date(bad)
            with self.subTest(letter=bad), self.assertRaises(ValueError):
                formatting.parse_letter_date(bad)

    def test_letter_date_reads_both_styles_and_prints_in_the_asked_one(self):
        self.assertEqual(formatting.parse_letter_date(" 27-Apr-26 "), date(2026, 4, 27))
        self.assertEqual(formatting.parse_letter_date("12\xa0March\xa02026\xa0"), date(2026, 3, 12))
        value = date(2025, 11, 18)
        self.assertEqual(formatting.format_letter_date(value, "%d-%b-%y"), "18-Nov-25")
        self.assertEqual(formatting.format_letter_date(value, "%d %B %Y"), "18 November 2025")
        with self.assertRaises(ValueError):
            formatting.parse_letter_date("31-Feb-26")


class TestMoney(unittest.TestCase):
    def test_accepted_forms(self):
        self.assertEqual(formatting.parse_money("43200"), 43200)
        self.assertEqual(formatting.parse_money("INR1,345,645"), 1345645)
        self.assertEqual(formatting.parse_money(150000), 150000)
        self.assertEqual(formatting.parse_money("1000.00"), 1000)

    def test_rejected_forms(self):
        for bad in ("INR1,345.50", "not a number", "", None, "-500"):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                formatting.parse_money(bad)

    def test_output_formats(self):
        self.assertEqual(formatting.format_currency_inr(1345645), "INR1,345,645")
        self.assertEqual(formatting.format_currency_inr(0), "INR0")
        self.assertEqual(formatting.format_ctc(700000, "plain"), "700000")
        self.assertEqual(formatting.format_ctc(2300000, "grouped"), "2,300,000")
        with self.assertRaises(ValueError):
            formatting.format_ctc(1, "fancy")


class TestRating(unittest.TestCase):
    def test_printed_as_typed_with_only_spaces_tidied(self):
        self.assertEqual(formatting.clean_rating(" Meets\xa0 Expectation "), "Meets Expectation")
        self.assertEqual(formatting.clean_rating("Exceed Expectations"), "Exceed Expectations")
        self.assertEqual(formatting.clean_rating("Brand new wording"), "Brand new wording")

    def test_empty_rejected(self):
        for bad in ("", "  ", None):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                formatting.clean_rating(bad)


if __name__ == "__main__":
    unittest.main()
