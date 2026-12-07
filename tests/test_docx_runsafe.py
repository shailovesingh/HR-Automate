"""Unit tests for the run-safe substitution helper - the single most likely
place for silent formatting corruption per CLAUDE.md."""
import sys
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
from docx_runsafe import qn, get_run_text, runsafe_replace, set_run_text  # noqa: E402


def make_paragraph(run_texts: list[str], rpr_bold: list[bool] | None = None) -> ET.Element:
    """Build a <w:p> with one <w:r><w:rPr>...</w:rPr><w:t>text</w:t></w:r>
    per entry in run_texts, optionally marking some runs bold so we can
    assert formatting survives a replace."""
    p = ET.Element(qn("p"))
    rpr_bold = rpr_bold or [False] * len(run_texts)
    for text, bold in zip(run_texts, rpr_bold):
        r = ET.SubElement(p, qn("r"))
        if bold:
            rpr = ET.SubElement(r, qn("rPr"))
            ET.SubElement(rpr, qn("b"))
        t = ET.SubElement(r, qn("t"))
        t.text = text
    return p


def paragraph_runs_text(p: ET.Element) -> list[str]:
    return [get_run_text(r) for r in p.findall(qn("r"))]


class TestRunsafeReplace(unittest.TestCase):
    def test_single_run_whole_match(self):
        p = make_paragraph(["XYZ"])
        ok = runsafe_replace(p, "XYZ", "{{EMPLOYEE_NAME}}")
        self.assertTrue(ok)
        self.assertEqual(paragraph_runs_text(p), ["{{EMPLOYEE_NAME}}"])

    def test_token_spans_two_runs(self):
        # e.g. year split as '202' + '6'
        p = make_paragraph(["202", "6"])
        ok = runsafe_replace(p, "2026", "{{EFFECTIVE_YEAR}}")
        self.assertTrue(ok)
        # Both runs are fully consumed by the match, so they collapse to one.
        self.assertEqual(paragraph_runs_text(p), ["{{EFFECTIVE_YEAR}}"])

    def test_token_spans_five_runs_collapses_to_one(self):
        # e.g. '21-Aug-26' split as ['2','1','-','Aug','-26']
        p = make_paragraph(["2", "1", "-", "Aug", "-26"])
        ok = runsafe_replace(p, "21-Aug-26", "{{LETTER_DATE}}")
        self.assertTrue(ok)
        runs = p.findall(qn("r"))
        self.assertEqual(len(runs), 1)
        self.assertEqual(get_run_text(runs[0]), "{{LETTER_DATE}}")

    def test_partial_run_prefix_and_suffix_preserved(self):
        # 'Your designation will be' + ' DevOps Specialist' + '.'
        p = make_paragraph(["Your designation will be", " DevOps Specialist", "."])
        ok = runsafe_replace(p, "DevOps Specialist", "{{DESIGNATION}}")
        self.assertTrue(ok)
        self.assertEqual(
            paragraph_runs_text(p),
            ["Your designation will be", " {{DESIGNATION}}", "."],
        )

    def test_match_not_found_returns_false_and_leaves_paragraph_untouched(self):
        p = make_paragraph(["Hello", " World"])
        before = paragraph_runs_text(p)
        ok = runsafe_replace(p, "NOT_PRESENT", "{{X}}")
        self.assertFalse(ok)
        self.assertEqual(paragraph_runs_text(p), before)

    def test_unrelated_runs_in_paragraph_are_untouched(self):
        p = make_paragraph(["“", "Meets", " Expectation", "”"])
        ok = runsafe_replace(p, "Meets Expectation", "{{RATING_TEXT}}")
        self.assertTrue(ok)
        # Both matched runs are fully consumed and collapse to one; the
        # untouched quote-mark runs before/after are left exactly as-is.
        self.assertEqual(paragraph_runs_text(p), ["“", "{{RATING_TEXT}}", "”"])

    def test_bold_formatting_preserved_on_anchor_run(self):
        p = make_paragraph(["prefix ", "BOLD_TARGET", " suffix"], rpr_bold=[False, True, False])
        runsafe_replace(p, "BOLD_TARGET", "{{TOKEN}}")
        runs = p.findall(qn("r"))
        # anchor run (index 1, where the match started) must keep its rPr/b
        self.assertIsNotNone(runs[1].find(qn("rPr")))
        self.assertIsNotNone(runs[1].find(qn("rPr")).find(qn("b")))
        # surrounding runs keep their own (non-bold) formatting
        self.assertIsNone(runs[0].find(qn("rPr")))
        self.assertIsNone(runs[2].find(qn("rPr")))

    def test_suffix_run_keeps_its_own_formatting_not_anchors(self):
        # partial-overlap suffix run must retain ITS OWN rPr, not the anchor's
        p = make_paragraph(["20", "26 extra"], rpr_bold=[True, False])
        runsafe_replace(p, "2026", "{{YEAR}}")
        runs = p.findall(qn("r"))
        self.assertEqual(len(runs), 2)
        self.assertEqual(get_run_text(runs[0]), "{{YEAR}}")
        self.assertEqual(get_run_text(runs[1]), " extra")
        self.assertIsNotNone(runs[0].find(qn("rPr")))  # anchor kept bold
        self.assertIsNone(runs[1].find(qn("rPr")))  # suffix run stayed non-bold


class TestSetRunText(unittest.TestCase):
    def test_multiple_t_elements_collapsed_to_one(self):
        r = ET.Element(qn("r"))
        t1 = ET.SubElement(r, qn("t"))
        t1.text = "a"
        t2 = ET.SubElement(r, qn("t"))
        t2.text = "b"
        set_run_text(r, "replaced")
        self.assertEqual(get_run_text(r), "replaced")
        self.assertEqual(len(r.findall(qn("t"))), 1)


if __name__ == "__main__":
    unittest.main()
