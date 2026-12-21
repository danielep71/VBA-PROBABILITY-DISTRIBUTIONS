"""The README's library-against-SciPy numbers match the recorded run (#536)."""
import json
from pathlib import Path
import re
import unittest

ROOT = Path(__file__).resolve().parents[1]
RECORD = ROOT / "benchmark" / "excel_comparison" / "scipy_comparison_47860207443.json"
README = ROOT / "README.md"
BENCHMARK_README = ROOT / "benchmark" / "excel_comparison" / "README.md"

# README wording of each case quoted as "<winner> against <loser>" digits.
QUOTED = {
    "standard normal survival at `z = 8`": "normal survival, z = 8",
    "`z = 15`": "normal survival, z = 15",
    "the deep chi-square survival": "chi-square sf, deep tail",
    "the deep gamma survival": "gamma survival, deep",
    "the deep Poisson survival": "poisson survival, deep",
    "the deep Weibull survival": "weibull survival, deep",
    "the deep binomial survival": "binomial survival, deep",
}


def outcome(case):
    gap = case["library_digits"] - case["scipy_digits"]
    return "library" if gap >= 1 else "scipy" if gap <= -1 else "level"


class ScipyComparisonClaims(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.record = json.loads(RECORD.read_text(encoding="utf-8"))
        cls.cases = {c["label"]: c for c in cls.record["observations"]}
        cls.readme = README.read_text(encoding="utf-8")
        start = cls.readme.index("### And against SciPy, on the same cases")
        cls.section = cls.readme[start:cls.readme.index("<!-- BEGIN excel-floor note", start)]

    def test_the_record_is_the_cited_run(self):
        self.assertEqual(self.record["run"], 47860207443)
        self.assertEqual(len(self.cases), 29)
        self.assertIn("47860207443", self.section)

    def test_the_counts_follow_the_one_digit_rule(self):
        counts = {"level": 0, "library": 0, "scipy": 0}
        for case in self.cases.values():
            counts[outcome(case)] += 1
        self.assertEqual(counts, {"level": 22, "library": 5, "scipy": 2})
        for text, number in (("within one digit", 22), ("Library ahead", 5), ("SciPy ahead", 2)):
            self.assertRegex(self.section, rf"{text} \| {number} \|")
        benchmark = BENCHMARK_README.read_text(encoding="utf-8")
        self.assertIn("level on 22 cases, library ahead on 5", benchmark)
        self.assertIn("SciPy ahead on 2", benchmark)

    def test_every_quoted_pair_matches_the_record(self):
        quoted = set()
        for words, label in QUOTED.items():
            case = self.cases[label]
            match = re.search(re.escape(words) + r" \((\d+\.\d) against (\d+\.\d)", self.section)
            self.assertIsNotNone(match, words)
            first, second = float(match.group(1)), float(match.group(2))
            if outcome(case) == "library":
                expected = (case["library_digits"], case["scipy_digits"])
            else:
                self.assertEqual(outcome(case), "scipy", label)
                expected = (case["scipy_digits"], case["library_digits"])
            self.assertEqual((first, second), tuple(round(d, 1) for d in expected), label)
            quoted.add(label)
        self.assertEqual(quoted, {l for l, c in self.cases.items() if outcome(c) != "level"})

    def test_the_faq_still_says_no(self):
        faq = self.readme[self.readme.index("Is this a replacement for SciPy"):]
        self.assertTrue(faq.split("</summary>", 1)[1].lstrip().startswith("No."))


if __name__ == "__main__":
    unittest.main()
