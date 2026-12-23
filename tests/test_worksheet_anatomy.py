"""Checks for the annotated demo worksheet anatomy (#250)."""
import hashlib
import json
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "docs" / "visuals"))

import generate_worksheet_anatomy as anatomy  # noqa: E402

ASSETS = ROOT / "assets"
NOTE = ROOT / "docs" / "visuals" / "worksheet-anatomy.md"


def sha256(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


class AnatomyTests(unittest.TestCase):
    def setUp(self):
        self.record = json.loads((ASSETS / "worksheet-anatomy.json").read_text(encoding="utf-8"))

    def test_source_page_matches_its_record(self):
        source = self.record["source_png"]
        path = ASSETS / source["file"]
        self.assertEqual(sha256(path), source["sha256"])
        self.assertEqual(path.stat().st_size, source["bytes"])
        self.assertEqual(anatomy.png_size(path), (source["width"], source["height"]))

    def test_record_names_the_run_and_workbook(self):
        self.assertEqual(self.record["sheet"], "Comparison")
        self.assertRegex(self.record["workbook_sha256"], r"^[0-9A-F]{64}$")
        self.assertRegex(self.record["commit"], r"^[0-9a-f]{40}$")
        self.assertEqual(self.record["evidence_checked"], sum(len(a[4]) for a in anatomy.ANNOTATIONS))

    def test_svg_is_regenerated_from_the_source(self):
        svg = anatomy.build_svg(anatomy.load_record())
        self.assertEqual((ASSETS / "worksheet-anatomy.svg").read_text(encoding="utf-8"), svg)

    def test_png_has_the_svg_size(self):
        self.assertEqual(anatomy.png_size(ASSETS / "worksheet-anatomy.png"), (anatomy.WIDTH, anatomy.HEIGHT))

    def test_evidence_check_refuses_a_missing_claim(self):
        with self.assertRaises(ValueError):
            anatomy.check_evidence("Editable inputs only")

    def test_boxes_lie_on_the_page(self):
        width, height = self.record["source_png"]["width"], self.record["source_png"]["height"]
        numbers = [a[0] for a in anatomy.ANNOTATIONS]
        self.assertEqual(numbers, list(range(1, len(numbers) + 1)))
        for _, (x0, y0, x1, y1), *_ in anatomy.ANNOTATIONS:
            self.assertTrue(0 <= x0 < x1 <= width and 0 <= y0 < y1 <= height)

    def test_note_names_the_recorded_run_and_workbook(self):
        text = NOTE.read_text(encoding="utf-8")
        self.assertIn(str(self.record["run"]), text)
        self.assertIn(self.record["workbook_sha256"], text)
        self.assertIn(f"build {self.record['excel_build']}", text)
        self.assertIn(self.record["commit"][:7], text)


if __name__ == "__main__":
    unittest.main()
