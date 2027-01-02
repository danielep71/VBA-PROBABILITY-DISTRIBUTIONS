"""Tests for the index of the numerical studies (tools/check_studies.py)."""

from __future__ import annotations

import contextlib
import io
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import check_studies  # noqa: E402

RUN = "12345678901"


def entry(study: str, **changes: Any) -> dict[str, Any]:
    return {"study": study, "issues": [7], "scope": "Beta", "status": "adopted",
            "excel_run": RUN, "result": f"{study}/RESULT.md", **changes}


class StudiesTest(unittest.TestCase):
    """Each rule on a made-up repository with the studies ``alpha`` and ``beta``."""

    def setUp(self) -> None:
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)
        self.git("init", "-q")
        for study in ("alpha", "beta"):
            self.put(f"benchmark/{study}/README.md", f"# {study}\n")
            self.put(f"benchmark/{study}/RESULT.md", f"Excel run {RUN}.\n")
        self.put("benchmark/README.md", "# Not a study\n")
        self.registry([entry("alpha"), entry("beta")])
        self.assertEqual(check_studies.check(self.root, write=True), [])
        self.git("add", "-A")

    def git(self, *args: str) -> None:
        subprocess.run(["git", *args], cwd=self.root, check=True, capture_output=True)

    def put(self, name: str, text: str) -> None:
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(text, encoding="utf-8", newline="\n")
        self.git("add", "--", name)

    def registry(self, studies: list[Any], version: int = 1) -> None:
        self.put("benchmark/studies.json",
                 json.dumps({"schema_version": version, "studies": studies}))

    def assert_refused(self, text: str) -> None:
        findings = check_studies.check(self.root)
        self.assertTrue(any(text in finding for finding in findings), findings)
        # A registry that is wrong is never rendered.
        before = (self.root / check_studies.INDEX).read_bytes()
        self.assertTrue(check_studies.check(self.root, write=True))
        self.assertEqual((self.root / check_studies.INDEX).read_bytes(), before)

    def test_complete_index_passes(self) -> None:
        self.assertEqual(check_studies.check(self.root), [])

    def test_new_folder_without_entry(self) -> None:
        self.put("benchmark/gamma/run.py", "")
        self.assert_refused("gamma: study folder without an entry")

    def test_untracked_folder_is_not_a_study(self) -> None:
        (self.root / "benchmark/__pycache__").mkdir()
        (self.root / "benchmark/__pycache__/x.pyc").write_bytes(b"")
        self.assertEqual(check_studies.check(self.root), [])

    def test_entry_without_folder(self) -> None:
        self.registry([entry("alpha"), entry("beta"),
                       entry("gone", result="beta/RESULT.md")])
        self.assert_refused("gone: entry without a study folder")

    def test_order_and_repetition(self) -> None:
        for studies in ([entry("beta"), entry("alpha")],
                        [entry("alpha"), entry("alpha"), entry("beta")]):
            with self.subTest(studies=[item["study"] for item in studies]):
                self.registry(studies)
                self.assert_refused("alphabetical order, each study once")

    def test_malformed_fields(self) -> None:
        cases = (
            ({"status": "done"}, "unknown status 'done'"),
            ({"issues": [9, 7]}, "ascending issue numbers"),
            ({"issues": [7, 7]}, "ascending issue numbers"),
            ({"issues": ["7"]}, "ascending issue numbers"),
            ({"scope": " "}, "scope must be a non-empty text"),
            ({"scope": "a\nb"}, "scope must be a non-empty text"),
            ({"result": "alpha/MISSING.md"}, "MISSING.md is not tracked"),
            ({"excel_run": "1234"}, "excel_run must be a run number"),
            ({"excel_run": "12345678902"}, "12345678902 is cited neither"),
            ({"extra": 1}, "must hold exactly"),
        )
        for changes, message in cases:
            with self.subTest(changes=changes):
                self.registry([entry("alpha", **changes), entry("beta")])
                self.assert_refused(message)

    def test_run_cited_only_in_another_study(self) -> None:
        self.put("benchmark/alpha/RESULT.md", "No run.\n")
        self.assert_refused(f"alpha: Excel run {RUN} is cited neither")
        # A result kept in another folder may hold the citation.
        self.registry([entry("alpha", result="beta/RESULT.md"), entry("beta")])
        self.assertEqual(check_studies.check(self.root, write=True), [])

    def test_words_in_place_of_a_run(self) -> None:
        for word in check_studies.EXCEL:
            with self.subTest(word=word):
                self.registry([entry("alpha", excel_run=word), entry("beta")])
                self.assertEqual(check_studies.check(self.root, write=True), [])

    def test_wrong_schema_and_invalid_json(self) -> None:
        self.registry([entry("alpha"), entry("beta")], version=2)
        self.assert_refused("needs schema_version 1")
        self.put("benchmark/studies.json", "{")
        self.assert_refused("not valid JSON")

    def test_edited_or_missing_index(self) -> None:
        index = self.root / check_studies.INDEX
        index.write_text(index.read_text(encoding="utf-8") + "x\n", encoding="utf-8")
        self.assertIn("is not current", check_studies.check(self.root)[0])
        index.unlink()
        self.assertIn("is not current", check_studies.check(self.root)[0])

    def test_rendered_row(self) -> None:
        self.git("rm", "-q", "--cached", "benchmark/beta/README.md")
        self.registry([entry("alpha", issues=[], scope="tail beyond |t| = 16"), entry("beta")])
        self.assertEqual(check_studies.check(self.root, write=True), [])
        text = (self.root / check_studies.INDEX).read_text(encoding="utf-8")
        self.assertIn("| [`alpha`](alpha/README.md) | - | tail beyond \\|t\\| = 16 | adopted "
                      f"| {RUN} | [`RESULT.md`](alpha/RESULT.md) |", text)
        self.assertIn("| [`beta`](beta/) | #7 |", text)


class RepositoryTest(unittest.TestCase):
    def test_this_repository(self) -> None:
        with contextlib.redirect_stdout(io.StringIO()) as out:
            code = check_studies.main(["--root", str(ROOT)])
        self.assertEqual((code, out.getvalue()),
                         (0, "benchmark/STUDIES.md is complete and current\n"))


if __name__ == "__main__":
    unittest.main()
