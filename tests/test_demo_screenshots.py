"""Checks for the demo screenshot export (#535)."""
import json
from pathlib import Path
import struct
import sys
import tempfile
import unittest
import zlib

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools" / "demobuild"))

import render_screenshots  # noqa: E402

WORKFLOW = ROOT / ".github" / "workflows" / "demo-explorer.yml"
SCRIPT = ROOT / "ci" / "Export-DemoScreenshots.ps1"


def tiny_png(path, width, height):
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    raw = b"".join(b"\x00" + b"\x00" * width for _ in range(height))
    path.write_bytes(render_screenshots.PNG_SIGNATURE
                     + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0))
                     + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


class ManifestTests(unittest.TestCase):
    def write(self, directory, **overrides):
        sheets = [{"order": i, "sheet": f"Sheet {i}", "pdf": f"{i:02d}-sheet-{i}.pdf"}
                  for i in range(1, 11)]
        for sheet in sheets:
            (directory / sheet["pdf"]).write_bytes(b"%PDF-1.7\n")
        data = {"status": "PASS", "commit": "abc", "sheets": sheets}
        data.update(overrides)
        # PowerShell writes UTF-8 with a byte-order mark.
        (directory / "export-manifest.json").write_text(json.dumps(data), encoding="utf-8-sig")
        return data

    def test_a_complete_manifest_is_accepted(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.write(Path(tmp))
            self.assertEqual(len(render_screenshots.load_manifest(tmp)["sheets"]), 10)

    def test_a_failed_export_is_refused_with_its_reason(self):
        with tempfile.TemporaryDirectory() as tmp:
            self.write(Path(tmp), status="FAIL", error="Excel was busy")
            with self.assertRaisesRegex(ValueError, "Excel was busy"):
                render_screenshots.load_manifest(tmp)

    def test_a_missing_sheet_or_pdf_is_refused(self):
        with tempfile.TemporaryDirectory() as tmp:
            data = self.write(Path(tmp))
            (Path(tmp) / data["sheets"][3]["pdf"]).unlink()
            with self.assertRaisesRegex(ValueError, "missing PDF"):
                render_screenshots.load_manifest(tmp)
        with tempfile.TemporaryDirectory() as tmp:
            data = self.write(Path(tmp))
            self.write(Path(tmp), sheets=data["sheets"][:9])
            with self.assertRaisesRegex(ValueError, "expected 10 sheets"):
                render_screenshots.load_manifest(tmp)

    def test_a_pdf_name_cannot_leave_the_directory(self):
        with tempfile.TemporaryDirectory() as tmp:
            data = self.write(Path(tmp))
            data["sheets"][0]["pdf"] = "../outside.pdf"
            self.write(Path(tmp), sheets=data["sheets"])
            with self.assertRaisesRegex(ValueError, "unexpected PDF name"):
                render_screenshots.load_manifest(tmp)


class PageTests(unittest.TestCase):
    def test_pages_are_ordered_numerically_and_sized_from_the_header(self):
        with tempfile.TemporaryDirectory() as tmp:
            for page in (10, 2, 1):
                tiny_png(Path(tmp) / f"03-tails-{page}.png", 4 + page, 3)
            tiny_png(Path(tmp) / "03-tails-extra.png", 1, 1)
            pages = render_screenshots.pages_for(tmp, "03-tails")
            self.assertEqual([p.name for p in pages], ["03-tails-1.png", "03-tails-2.png", "03-tails-10.png"])
            self.assertEqual(render_screenshots.png_size(pages[-1]), (14, 3))

    def test_pages_without_text_are_left_out(self):
        texts = ["Home\n", "", " \n\f", "table end", "\f"]
        self.assertEqual(render_screenshots.kept_pages(texts), [1, 4])
        self.assertEqual(render_screenshots.kept_pages(["", "\f"]), [])

    def test_a_non_png_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "x.png"
            path.write_bytes(b"not a png at all, really not")
            with self.assertRaises(ValueError):
                render_screenshots.png_size(path)


class WorkflowTests(unittest.TestCase):
    def test_the_export_is_opt_in_and_follows_the_save_contract(self):
        text = WORKFLOW.read_text(encoding="utf-8")
        self.assertIn("screenshots:", text)
        export = text.index("ci\\Export-DemoScreenshots.ps1")
        self.assertGreater(export, text.index("ci\\Test-DemoPackage.ps1"))
        self.assertIn("if: ${{ inputs.screenshots }}", text[text.rindex("- name:", 0, export):export])

    def test_the_export_never_saves_and_writes_no_document_properties(self):
        script = SCRIPT.read_text(encoding="utf-8")
        self.assertIn("Workbooks.Open($path, 0, $true)", script)
        self.assertIn("$book.Close($false)", script)
        self.assertNotIn(".Save(", script)
        self.assertNotIn("CopyPicture", script)
        self.assertIn("ExportAsFixedFormat(0, $file, 0, $false, $true)", script)


if __name__ == "__main__":
    unittest.main()
