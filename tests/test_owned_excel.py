"""Every demo script that starts Excel ends the process it started (#604)."""
from pathlib import Path
import re
import unittest

ROOT = Path(__file__).resolve().parents[1]
HELPER = ROOT / "ci" / "OwnedExcel.ps1"
# Scripts that keep their own process handling: a watchdog and per-process stop of their own.
OWN_HANDLING = {"Test-ProtectionUI.ps1", "Test-ExplorerStates.ps1"}
# Excel scripts outside the demo jobs (#604 covers the Distribution Explorer and demo-shell jobs).
OUT_OF_SCOPE = {"Export-ExcelGrids.ps1"}
# The VBA regression harness keeps its own close and release, then waits for the owned process (#604).
HARNESS = ROOT / "ci" / "Run-ExcelVbaTests.ps1"
START = "New-Object -ComObject Excel.Application"


def demo_scripts():
    for path in sorted((ROOT / "ci").glob("*.ps1")) + sorted((ROOT / "tools" / "demobuild").glob("*.ps1")):
        if path.name in OWN_HANDLING | OUT_OF_SCOPE or path in (HELPER, HARNESS):
            continue
        if START in path.read_text(encoding="utf-8"):
            yield path


class OwnedExcelTests(unittest.TestCase):
    def test_helper_stops_only_the_owned_process(self):
        text = HELPER.read_text(encoding="utf-8")
        self.assertIn("GetWindowThreadProcessId", text)
        self.assertIn("Stop-Process -Id $ProcessId", text)
        self.assertEqual(text.count("Stop-Process"), 1)
        self.assertNotIn("Get-Process -Name", text)
        # The workbook close and the quit each sit in their own try, so a failing Close cannot skip Quit.
        self.assertIn("try { $Book.Close($false) } catch", text)
        self.assertIn("try { $Excel.Quit() } catch", text)
        self.assertIn("could not be stopped", text)
        # Messages go to the host: a function that closes Excel must not return them.
        self.assertNotIn("Write-Output", text)

    def test_each_demo_script_uses_the_helper(self):
        scripts = list(demo_scripts())
        self.assertGreaterEqual(len(scripts), 20)
        for path in scripts:
            with self.subTest(script=path.name):
                text = path.read_text(encoding="utf-8")
                self.assertIn("OwnedExcel.ps1')", text)
                starts = text.count(START)
                self.assertEqual(text.count("$excelProcessId = Get-OwnedExcelProcessId $excel"), starts)
                self.assertIn("Close-OwnedExcel -Excel $excel", text)
                self.assertIn(f"-Script '{path.stem}'", text)
                # No bare Quit left behind: every quit goes through the helper.
                self.assertIsNone(re.search(r"\$excel\.Quit\(\)", text))

    def test_the_regression_harness_waits_for_its_owned_excel(self):
        text = HARNESS.read_text(encoding="utf-8")
        self.assertIn("$excelProcessId = Get-OwnedExcelProcessId $excel", text)
        self.assertIn("Close-OwnedExcel -ProcessId $excelProcessId -Script 'Run-ExcelVbaTests'", text)
        self.assertLess(text.index("$excel.Quit()"), text.index("Close-OwnedExcel -ProcessId"))

    def test_helper_is_in_the_workflow_paths(self):
        for name in ("demo-explorer.yml", "demo-shell.yml"):
            with self.subTest(workflow=name):
                text = (ROOT / ".github" / "workflows" / name).read_text(encoding="utf-8")
                self.assertIn('"ci/OwnedExcel.ps1"', text)

    def test_crlf_line_endings(self):
        self.assertIn(b"\r\n", HELPER.read_bytes())
        self.assertNotIn(b"\n", HELPER.read_bytes().replace(b"\r\n", b""))


if __name__ == "__main__":
    unittest.main()
