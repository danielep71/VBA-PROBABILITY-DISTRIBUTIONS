"""Checks for the delivered demo workbook against its evidence (#262)."""
import hashlib
import json
from pathlib import Path
import re
import sys
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools" / "demobuild"))

import check_delivery  # noqa: E402

WORKFLOW = ROOT / ".github" / "workflows" / "demo-explorer.yml"
PACKAGE_TEST = ROOT / "ci" / "Test-DemoPackage.ps1"
PROTECTION_UI = ROOT / "ci/Test-ProtectionUI.ps1"
HANDLER_ERRORS = ROOT / "ci/Test-HandlerErrors.ps1"
EXPLORER_UI = ROOT / "ci/Test-ExplorerUI.ps1"
EVOLVE_HOME = ROOT / "tools" / "demobuild" / "Evolve-Home.ps1"
CLEAR = ROOT / "tools" / "demobuild" / "Clear-PackageMetadata.ps1"
DESKTOP = ROOT / "tools" / "demobuild" / "Record-DesktopAcceptance.ps1"
PROTECT = ROOT / "tools" / "demobuild" / "Protect-Package.ps1"

CLEAN_CORE = ('<cp:coreProperties xmlns:cp="c" xmlns:dc="d"><dc:creator></dc:creator>'
              '<cp:lastModifiedBy></cp:lastModifiedBy></cp:coreProperties>')
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
LOCK = '<workbookProtection lockStructure="1"/>'


def book_xml(lock=LOCK):
    return (f'<workbook xmlns="{MAIN}" xmlns:r="{REL}"><workbookPr codeName="ThisWorkbook"/>{lock}'
            '<sheets><sheet name="Home" sheetId="1" r:id="rId1"/><sheet name="Tails" sheetId="2" r:id="rId2"/>'
            '</sheets></workbook>')


CLEAN_BOOK = book_xml()
GUARD = '<sheetProtection sheet="1" objects="1" scenarios="1"/>'
STYLES = (f'<styleSheet xmlns="{MAIN}"><cellXfs count="2"><xf/><xf applyProtection="1">'
          '<protection locked="0"/></xf></cellXfs></styleSheet>')


def sheet_xml(cells=("D6", "D7", "D8"), guard=GUARD, locked="E1"):
    data = "".join(f'<c r="{ref}" s="1"/>' for ref in cells) + f'<c r="{locked}"/>'
    return f'<worksheet xmlns="{MAIN}"><sheetData><row r="1">{data}</row></sheetData>{guard}</worksheet>'


def make_package(directory, core=CLEAN_CORE, book=CLEAN_BOOK, extra=None):
    path = directory / check_delivery.WORKBOOK
    with zipfile.ZipFile(path, "w") as package:
        package.writestr("[Content_Types].xml", "<Types/>")
        package.writestr("docProps/core.xml", core)
        package.writestr("xl/workbook.xml", book)
        package.writestr("xl/_rels/workbook.xml.rels",
                         '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
                         '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>'
                         '<Relationship Id="rId3" Target="styles.xml"/></Relationships>')
        package.writestr("xl/vbaProject.bin", b"C:\\Windows\\System32\\stdole2.tlb")
        parts = {"xl/styles.xml": STYLES, "xl/worksheets/sheet1.xml": sheet_xml(cells=()),
                 "xl/worksheets/sheet2.xml": sheet_xml()}
        parts.update(extra or {})
        for name, data in parts.items():
            package.writestr(name, data)
    (directory / "tails-plan.json").write_text(json.dumps({"sheet": "Tails", "layout": {"inputs": "D6:D8"}}),
                                               encoding="utf-8")
    return hashlib.sha256(path.read_bytes()).hexdigest().upper()


def write_reports(directory, digest, **changes):
    for name in check_delivery.REPORTS:
        report = {"status": "PASS", "sha256": digest, "excel_version": "16.0", "excel_build": 20808}
        if name == "excel-open-report.json":
            report.update(original_unchanged="PASS", excel_architecture="x64")
        report.update(changes.get(name, {}))
        (directory / name).write_text(json.dumps(report), encoding="utf-8")
    (directory / "manifest.json").write_text(json.dumps({"commit": "a" * 40}), encoding="utf-8")


class DeliveryTests(unittest.TestCase):
    def run_check(self, **package):
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            digest = make_package(directory, **{k: v for k, v in package.items() if k != "reports"})
            write_reports(directory, digest, **package.get("reports", {}))
            return check_delivery.check(directory)

    def test_clean_package_passes(self):
        record, failures = self.run_check()
        self.assertEqual(failures, [])
        self.assertEqual(record["status"], "PASS")
        self.assertEqual(record["source_commit"], "a" * 40)
        self.assertEqual(record["excel_architecture"], "x64")
        self.assertEqual(record["excel"], [{"version": "16.0", "build": "20808"}])

    def test_report_naming_another_file_fails(self):
        _, failures = self.run_check(reports={"tails-report.json": {"sha256": "0" * 64}})
        self.assertTrue(any("tails-report.json names" in f for f in failures))

    def test_failed_report_fails(self):
        _, failures = self.run_check(reports={"risk-report.json": {"status": "FAIL"}})
        self.assertIn("risk-report.json is FAIL", failures)

    def test_save_test_on_the_delivered_file_fails(self):
        _, failures = self.run_check(reports={"excel-open-report.json": {"original_unchanged": None}})
        self.assertTrue(any("unchanged by the save test" in f for f in failures))

    def test_different_excel_builds_fail(self):
        _, failures = self.run_check(reports={"risk-report.json": {"excel_build": 1}})
        self.assertTrue(any("different Excel builds" in f for f in failures))

    def test_absolute_path_fails(self):
        book = ('<workbook><x15ac:absPath xmlns:x15ac="a" url="C:\\actions-runner\\_work\\demo\\"/></workbook>')
        _, failures = self.run_check(book=book)
        self.assertIn("absolute path element in xl/workbook.xml", failures)
        self.assertIn("machine path in xl/workbook.xml", failures)

    def test_author_and_last_editor_fail(self):
        core = ('<cp:coreProperties xmlns:cp="c" xmlns:dc="d"><dc:creator>Someone</dc:creator>'
                '<cp:lastModifiedBy>Someone</cp:lastModifiedBy></cp:coreProperties>')
        _, failures = self.run_check(core=core)
        self.assertIn("docProps/core.xml dc:creator is set", failures)
        self.assertIn("docProps/core.xml cp:lastModifiedBy is set", failures)

    def test_external_content_fails(self):
        _, failures = self.run_check(extra={
            "xl/externalLinks/externalLink1.xml": "<externalLink/>",
            "xl/connections.xml": "<connections/>",
            "xl/worksheets/_rels/sheet1.xml.rels":
                '<Relationships><Relationship Target="https://example.com" TargetMode="External"/></Relationships>',
        })
        self.assertIn("external content part: xl/externalLinks/externalLink1.xml", failures)
        self.assertIn("external content part: xl/connections.xml", failures)
        self.assertIn("external relationship in xl/worksheets/_rels/sheet1.xml.rels", failures)

    def test_user_path_in_vba_project_fails(self):
        _, failures = self.run_check(extra={"xl/vbaProject.bin": b"C:\\Users\\someone\\lib.tlb"})
        self.assertIn("user path in xl/vbaProject.bin", failures)

    def test_unprotected_sheet_fails(self):
        _, failures = self.run_check(extra={"xl/worksheets/sheet2.xml": sheet_xml(guard="")})
        self.assertIn("Tails: the sheet is not protected", failures)

    def test_sheet_protection_without_objects_fails(self):
        guard = '<sheetProtection sheet="1" scenarios="1"/>'
        _, failures = self.run_check(extra={"xl/worksheets/sheet1.xml": sheet_xml(cells=(), guard=guard)})
        self.assertIn("Home: sheetProtection objects is not set", failures)

    def test_password_fails(self):
        guard = '<sheetProtection password="CC3D" sheet="1" objects="1" scenarios="1"/>'
        _, failures = self.run_check(extra={"xl/worksheets/sheet2.xml": sheet_xml(guard=guard)},
                                     book=book_xml('<workbookProtection workbookPassword="CC3D" lockStructure="1"/>'))
        self.assertIn("Tails: the sheet protection has a password", failures)
        self.assertIn("the workbook protection has a password", failures)

    def test_unlocked_structure_fails(self):
        _, failures = self.run_check(book=book_xml(lock=""))
        self.assertIn("the workbook structure is not protected", failures)

    def test_unlocked_cell_outside_the_plan_fails(self):
        _, failures = self.run_check(extra={"xl/worksheets/sheet2.xml": sheet_xml(cells=("D6", "D7", "D8", "F9")),
                                            "xl/worksheets/sheet1.xml": sheet_xml(cells=("C5",))})
        self.assertIn("Tails: 1 unlocked cell(s) outside the plan inputs", failures)
        self.assertIn("Home: 1 unlocked cell(s) outside the plan inputs", failures)

    def test_locked_plan_input_fails(self):
        _, failures = self.run_check(extra={"xl/worksheets/sheet2.xml": sheet_xml(cells=("D6", "D7"))})
        self.assertIn("Tails: 1 plan input cell(s) are locked", failures)

    def test_cells_of(self):
        self.assertEqual(check_delivery.cells_of("$D$6:D8"), {(6, 4), (7, 4), (8, 4)})
        self.assertEqual(check_delivery.cells_of("AA1"), {(1, 27)})

    def test_missing_report_fails(self):
        with tempfile.TemporaryDirectory() as temp:
            directory = Path(temp)
            write_reports(directory, make_package(directory))
            (directory / "udf-registration-report.json").unlink()
            _, failures = check_delivery.check(directory)
        self.assertIn("udf-registration-report.json is missing", failures)


class WiringTests(unittest.TestCase):
    def test_protection_is_the_last_build_step(self):
        text = WORKFLOW.read_text(encoding="utf-8")
        protect = text.index("tools\\demobuild\\Protect-Package.ps1")
        self.assertGreater(protect, text.index("Evolve-Home.ps1"))
        self.assertLess(protect, text.index("Clear-PackageMetadata.ps1"))
        self.assertLess(protect, text.index("ci\\Test-UdfRegistration.ps1"))

    def test_protection_follows_the_plans_without_a_password(self):
        text = PROTECT.read_text(encoding="utf-8")
        self.assertIn("'*-plan.json'", text)
        self.assertIn("$sheet.Cells.Locked = $true", text)
        self.assertIn("$sheet.Range($range).Locked = $false", text)
        self.assertIn("$sheet.Protect($missing, $true, $true, $true, $false)", text)
        self.assertIn("$book.Protect($missing, $true, $false)", text)
        self.assertNotIn("Password", text.replace("Protect(Password", ""))

    def test_the_package_test_exempts_no_sheet(self):
        text = PACKAGE_TEST.read_text(encoding="utf-8")
        self.assertNotIn("'shExplorer', 'shProbability'", text)
        for field in ("saved_protection", "macro_enabled_protection", "protection_after_save"):
            self.assertIn(f"$report.{field} = 'PASS'", text)
        self.assertIn("$sheet.ProtectionMode", text)

    def test_the_package_test_reopens_the_saved_file_with_macros(self):
        text = PACKAGE_TEST.read_text(encoding="utf-8")
        self.assertIn("$report.reopen_macro_enabled = 'PASS'", text)
        self.assertLess(text.index("$report.protection_after_save"), text.index("$report.reopen_macro_enabled"))

    def test_the_refusal_test_covers_every_thematic_sheet(self):
        # #600 part 2: the saved protection with macros disabled, then the native interface with macros on.
        text = PROTECTION_UI.read_text(encoding="utf-8")
        workflow = WORKFLOW.read_text(encoding="utf-8")
        self.assertIn("ci\\Test-ProtectionUI.ps1 -PackageDirectory test-results\\demo", workflow)
        self.assertIn('"ci/Test-ProtectionUI.ps1"', workflow)
        self.assertGreater(workflow.index("ci\\Test-ProtectionUI.ps1"), workflow.index("tools\\demobuild\\Protect-Package.ps1"))
        self.assertIn("if ($plans.Count -ne 8)", text)
        self.assertIn("$excel.AutomationSecurity = 3", text)
        self.assertIn("$excel.AutomationSecurity = 1", text)
        for action in ("$cell.Value2 = 0.0", "$cell.Formula2 = '=1'", "$cell.ClearContents()", "$cell.Delete(-4162)",
                       "$entry.Copy($cell)", "$entry.Copy($child)"):
            self.assertIn(action, text)
        for field in ("saved_protection_refusals", "native_refusals", "spill_under_protection"):
            self.assertIn(f"$report.{field}", text)
        # Keys go to the owned grid window only, and the test changes no protection.
        self.assertIn("'EXCEL7'", text)
        for banned in ("SendKeys", "SendInput", "keybd_event", "Unprotect", ".Locked = $false", "Workbooks.Open($path, 0, $false)"):
            self.assertNotIn(banned, text)

    def test_the_handler_error_test_injects_validation_chart_and_formatting_failures(self):
        text = HANDLER_ERRORS.read_text(encoding="utf-8")
        for name in ("error_in_chart", "error_in_validation", "error_in_formatting"):
            self.assertIn(f"@('{name}'", text)
        self.assertIn("was left unprotected after", text)
        self.assertIn("$sheet.ProtectionMode", text)

    def test_every_reset_leaves_its_sheet_protected(self):
        text = EXPLORER_UI.read_text(encoding="utf-8")
        self.assertIn("$target.ProtectContents -and $target.ProtectionMode", text)
        self.assertIn("$sheet.ProtectContents -and $sheet.ProtectionMode", text)

    def test_workflow_runs_the_check_on_the_uploaded_evidence(self):
        text = WORKFLOW.read_text(encoding="utf-8")
        self.assertIn("python tools/demobuild/check_delivery.py test-results/demo", text)
        self.assertGreater(text.index("check_delivery.py"), text.index("print-pages:"))
        upload = text.index("name: delivery-check", text.index("check_delivery.py"))
        self.assertIn("if: always()", text[text.index("check_delivery.py"):upload])

    def test_save_checks_run_on_a_copy(self):
        text = PACKAGE_TEST.read_text(encoding="utf-8")
        self.assertNotIn("Workbooks.Open($path", text)
        self.assertNotIn("Copy-Item -LiteralPath $path -Destination (Join-Path", text)
        self.assertIn("$report.original_unchanged = 'PASS'", text)

    def test_metadata_is_cleared_after_the_build_and_before_every_check(self):
        text = WORKFLOW.read_text(encoding="utf-8")
        clear = text.index("Clear-PackageMetadata.ps1")
        self.assertGreater(clear, text.index("Evolve-Home.ps1"))
        self.assertLess(clear, text.index("ci\\Test-UdfRegistration.ps1"))
        # A privacy flag in the workbook makes Excel ask on every save, which blocks the native save check.
        self.assertNotIn("RemovePersonalInformation", EVOLVE_HOME.read_text(encoding="utf-8"))

    def test_cleanup_patterns_remove_the_folder_and_the_names(self):
        script = CLEAR.read_text(encoding="utf-8")
        patterns = dict(re.findall(r"^\$(absPath|creator|lastEditor|lastPrinted) = '([^']*)'$", script, re.M))
        self.assertEqual(set(patterns), {"absPath", "creator", "lastEditor", "lastPrinted"})
        book = ('<workbook><workbookPr codeName="ThisWorkbook"/><mc:AlternateContent xmlns:mc="m">'
                '<mc:Choice Requires="x15"><x15ac:absPath url="C:\\actions-runner\\_work\\demo\\" '
                'xmlns:x15ac="a"/></mc:Choice></mc:AlternateContent><bookViews/></workbook>')
        clean = re.sub(patterns["absPath"], "", book)
        self.assertEqual(clean, '<workbook><workbookPr codeName="ThisWorkbook"/><bookViews/></workbook>')
        core = ("<dc:creator>Last, First</dc:creator><cp:lastModifiedBy>First Last</cp:lastModifiedBy>"
                "<cp:lastPrinted>2026-12-14T16:20:06Z</cp:lastPrinted><dcterms:created>x</dcterms:created>")
        core = re.sub(patterns["creator"], "<dc:creator></dc:creator>", core)
        core = re.sub(patterns["lastEditor"], "<cp:lastModifiedBy></cp:lastModifiedBy>", core)
        core = re.sub(patterns["lastPrinted"], "", core)
        self.assertEqual(core, "<dc:creator></dc:creator><cp:lastModifiedBy></cp:lastModifiedBy>"
                               "<dcterms:created>x</dcterms:created>")

class DesktopPassTests(unittest.TestCase):
    """The guided desktop pass asks for what the runner cannot do (#262)."""

    def test_every_manual_check_is_asked(self):
        ids = re.findall(r"@\{id = '([a-z_]+)'", DESKTOP.read_text(encoding="utf-8"))
        self.assertEqual(ids, ["open", "ribbon_goto", "ribbon_recalculate", "ribbon_navigation_bar",
                               "ribbon_reset", "bar_clicks", "home_links", "visual", "ribbon_single",
                               "isolation_click", "protection_explorer", "protection_probabilities",
                               "protection_parameters", "protection_comparison", "protection_tails",
                               "protection_discrete", "protection_risk", "protection_diagnostics",
                               "python_fallback", "template_look"])

    def test_the_desktop_record_names_its_environment(self):
        text = DESKTOP.read_text(encoding="utf-8")
        for field in ("recorded_date", "workflow_run", "source_commit", "workbook_sha256",
                      "excel_version", "excel_platform", "os", "artifact"):
            self.assertIn(f"    {field} = ", text)

    def test_a_check_not_done_is_never_a_pass(self):
        text = DESKTOP.read_text(encoding="utf-8")
        self.assertIn("$entry.result = 'SKIPPED'", text)
        self.assertIn("$status = 'PASS_WITH_SKIPS'", text)
        self.assertIn("if ($failed -gt 0 -or -not $unchanged) { $status = 'FAIL' }", text)
        self.assertNotIn("Save()", text)


if __name__ == "__main__":
    unittest.main()
