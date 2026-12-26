"""The demo workbook's VBA leaves Excel's state as it found it, also on error (#482).

Excel's events are application-wide: a routine that turns them off and fails
before turning them back on leaves every open workbook without events. These
static checks read every routine of src/workbook/*.bas.

Every sheet is protected with one policy, applied by
M_STATS_PROBDIST_PROTECTION (#600): no other module calls Excel's Protect,
and Workbook_Open restores the user-interface-only mode before any sheet's
open handler writes to its sheet.
"""
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "src" / "workbook"
ROUTINE = re.compile(r"^(?:Public|Private) (?:Sub|Function) (\w+)\(.*?^End (?:Sub|Function)$", re.S | re.M)


def code_lines(body: str) -> list[str]:
    """The lines of a routine without its comments."""
    return [line for line in body.splitlines() if line.strip() and not line.strip().startswith("'")]


def first(lines: list[str], pattern: str) -> int | None:
    for index, line in enumerate(lines):
        if re.search(pattern, line):
            return index
    return None


def routines():
    for path in sorted(WORKBOOK.glob("*.bas")):
        text = path.read_text(encoding="latin-1").replace("\r\n", "\n")
        for match in ROUTINE.finditer(text):
            yield path.name, match.group(1), code_lines(match.group(0))


class HandlerStateTests(unittest.TestCase):
    def test_the_events_state_is_saved_before_the_error_handler_is_set(self):
        checked = 0
        for module, name, lines in routines():
            restore = first(lines, r"Application\.EnableEvents = SavedEvents")
            handler = first(lines, r"On Error GoTo \w+")
            if restore is None or handler is None:
                continue
            save = first(lines, r"SavedEvents = Application\.EnableEvents")
            with self.subTest(routine=f"{module}:{name}"):
                self.assertIsNotNone(save)
                self.assertLess(save, handler, "the handler would restore a state that was never saved")
            checked += 1
        self.assertGreaterEqual(checked, 20)

    def test_no_routine_forces_events_on(self):
        for module, name, lines in routines():
            with self.subTest(routine=f"{module}:{name}"):
                self.assertIsNone(first(lines, r"Application\.EnableEvents = True"))

    def test_a_routine_that_unprotects_a_sheet_protects_it_again_on_error(self):
        checked = 0
        for module, name, lines in routines():
            unprotect = first(lines, r"\.Unprotect\b")
            if unprotect is None or name.startswith("NavigationBar") or module == "M_STATS_PROBDIST_DEMO.bas":
                continue
            with self.subTest(routine=f"{module}:{name}"):
                handler = first(lines, r"On Error GoTo (\w+)")
                self.assertIsNotNone(handler, "no error handler around the unprotected sheet")
                label = re.search(r"On Error GoTo (\w+)", lines[handler]).group(1)
                start = first(lines, rf"^{label}:")
                self.assertIsNotNone(start)
                self.assertIsNotNone(first(lines[start:], r"\bProtectDemoSheet Sheet\b"),
                                     "the error path leaves the sheet unprotected")
                # Nothing that can fail runs between the unprotect and the handler.
                self.assertLessEqual(handler, unprotect + 1)
            checked += 1
        self.assertGreaterEqual(checked, 13)


class ProtectionPolicyTests(unittest.TestCase):
    MODULE = (WORKBOOK / "M_STATS_PROBDIST_PROTECTION.bas").read_text(encoding="latin-1")

    def test_only_the_policy_module_calls_protect(self):
        for module, name, lines in routines():
            if module == "M_STATS_PROBDIST_PROTECTION.bas":
                continue
            with self.subTest(routine=f"{module}:{name}"):
                self.assertIsNone(first(lines, r"\.Protect\b"), "a sheet is protected outside the policy")

    def test_the_policy(self):
        self.assertIn("Sheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True",
                      self.MODULE)
        self.assertIn("Sheet.EnableSelection = xlNoRestrictions", self.MODULE)
        self.assertNotIn("Password", self.MODULE)
        self.assertIn("If Not Sheet.Parent Is ThisWorkbook Then", self.MODULE)
        self.assertNotIn("ActiveWorkbook", self.MODULE)

    def test_restoring_protects_only_protected_sheets_and_keeps_saved(self):
        body = next(lines for module, name, lines in routines()
                    if module == "M_STATS_PROBDIST_PROTECTION.bas" and name == "RestoreDemoProtection")
        guard = first(body, r"If Sheet\.ProtectContents Then")
        self.assertIsNotNone(guard)
        self.assertGreater(first(body, r"ProtectDemoSheet Sheet"), guard)
        self.assertLess(first(body, r"WasSaved = ThisWorkbook\.Saved"), first(body, r"On Error GoTo Failed"))
        self.assertEqual(sum("ThisWorkbook.Saved = WasSaved" in line for line in body), 2)

    def test_workbook_open_restores_protection_before_any_sheet_handler(self):
        text = (WORKBOOK / "ThisWorkbook.cls").read_text(encoding="latin-1")
        body = text.split("Private Sub Workbook_Open()", 1)[1].split("End Sub", 1)[0]
        calls = [line.strip() for line in body.splitlines() if line.strip() and not line.strip().startswith("'")]
        self.assertEqual(calls[0], "M_STATS_PROBDIST_PROTECTION.DemoProtectionOpened")
        self.assertTrue(all(call.endswith("Opened") or "Register" in call for call in calls[1:]))


if __name__ == "__main__":
    unittest.main()
