"""#493: tests of the Excel floor tools, on rows made up here."""
import csv
import os
import shutil
import struct
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import floor_build as B  # noqa: E402
import floor_check as C  # noqa: E402


def bits(x):
    return struct.pack(">d", x).hex().upper()


def row(kind, excel, library, ref, formula="F"):
    return {"kind": kind, "excel_formula": formula, "kstats_call": "K", "reference": repr(ref),
            "observed_excel": "ERROR" if excel is None else bits(excel),
            "observed_kstats": "ERROR" if library is None else bits(library)}


class Build(unittest.TestCase):
    def test_token_keeps_only_exact_fifteen_digit_arguments(self):
        self.assertEqual(B.token("1.5"), "1.5")
        self.assertEqual(B.token("0.0"), "0")
        self.assertEqual(B.token("1e-300"), "1E-300")
        self.assertIsNone(B.token("0.30000000000000004"))
        self.assertIsNone(B.token(repr(1.0 / 3.0)))

    def test_an_argument_over_fifteen_digits_is_passed_exactly(self):
        x = 0.00069951034276006795
        self.assertIsNone(B.token(repr(x)))
        tok = B.exact_token(repr(x))
        self.assertRegex(tok, r"^#X[0-9A-F]{16}$")
        self.assertEqual(struct.unpack(">d", bytes.fromhex(tok[2:]))[0], x)
        rows, skipped = B.points()
        exact = [r for r in rows if "#X" in r[2]]
        self.assertTrue(exact)
        self.assertTrue(all("#X" in r[3] for r in exact))
        self.assertEqual(len({r[1] for r in exact}), skipped["exact_arguments"])

    def test_every_function_is_public_and_its_formulas_use_its_arguments(self):
        with open(os.path.join(os.path.dirname(os.path.dirname(HERE)), "docs",
                               "PUBLIC_API.txt"), encoding="utf-8") as f:
            api = f.read()
        for fn, (arity, truncated, forms) in B.EXCEL.items():
            self.assertIn(f"K_STATS_{fn}(", api, fn)
            self.assertTrue(all(i < arity for i in truncated), fn)
            for form in forms:
                form.format(**{f"a{i}": "1" for i in range(arity)})

    def test_no_formulation_negates_a_power(self):
        # Excel applies a unary minus before ^: -(x)^a raises the negated value.
        import re
        for fn, (_, _, forms) in B.EXCEL.items():
            for form in forms:
                self.assertIsNone(re.search(r"-\([^()]*\)\^", form), (fn, form))

    def test_committed_grid_matches_the_generator(self):
        self.assertEqual(B.main(["--check"]), 0)


class Judge(unittest.TestCase):
    def verdict(self, rows):
        points, blank = C.judge(rows)
        self.assertEqual(blank, 0)
        return points[0]["verdict"]

    def test_inferior_needs_excel_closer_and_the_library_above_the_floor(self):
        ref = 0.25
        self.assertEqual(self.verdict([row("m:L2:X", ref, ref * (1 + 1e-11), ref)]), "inferior")
        self.assertEqual(self.verdict([row("m:L2:X", ref, ref * (1 + 5e-13), ref)]),
                         "not inferior")
        self.assertEqual(self.verdict([row("m:L2:X", ref * (1 + 1e-10), ref * (1 + 1e-11), ref)]),
                         "not inferior")

    def test_the_most_accurate_excel_formulation_is_used(self):
        ref = 0.25
        rows = [row("m:L2:X", ref * (1 + 1e-10), ref * (1 + 1e-11), ref, "A"),
                row("m:L2:X", ref, ref * (1 + 1e-11), ref, "B")]
        points, _ = C.judge(rows)
        self.assertEqual(points[0]["verdict"], "inferior")
        self.assertEqual(points[0]["excel_formula"], "B")

    def test_errors_are_not_comparisons(self):
        self.assertEqual(self.verdict([row("m:L2:X", None, 0.25, 0.25)]), "not compared")
        self.assertEqual(self.verdict([row("m:L2:X", 0.25, None, 0.25)]), "library error")

    def test_discrete_inverse_compares_counts(self):
        kind = "m:L2:Binomial_InverseCumulative"
        self.assertEqual(self.verdict([row(kind, 3.0, 4.0, 3.0)]), "inferior")
        self.assertEqual(self.verdict([row(kind, 3.0, 3.0, 3.0)]), "not inferior")
        self.assertEqual(self.verdict([row(kind, 4.0, 3.0, 3.0)]), "not inferior")

    def test_dispositions_cover_functions_and_points_and_go_stale(self):
        ref = 0.25
        rows = [row("m:L2:A", ref, ref * (1 + 1e-11), ref), row("m:L3:B", ref, ref * (1 + 1e-11), ref),
                row("m:L4:C", ref, ref * (1 + 1e-11), ref), row("m:L5:D", ref, ref, ref)]
        points, _ = C.judge(rows)
        open_, stale = C.dispose(points, {"A": "by design"},
                                 {"m:L3:B": {"issue": "#1"}, "m:L5:D": {"issue": "#1"}})
        self.assertEqual([p["kind"] for p in open_], ["m:L4:C"])
        self.assertEqual(stale, ["m:L5:D"])

    def test_committed_dispositions_name_known_functions(self):
        functions, recorded = C.load_dispositions()
        for fn in functions:
            self.assertIn(fn, B.EXCEL)
        for kind, entry in recorded.items():
            self.assertIn(kind.split(":")[2], B.EXCEL)
            self.assertTrue(entry["issue"].startswith("#"))

    def test_a_blank_excel_observation_is_incomplete_not_an_error(self):
        r = row("m:L2:X", 0.25, 0.25, 0.25)
        r["observed_excel"] = ""
        self.assertEqual(C.judge([r])[1], 1)

    def test_blank_rows_are_counted(self):
        r = row("m:L2:X", 0.25, 0.25, 0.25)
        r["observed_excel"] = r["observed_kstats"] = ""
        self.assertEqual(C.judge([r])[1], 1)


class Summary(unittest.TestCase):
    POINTS = [
        {"function": "Beta_Density", "verdict": "not inferior", "library_rel": 1e-15,
         "excel_rel": 2e-13},
        {"function": "Beta_Survival", "verdict": "inferior", "library_rel": 3e-12,
         "excel_rel": 1e-15},
        {"function": "Beta_Survival", "verdict": "not inferior", "library_rel": 1e-16,
         "excel_rel": 1e-16},
        {"function": "Beta_Survival", "verdict": "not compared"},
        {"function": "Binomial_InverseCumulative", "verdict": "not inferior"},
        {"function": "Normal_Fast", "verdict": "inferior", "library_rel": 1e-6,
         "excel_rel": 1e-16},
    ]

    def rows(self, text):
        return {line.split("|")[1].strip(): [c.strip() for c in line.split("|")[2:-1]]
                for line in text.splitlines() if line.startswith("| ") and "---" not in line}

    def test_one_row_per_family_without_the_excluded_functions(self):
        t = C.summary(self.POINTS, {"Normal_Fast": "by design"}, "g.csv")
        rows = self.rows(t)
        self.assertEqual(rows["Beta"], ["3", "1", "3.0E-12", "2.0E-13", "1", "1", "1", "1"])
        self.assertEqual(rows["Binomial"], ["1", "0", "—", "—", "0", "0", "0", "0"])
        self.assertEqual(rows["**All**"], ["4", "1", "", "", "1", "1", "1", "1"])
        self.assertNotIn("Normal", rows)
        self.assertIn("`Normal_Fast`, by design.", t)
        self.assertTrue(t.startswith(C.SUMMARY_BEGIN) and t.endswith(C.SUMMARY_END))

    def test_splice_replaces_only_the_block_and_needs_the_markers(self):
        page = f"a\n{C.SUMMARY_BEGIN}\nold\n{C.SUMMARY_END}\nb\n"
        self.assertEqual(C.splice(page, "NEW"), "a\nNEW\nb\n")
        with self.assertRaises(ValueError):
            C.splice("a\nb\n", "NEW")

    def test_an_artifact_run_leaves_the_summary_alone(self):
        with tempfile.TemporaryDirectory() as d:
            grid, page = os.path.join(d, "export.csv"), os.path.join(d, "C.md")
            shutil.copy(B.GRID, grid)
            with open(page, "w", encoding="utf-8") as f:
                f.write("no markers here\n")
            C.main(["--grid", grid, "--out", os.path.join(d, "r.json"),
                    "--contributing", page, "--readme", page])
            with open(page, encoding="utf-8") as f:
                self.assertEqual(f.read(), "no markers here\n")
            self.assertTrue(os.path.exists(os.path.join(d, "r.json")))

    def test_committed_summary_is_current(self):
        with open(C.CONTRIBUTING, encoding="utf-8") as f:
            page = f.read()
        with open(B.GRID, encoding="utf-8-sig") as f:
            points, _ = C.judge(list(csv.DictReader(f)))
        functions, _ = C.load_dispositions()
        block = C.summary(points, functions, os.path.basename(B.GRID))
        self.assertEqual(C.splice(page, block), page)

    def test_committed_note_is_current(self):
        with open(C.README, encoding="utf-8") as f:
            page = f.read()
        with open(B.GRID, encoding="utf-8-sig") as f:
            points, _ = C.judge(list(csv.DictReader(f)))
        functions, recorded = C.load_dispositions()
        C.dispose(points, functions, recorded)
        block = C.note(points, functions)
        self.assertEqual(C.splice(page, block, C.NOTE_BEGIN, C.NOTE_END), page)

    def test_note_counts_the_judged_points(self):
        points = [dict(p) for p in self.POINTS]
        for p in points:
            if p["verdict"] == "inferior" and p["function"] == "Beta_Survival":
                p["disposition"] = "issue #9"
        t = C.note(points, {"Normal_Fast": "by design"})
        self.assertIn("**4 points**", t)
        self.assertIn("on 3 functions", t)
        self.assertIn("at **1**, recorded against #9", t)
        self.assertIn("A further 1 points are not compared", t)
        self.assertTrue(t.startswith(C.NOTE_BEGIN) and t.endswith(C.NOTE_END))


if __name__ == "__main__":
    unittest.main()
