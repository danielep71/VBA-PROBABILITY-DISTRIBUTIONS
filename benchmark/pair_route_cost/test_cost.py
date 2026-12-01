"""Tests of the pair route cost study: the grid, and the exporter's knowledge of it."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import analyze as A  # noqa: E402
import build_grid as G  # noqa: E402

MODULE = os.path.join(HERE, "M_STATS_PROBDIST_PRC.bas")
SOURCES = os.path.join(os.path.dirname(os.path.dirname(HERE)), "src", "modules")


def module_text():
    with open(MODULE, "rb") as f:
        return f.read().decode("latin-1")


class Grid(unittest.TestCase):
    def test_the_committed_grid_matches_its_generator(self):
        self.assertEqual(G.main(["--check"]), 0)

    def test_every_row_has_ten_fields_and_a_known_class(self):
        for row in G.rows():
            self.assertEqual(len(row), len(G.FIELDS))
            self.assertIn(row[1], ("ctl", "#498", "#501", "#496", "#504", "#365", "#495"))

    def test_no_point_is_listed_twice_in_a_class(self):
        seen = [(c, f, a) for c, f, a in G.POINTS]
        self.assertEqual(len(seen), len(set(seen)))


def measured(times):
    """Rows of the grid with the given microseconds, the Empty row first."""
    out = [dict(zip(G.FIELDS, row)) for row in G.rows()[:len(times)]]
    for row, us in zip(out, times):
        row.update(calls="1024", us_per_call=repr(us), note="ok=1")
    return out


class Analysis(unittest.TestCase):
    def test_the_timing_loop_is_subtracted_and_the_ratio_is_after_over_before(self):
        result = A.compare(measured([0.5, 4.5, 10.5]), measured([1.0, 9.0, 11.0]))
        first, second = result["points"]
        self.assertEqual((first["before_us"], first["after_us"], first["ratio"]), (4.0, 8.0, 2.0))
        self.assertEqual(second["ratio"], 1.0)
        self.assertEqual(result["classes"]["ctl"]["ratio"], [1.0, 2.0])

    def test_a_row_without_a_measurement_stops_the_analysis(self):
        rows = measured([0.5, 4.5])
        rows[1]["note"] = "ok=0"
        with self.assertRaises(SystemExit):
            A.net(rows)

    def test_two_exports_of_different_rows_are_not_compared(self):
        other = measured([0.5, 4.5])
        other[1]["arg1"] = "9"
        with self.assertRaises(SystemExit):
            A.compare(measured([0.5, 4.5]), other)

    def test_the_committed_result_follows_the_two_exports(self):
        self.assertEqual(A.main(["--check"]), 0)
        self.assertEqual([r[k] for r in A.read(A.BEFORE) for k in A.KEYS],
                         [r[k] for r in A.read(A.AFTER) for k in A.KEYS])


class Exporter(unittest.TestCase):
    def test_the_module_knows_every_function_of_the_grid(self):
        text = module_text()
        names = set(re.findall(r'Case "(\w+)"', text))
        self.assertEqual({fn for _, fn, _ in G.POINTS} - names, set())

    def test_each_function_is_called_with_as_many_arguments_as_the_grid_gives(self):
        text = module_text()
        calls = dict(re.findall(r"Value = K_STATS_(\w+)\(([^)]*)\)", text))
        for _, fn, args in G.POINTS:
            if fn == "Empty":
                continue
            self.assertEqual(len(calls[fn].split(",")), len(args), fn)

    def test_every_function_called_is_public_in_the_source(self):
        source = ""
        for name in os.listdir(SOURCES):
            with open(os.path.join(SOURCES, name), "rb") as f:
                source += f.read().decode("latin-1")
        for fn in re.findall(r"Value = (K_STATS_\w+)\(", module_text()):
            self.assertIn(f"Public Function {fn}(", source, fn)

    def test_the_module_is_stored_with_crlf_line_ends(self):
        with open(MODULE, "rb") as f:
            raw = f.read()
        self.assertEqual(raw.count(b"\n"), raw.count(b"\r\n"))


if __name__ == "__main__":
    unittest.main()
