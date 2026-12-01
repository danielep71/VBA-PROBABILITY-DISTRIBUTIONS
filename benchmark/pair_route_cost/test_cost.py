"""Tests of the pair route cost study: the grid, and the exporter's knowledge of it."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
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
