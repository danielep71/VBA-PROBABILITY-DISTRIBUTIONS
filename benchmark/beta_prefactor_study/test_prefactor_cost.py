"""#603: tests of the cost measurement: the grid, the exporter's kernels, the report on made-up times."""
import os
import re
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import prefactor_cost as P  # noqa: E402

MODULE = os.path.join(P.STUDY, "M_STATS_PROBDIST_BFV.bas")


def measured(us, shift=0.0):
    """The rows of the first two points of each round, with a time per route and the model's value."""
    out = []
    for row in P.rows():
        r = dict(zip(P.FIELDS, row))
        if r["kernel"] == "empty":
            r.update(us_per_call="0.100", note="ok=1", value="NONE")
        else:
            a, b, x = (P.G.from_bits(r[k]) for k in ("a", "b", "x"))
            if (a, b, x) not in P.points()[:2]:
                continue
            time = us[r["kernel"]] + (shift if r["class"] == "second" else 0.0)
            r.update(us_per_call=repr(time), note="ok=1", value=P.G.bits(P.R.beta_cumulative(x, a, b)))
        out.append(r)
    return out


class Grid(unittest.TestCase):
    def test_the_grid_matches_its_generator(self):
        self.assertTrue(P.same_keys())

    def test_every_point_is_one_the_prefactor_of_175_changed(self):
        for a, b, x in P.points():
            self.assertTrue(a >= 0.5 and b >= 0.5 and a + b < 1000.0 and 0.0 < x < 1.0, (a, b, x))
        self.assertEqual(len(set(P.points())), len(P.points()))

    def test_every_route_is_timed_once_in_each_round(self):
        keys = [r[1:P.KEYS] for r in P.rows()]
        self.assertEqual(len(set(keys)), len(keys))
        self.assertEqual(len(keys), 2 * (1 + 3 * len(P.points())))

    def test_the_exporter_knows_every_route(self):
        with open(MODULE, encoding="latin-1") as f:
            names = set(re.findall(r'"(\w+)"', " ".join(re.findall(r"Case (.*)", f.read()))))
        self.assertLessEqual(set(P.ROUTES) | {"empty"}, names)


class Report(unittest.TestCase):
    def test_the_loop_is_subtracted_and_the_faster_round_is_kept(self):
        found = P.report(measured({"literal": 4.1, "loader": 6.1, "library": 8.1}, shift=1.0))
        self.assertEqual(len(found), 2)
        for p in found:
            self.assertAlmostEqual(p["routes"]["literal"]["us"], 4.0)
            self.assertAlmostEqual(p["routes"]["literal"]["spread"], 0.25)
        self.assertAlmostEqual(P.ratio(found, "loader", "literal")[0], 1.5)

    def test_a_row_without_a_measurement_stops_the_report(self):
        rows = measured({"literal": 4.0, "loader": 6.0, "library": 8.0})
        rows[1]["note"] = ""
        with self.assertRaises(SystemExit):
            P.report(rows)

    def test_two_rounds_with_different_values_stop_the_report(self):
        rows = measured({"literal": 4.0, "loader": 6.0, "library": 8.0})
        rows[1]["value"] = P.G.bits(0.25)
        with self.assertRaises(SystemExit):
            P.report(rows)


if __name__ == "__main__":
    unittest.main()
