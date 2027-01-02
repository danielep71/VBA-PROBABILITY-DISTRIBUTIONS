"""#626: tests of the model, the grids, the registered choice and the judge, on figures made up here."""
import contextlib
import copy
import io
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import bf_grids as G  # noqa: E402
import bf_model as M  # noqa: E402
import bf_study as S  # noqa: E402
import mpmath as mp  # noqa: E402


def error(name, which, x, a, b):
    with mp.workdps(40):
        return float(abs(mp.mpf(M.tail(name, which, x, a, b)) / G.reference(which, x, a, b) - 1))


class Model(unittest.TestCase):
    def test_the_fraction_against_a_closed_form(self):
        # I_x(a, 1) = x^a, where the fraction ends after its first step
        for a, x in ((5.0, 0.3), (40.0, 0.9), (700.0, 0.99)):
            self.assertLess(abs(M.variant("both", x, 1.0 - x, a, 1.0) / float(mp.mpf(x) ** a) - 1), 3e-14)

    def test_each_part_corrects_its_own_loss(self):
        # next to the change of orientation the fraction loses; in the tail the factor does
        seam = ("S", 0.10737504133764049, 10255.645455483831, 85264.09230019702)
        self.assertGreater(error("factor", *seam), 1e-13)
        self.assertLess(error("fraction", *seam), 1e-14)
        tail = ("C", 0.11428, 1405.0, 8594.0)
        self.assertGreater(error("fraction", *tail), 1e-13)
        self.assertLess(error("factor", *tail), 1e-14)
        for point in (seam, tail):
            self.assertLess(error("both", *point), 1e-14)

    def test_the_additional_regression_points(self):
        points = G.regression()
        self.assertEqual(len(points), 30)
        over = [p for p in points if error("old", *p[:4]) > S.GUARANTEE]
        self.assertEqual(len(over), 10)
        self.assertLess(max(error("both", *p[:4]) for p in points), S.CHOICE)
        with mp.workdps(40):
            for which, x, a, b, stored in points:
                self.assertLess(abs(G.reference(which, x, a, b) / mp.mpf(stored) - 1), mp.mpf(10) ** -33)

    def test_where_a_part_declines(self):
        self.assertIsNone(M.careful_factor(1e-300, 1.0, 2.0, 3.0))
        self.assertIsNone(M.variant("both", 0.2, 0.8, 0.25, 7.0))


class Grids(unittest.TestCase):
    def test_the_grids_match_their_generators_and_the_holdout_is_fresh(self):
        self.assertEqual(G.main(["--check"]), 0)
        self.assertEqual(G.overlap(), [])

    def test_no_holdout_point_is_a_calibration_point(self):
        chosen = {(x, a, b) for _, _, x, a, b in G.variant_points()}
        for _, fn, args in G.holdout_design():
            if fn.startswith("Beta_") and "Inverse" not in fn:
                self.assertNotIn(args, chosen)


def point(cls="cal", tail="C", a=50.0, b=70.0, x=0.4, log=10.0, value=0.5, **errors):
    e = dict.fromkeys(("library",) + G.KERNELS, 1e-15)
    e.update(errors)
    return {"id": "v", "class": cls, "tail": tail, "a": a, "b": b, "x": x, "log": log,
            "error": e, "value": value}


def kernel_times(**us):
    base = {"old": 10.0, "fraction": 12.0, "factor": 14.0, "both": 15.0, "lentz": 15.5, "pair": 60.0}
    base.update(us)
    rows = [{"point_id": k, "class": "ordinary", "tail": "C", "a": "1", "b": "2", "x": "3", "kernel": k}
            for k in base]
    return rows, base


class Choice(unittest.TestCase):
    def choose(self, points, **us):
        return S.select(points, *kernel_times(**us))[:3]

    def test_the_log_threshold_is_the_largest_that_holds(self):
        points = [point(log=30.0), point(log=90.0, both=4e-14), point(log=120.0, both=6e-14)]
        self.assertEqual(self.choose(points)[1], 100.0)
        points.append(point(log=70.0, both=5.1e-14))
        self.assertEqual(self.choose(points)[1], 60.0)

    def test_the_size_threshold(self):
        points = [point(a=20.0, b=30.0), point(a=200.0, b=300.0, old=6e-14)]
        self.assertEqual(self.choose(points)[2], 300.0)
        self.assertEqual(self.choose(points, both=10.5)[2], 0.0)
        self.assertEqual(self.choose([point(a=20.0, b=30.0, old=6e-14)])[2], 0.0)

    def test_the_form_of_the_fraction(self):
        self.assertEqual(self.choose([point()])[0], "both")
        self.assertEqual(self.choose([point()], lentz=12.0)[0], "lentz")
        self.assertEqual(self.choose([point(lentz=9e-15)], lentz=12.0)[0], "both")


def case():
    verdict = {"verdict": "not inferior", "library_rel": 2e-15, "excel_rel": 1e-15, "kstats_call": "K"}
    holdout = {f"{c}:P1:F": dict(verdict) for c in ("bt", "fd", "st", "bn", "nb", "in")}
    elsewhere = {"floor grid": {"m:1:F": dict(verdict)}}
    cost = {"b1": 10.0, "b2": 100.0, "b3": 50.0}
    classes = {"b1": "ordinary", "b2": "far", "b3": "inverse"}
    before = {"holdout": copy.deepcopy(holdout), "elsewhere": copy.deepcopy(elsewhere), "cost_us": dict(cost)}
    points = [point("adj", x=0.4, value=0.5), point("adj", x=0.5, value=0.6),
              point("adj", "S", x=0.4, value=0.5), point("adj", "S", x=0.5, value=0.4)]
    return points, holdout, elsewhere, cost, classes, before


class Judge(unittest.TestCase):
    def rules(self, change):
        data = case()
        change(*data)
        return sorted({text.split()[0] for text in S.judge(*data)[0]})

    def test_accepted_when_every_rule_holds(self):
        self.assertEqual(self.rules(lambda *d: None), [])

    def test_each_rule_fails_alone(self):
        def put(target, **values):
            return lambda *d: target(d).update(values)
        self.assertEqual(self.rules(put(lambda d: d[0][0]["error"], library=1.1e-13)), ["B1"])
        self.assertEqual(self.rules(put(lambda d: d[0][0]["error"], library=None)), ["B1"])
        self.assertEqual(self.rules(put(lambda d: d[1]["bt:P1:F"], library_rel=1.1e-13)), ["B1"])
        self.assertEqual(self.rules(put(lambda d: d[1]["fd:P1:F"], library_rel=4e-14)), ["B2"])
        self.assertEqual(self.rules(put(lambda d: d[1]["in:P1:F"], library_rel=4e-14, verdict="inferior")), ["B3"])
        self.assertEqual(self.rules(put(lambda d: d[1]["in:P1:F"], verdict="library error")), ["B3"])
        self.assertEqual(self.rules(put(lambda d: d[0][1], value=0.49, x=0.45)), ["B4"])
        self.assertEqual(self.rules(put(lambda d: d[0][2], value=0.5 + 1e-14)), ["B4"])
        self.assertEqual(self.rules(put(lambda d: d[2]["floor grid"]["m:1:F"], library_rel=2e-13)), ["B5"])
        self.assertEqual(self.rules(put(lambda d: d[3], b1=14.0)), ["B6"])
        self.assertEqual(self.rules(put(lambda d: d[3], b2=251.0)), ["B6"])
        self.assertEqual(self.rules(put(lambda d: d[3], b3=64.0)), ["B6"])

    def test_an_exception_covers_its_own_figures_only(self):
        with open(S.DECISION, encoding="utf-8") as f:
            decision = json.load(f)
        named = [e["finding"] for e in decision["exceptions"]]
        self.assertEqual([e["rule"] for e in decision["exceptions"]], ["B5", "B6"])
        self.assertEqual(S.decide(named, decision), ([], []))
        worse = [named[0].replace("1.0700705163706856e-13", "1.08e-13"), named[1]]
        self.assertEqual(S.decide(worse, decision), ([worse[0]], [named[0]]))
        self.assertEqual(S.decide(named + ["B1 x"], decision), (["B1 x"], []))
        self.assertEqual(S.decide(named[:1], decision), ([], [named[1]]))

    def test_the_second_wave_is_judged_as_recorded(self):
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            self.assertEqual(S.check(), 0)
        text = out.getvalue()
        self.assertIn("REJECTED by the registered rules: 2 finding(s)", text)
        self.assertIn("ACCEPTED WITH DOCUMENTED EXCEPTIONS: 2", text)
        self.assertIn("neighbours in the wrong order: 6 (before 20); 6 of them", text)

    def test_neighbours_in_the_wrong_order(self):
        points = [point("adj", x=x, value=v) for x, v in ((0.1, 0.5), (0.2, 0.4), (0.3, 0.6))]
        self.assertEqual([q[2:] for q in S.inversions(points)], [(0.5, 0.4)])
        points = [point("adj", "S", x=x, value=v) for x, v in ((0.1, 0.5), (0.2, 0.4), (0.3, 0.4))]
        self.assertEqual(S.inversions(points), [])


if __name__ == "__main__":
    unittest.main()
