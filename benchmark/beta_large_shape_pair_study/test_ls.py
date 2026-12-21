"""#495: tests of the large-shape pair model, of its reference and of the study's rules, on
verdicts made up here."""
import os
import sys
import unittest

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import ls_model as LS  # noqa: E402
import ls_reference as R  # noqa: E402
import ls_study as S  # noqa: E402

P = S.P


def ref(fn, args):
    with mp.workdps(60):
        return S.REFERENCE[fn](*[mp.mpf(a) for a in args])


def verdict(kind, state="not inferior", library=1e-15, excel=1e-16):
    return {"kind": kind, "verdict": state, "library_rel": library, "excel_rel": excel,
            "kstats_call": "K(" + kind + ")"}


def case(error=1e-15, state="not inferior", in_error=1e-15, in_state="not inferior",
         in_before="not inferior", ed_error=2e-14, defect=1e-15, new_error=None, more=False,
         library_error=False, cap_answers=False):
    before = {"holdout": {}, "defect": {c: 2e-13 for c in S.DEFECT_CALLS}, "elsewhere": {}}
    holdout = {}
    for i, cls in enumerate(S.JUDGED):
        k = f"{cls}:P{i:03d}:X"
        before["holdout"][k] = {"verdict": "inferior", "library_rel": 3e-13, "excel_rel": 1e-14}
        holdout[k] = verdict(k, state if i == 0 else "not inferior", error if i == 0 else 1e-15)
    k = "in:P005:Beta_InverseCumulative"
    before["holdout"][k] = {"verdict": in_before, "library_rel": 1e-15, "excel_rel": 1e-15}
    holdout[k] = verdict(k, in_state, in_error)
    k = "ed:P006:Beta_Cumulative"
    before["holdout"][k] = {"verdict": "not inferior", "library_rel": 2e-14, "excel_rel": 3e-14}
    holdout[k] = verdict(k, library=ed_error)
    k = "cp:P007:Binomial_Cumulative"
    before["holdout"][k] = {"verdict": "library error", "library_rel": None, "excel_rel": 1e-13}
    holdout[k] = verdict(k) if cap_answers else {"kind": k, "verdict": "library error",
                                                 "kstats_call": "K(" + k + ")"}
    if library_error:
        holdout["bt:P000:X"] = {"kind": "bt:P000:X", "verdict": "library error",
                                "kstats_call": "K"}
    elsewhere = {}
    for name, _ in S.ELSEWHERE:
        prior = {"x:L1:A": {"verdict": "inferior", "library_rel": 2e-13, "excel_rel": 1e-15},
                 "x:L2:B": {"verdict": "not inferior", "library_rel": 1e-15, "excel_rel": 1e-15}}
        after = {"x:L1:A": verdict("x:L1:A", "inferior", 2e-13), "x:L2:B": verdict("x:L2:B")}
        if name == "holdout of #498" and new_error is not None:
            after["x:L2:B"] = verdict("x:L2:B", "inferior", new_error)
            if not more:
                after["x:L1:A"] = verdict("x:L1:A")
        before["elsewhere"][name] = prior
        elsewhere[name] = after
    found = {c: 1e-15 for c in S.DEFECT_CALLS}
    found[S.DEFECT_CALLS[0]] = defect
    return holdout, found, elsewhere, before


class Reference(unittest.TestCase):
    def test_the_two_tails_sum_to_one_and_match_betainc_at_small_shapes(self):
        with mp.workdps(50):
            for x, a, b in ((0.3, 30, 70), (0.62, 55, 41), (0.01, 3, 200)):
                lo, up = R.tails(mp.mpf(x), a, b)
                self.assertLess(abs(lo + up - 1), mp.mpf(10) ** -45)
                exact = mp.betainc(a, b, 0, mp.mpf(x), regularized=True)
                self.assertLess(abs(lo / exact - 1), mp.mpf(10) ** -40, (x, a, b))

    def test_the_summation_agrees_with_the_continued_fraction_at_large_shapes(self):
        with mp.workdps(50):
            # below the mean, where the fraction of the lower tail converges
            x, a, b = mp.mpf("0.1997"), 1000000, 4000000
            factor = mp.exp(a * mp.log(x) + b * mp.log(1 - x)
                            - (mp.loggamma(a) + mp.loggamma(b) - mp.loggamma(a + b)))
            c, d = mp.mpf(1), 1 / (1 - (a + b) * x / (a + 1))
            h = d
            for m in range(1, 20000):
                aa = m * (b - m) * x / ((a - 1 + 2 * m) * (a + 2 * m))
                d = 1 / (1 + aa * d)
                c = 1 + aa / c
                h *= d * c
                aa = -(a + m) * (a + b + m) * x / ((a + 2 * m) * (a + 1 + 2 * m))
                d = 1 / (1 + aa * d)
                c = 1 + aa / c
                h *= d * c
            self.assertLess(abs(factor * h / a / R.lower(x, a, b) - 1), mp.mpf(10) ** -35)

    def test_the_quantile_inverts_the_tail(self):
        with mp.workdps(50):
            q = R.quantile(mp.mpf("0.975"), 60000, 60000)
            self.assertLess(abs(R.lower(q, 60000, 60000) - mp.mpf("0.975")), mp.mpf(10) ** -35)


class Model(unittest.TestCase):
    def test_points_of_the_issue(self):
        for fn, args, low in (("Beta_Cumulative", (0.5, 1e6, 1e6), 1e-13),
                              ("Binomial_Cumulative", (500000.0, 1e6, 0.5), 1e-13),
                              ("F_Cumulative", (1.0, 1e8, 1e8), 1e-12)):
            r = ref(fn, args)
            self.assertGreater(P.rel(S.model_value(fn, args, rule=False), r), low, fn)
            self.assertLess(P.rel(S.model_value(fn, args), r), 3e-15, fn)

    def test_the_complement_is_formed_from_the_smaller_argument(self):
        self.assertEqual(LS.complement_pairs(0.25, 0.75), ((0.25, 0.0), (0.75, 0.0)))
        x = 0.1
        self.assertEqual(LS.complement_pairs(1.0 - x, x), (P.two_sum(1.0, -x), (x, 0.0)))
        hi, lo = LS.complement_pairs(x, 1.0 - x)[1]
        self.assertNotEqual(lo, 0.0)                 # 1 - 0.1 is not a Double

    def test_below_the_threshold_the_route_of_today_answers(self):
        args = (0.5001, 49999.0, 49999.0)
        self.assertEqual(S.model_value("Beta_Cumulative", args),
                         S.model_value("Beta_Cumulative", args, rule=False))

    def test_where_the_pair_route_declines(self):
        self.assertIsNone(LS.regularized_pair((0.5, 0.0), (0.5, 0.0), 1e120, 1e6))
        self.assertIsNone(LS.f_pairs(1e-120, 1e6, 1e6))


class Study(unittest.TestCase):
    def rules(self, **kw):
        return sorted({f.split()[0] for f in S.judge(*case(**kw))[0]})

    def test_design_is_fresh_and_the_grid_matches_it(self):
        self.assertEqual(S.overlap(), [])
        self.assertEqual(S.main(["--build", "--check"]), 0)
        self.assertEqual({c for c, _, _ in S.design()}, set(S.JUDGED) | {"in", "ed", "cp"})
        floor = {r["kstats_call"] for r in S.S1.read(S.S1.FB.GRID)}
        for call, _, _ in design_calls():
            self.assertNotIn(call, floor)

    def test_shapes_are_integers_and_the_classes_are_where_they_claim(self):
        for cls, fn, args in S.design():
            if fn.startswith(("Beta_", "F_")):
                shapes = args[1:] if fn.startswith("Beta_") else (args[1] / 2, args[2] / 2)
            elif fn.startswith("Binomial_"):
                shapes = (args[1] - args[0], args[0] + 1)
            else:
                shapes = (args[1], args[0] + 1)
            self.assertTrue(all(s == int(s) and s >= 1 for s in shapes), (fn, args))
            self.assertEqual(sum(shapes) >= LS.MIN_SHAPE, cls != "ed", (fn, args))
            if fn.startswith("Binomial_"):
                self.assertEqual(args[1] > S.BINOMIAL_MAX_N, cls == "cp", (fn, args))

    def test_the_points_of_the_issue_are_rows_of_the_floor_grid(self):
        calls = {r["kstats_call"] for r in S.S1.read(S.S1.FB.GRID)}
        self.assertEqual([c for c in S.DEFECT_CALLS if c not in calls], [])
        self.assertEqual(len(S.DEFECT_CALLS), 16)

    def test_accepted_when_every_rule_holds(self):
        self.assertEqual(self.rules(), [])

    def test_l1_and_l2_judge_the_forward_points(self):
        self.assertEqual(self.rules(error=2e-14), ["L1"])
        self.assertEqual(self.rules(error=2e-14, state="inferior"), ["L1", "L2"])
        self.assertEqual(self.rules(error=5e-15, state="inferior"), ["L2"])
        self.assertEqual(self.rules(library_error=True), ["L2"])

    def test_l3_a_point_of_the_issue(self):
        self.assertEqual(self.rules(defect=2e-14), ["L3"])
        self.assertEqual(self.rules(defect=None), ["L3"])

    def test_l4_the_inverse(self):
        self.assertEqual(self.rules(in_error=5e-13), [])
        self.assertEqual(self.rules(in_error=2e-12), ["L4"])
        self.assertEqual(self.rules(in_state="inferior"), ["L4"])
        self.assertEqual(self.rules(in_state="inferior", in_before="inferior"), [])

    def test_l5_an_edge_does_not_change(self):
        self.assertEqual(self.rules(ed_error=1e-15), ["L5"])

    def test_l5_the_library_still_refuses_beyond_its_cap(self):
        self.assertEqual(self.rules(cap_answers=True), ["L5"])

    def test_l6_a_loss_elsewhere_or_more_inferior_points(self):
        self.assertEqual(self.rules(new_error=2e-14), [])
        self.assertEqual(self.rules(new_error=5e-14), ["L6"])
        self.assertEqual(self.rules(new_error=2e-14, more=True), ["L6"])


def design_calls():
    """(call, function, arguments) of the design, as the grid writes the call."""
    out = []
    for _, fn, args in S.design():
        tokens = [S.S1.FB.token(repr(a)) for a in args]
        out.append(("K_STATS_" + fn + "(" + ";".join(tokens) + ")", fn, args))
    return out


class NotComparedWithExcel(unittest.TestCase):
    """A point Excel did not answer is still judged on the library alone."""

    def failures(self, **point):
        holdout, defect, elsewhere, before = case()
        k = "bt:P000:X"
        holdout[k] = dict(kind=k, verdict="not compared", kstats_call="K", **point)
        return sorted({f.split()[0] for f in S.judge(holdout, defect, elsewhere, before)[0]})

    def test_an_inaccurate_library_value_fails_the_accuracy_rule(self):
        self.assertEqual(self.failures(library_rel=5e-13), ["L1"])
        self.assertEqual(self.failures(library_rel=1e-15), [])

    def test_a_library_error_fails_whatever_excel_returned(self):
        self.assertEqual(self.failures(library_missing=True), ["L2"])


if __name__ == "__main__":
    unittest.main()
