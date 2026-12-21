"""#513: tests of the gate model and of the study's rules, on verdicts made up here."""
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import gate_model as GM  # noqa: E402
import gate_study as S  # noqa: E402


def verdict(kind, state="not inferior", library=1e-15, excel=1e-16):
    return {"kind": kind, "verdict": state, "library_rel": library, "excel_rel": excel,
            "kstats_call": "K(" + kind + ")"}


def case(fs_error=2e-14, fs_state="not inferior", pr_error=1e-15, ht_before=5e-14,
         ht_error=5e-14, ht_state="not inferior", new_error=None, fast_cost=6.0,
         pair_cost=40.0, library_error=False):
    before = {"holdout": {}, "elsewhere": {}, "cost_us": {"c1": 100.0, "c2": 30.0}}
    holdout = {}
    for k, prior, now, state in (("fs:P001:A", 1e-15, fs_error, fs_state),
                                 ("pr:P002:B", 1e-15, pr_error, "not inferior"),
                                 ("ht:P003:C", ht_before, ht_error, ht_state)):
        before["holdout"][k] = {"verdict": "not inferior", "library_rel": prior, "excel_rel": 1e-16}
        holdout[k] = verdict(k, state, now)
    if library_error:
        holdout["fs:P001:A"] = {"kind": "fs:P001:A", "verdict": "library error", "kstats_call": "K"}
    elsewhere = {}
    for name, _ in S.ELSEWHERE:
        before["elsewhere"][name] = {"x:L1:A": {"verdict": "not inferior", "library_rel": 1e-15,
                                                "excel_rel": 1e-15}}
        after = {"x:L1:A": verdict("x:L1:A")}
        if name == "holdout of #498" and new_error is not None:
            after["x:L1:A"] = verdict("x:L1:A", "inferior" if new_error > 1e-12 else "not inferior",
                                      new_error)
        elsewhere[name] = after
    cost_after = {"c1": fast_cost, "c2": pair_cost, "c3": 9.0}
    cost_rules = {"c1": 5.0, "c2": 6.0, "c3": 9.0}
    routes = {"c1": "fs", "c2": "pr", "c3": None}
    return holdout, elsewhere, cost_after, cost_rules, routes, before


class Model(unittest.TestCase):
    def test_the_gates(self):
        one = GM.one_double("Binomial_PMF", (4.0, 10.0, 0.3))
        self.assertFalse(GM.pair_needed("Binomial_PMF", (4.0, 10.0, 0.3), one))
        self.assertTrue(GM.pair_needed("Binomial_PMF", (4990000.0, 1e7, 0.5), 0.1))
        self.assertTrue(GM.pair_needed("Poisson_PMF", (3.0, 2.5), 1e-30))
        self.assertFalse(GM.pair_needed("Poisson_PMF", (3.0, 2.5), 1e-20))
        self.assertTrue(GM.pair_needed("F_Density", (1.0, 1000.0, 1000.0), 0.1))
        self.assertFalse(GM.pair_needed("F_Density", (1.0, 999.0, 999.0), 0.1))
        self.assertTrue(GM.pair_needed("ChiSquare_Density", (2000.0, 2000.0), 0.01))
        self.assertFalse(GM.pair_needed("StudentT_Density", (5.0, 1e6), 1e-6))
        self.assertTrue(GM.pair_needed("Geometric_PMF", (3.0, 0.2), 0.0))

    def test_the_rule_is_the_one_double_route_where_it_answers(self):
        args = ("Gamma_Density", (90.0, 100.0, 1.0))
        self.assertEqual(GM.value(*args), GM.one_double(*args))
        far = ("Poisson_PMF", (300.0, 100.0))
        self.assertEqual(GM.value(*far), GM.value(*far, rule=False))


class Study(unittest.TestCase):
    def rules(self, **kw):
        return sorted({f.split()[0] for f in S.judge(*case(**kw))[0]})

    def test_design_is_fresh_and_the_grid_matches_it(self):
        self.assertEqual(S.overlap(), [])
        self.assertEqual(S.main(["--build", "--check"]), 0)
        self.assertEqual({c for c, _, _ in S.design()}, {"fs", "pr", "ht"})

    def test_every_class_is_where_the_model_puts_it(self):
        for cls, fn, args in S.design():
            if cls == "ht":
                continue
            needed = GM.pair_needed(fn, args, GM.one_double(fn, args))
            self.assertEqual(cls == "pr", needed, (fn, args))

    def test_accepted_when_every_rule_holds(self):
        self.assertEqual(self.rules(), [])

    def test_g1_the_fast_points(self):
        self.assertEqual(self.rules(fs_error=2e-13), ["G1"])
        self.assertEqual(self.rules(fs_error=5e-12, fs_state="inferior"), ["G1"])
        self.assertEqual(self.rules(library_error=True), ["G3"])

    def test_g2_the_pair_points_do_not_change(self):
        self.assertEqual(self.rules(pr_error=2e-15), ["G2"])

    def test_g2b_the_tails(self):
        self.assertEqual(self.rules(ht_error=8e-14), [])
        self.assertEqual(self.rules(ht_before=3e-13, ht_error=2e-13), [])
        self.assertEqual(self.rules(ht_before=1e-13, ht_error=2e-13), ["G2b"])
        self.assertEqual(self.rules(ht_error=5e-12, ht_state="inferior", ht_before=6e-12), ["G2b"])

    def test_g4_elsewhere(self):
        self.assertEqual(self.rules(new_error=5e-14), [])
        self.assertEqual(self.rules(new_error=2e-13), ["G4"])

    def test_g5_the_cost(self):
        self.assertEqual(self.rules(fast_cost=11.0), ["G5"])
        self.assertEqual(self.rules(pair_cost=160.0), ["G5"])


if __name__ == "__main__":
    unittest.main()
