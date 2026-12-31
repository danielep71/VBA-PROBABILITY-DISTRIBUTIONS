"""
The properties of #332, checked on the ports of _property_models.py.

  range       every value is a finite number, a probability in [0, 1]
  monotone    along increasing X the CDF never falls and the survival never
              rises by more than the two values' allowances; an inverse
              follows its probability in the same way
  complement  |P + Q - 1| is within the allowances of P and Q
  round trip  the probability asked for lies between the high-precision
              probabilities at the two ends of the inverse's allowance around
              its answer
  reference   on a sample, the value against a high-precision reference: no
              silent wrong value (_invariants.silent_wrong) and no error
              beyond the published guarantee

An allowance is the published guarantee of the row's contract
(accuracy_guarantees.csv), or the policy floor where no contract covers the
arguments, exactly as _invariants.py scores the main grid. Reversals inside
the allowance are counted, never failed.

A failure is shrunk to the shortest arguments that still fail and becomes a
module with build_rows(), which promote_grid_rows.py takes as its generator.
"""
import csv
import math
import os
import random
import re
import sys
import time
from collections import Counter, namedtuple

import mpmath as mp

import _invariants as inv
import _property_models as M
from _contract_eval import parse_observed
from accuracy_tiers import FORWARD_FLOOR, INVERSE_FLOOR
from model_fidelity import ulp_distance  # student_t_large_df_study, on the path of _property_models

HERE = os.path.dirname(os.path.abspath(__file__))
MIN_NORMAL = sys.float_info.min

Failure = namedtuple("Failure", "check function points detail")
Fidelity = namedtuple("Fidelity", "rows exact worst worst_at skipped")


class Contracts:
    """The guarantees of the registry, by function and regime."""

    def __init__(self, contracts=None, guarantees=None):
        if contracts is None:
            with open(os.path.join(HERE, "accuracy_contracts.csv"), newline="", encoding="utf-8") as f:
                contracts = list(csv.DictReader(f))
        if guarantees is None:
            with open(os.path.join(HERE, "accuracy_guarantees.csv"), newline="", encoding="utf-8") as f:
                guarantees = {r["contract_id"]: r["guarantee"] for r in csv.DictReader(f)}
        self.governing = inv.governing(contracts, guarantees)

    def guarantee(self, function, regime):
        found = self.governing.get((function, regime))
        if found and found[0] is not None and found[2] == "relative":
            return float(found[0])
        return float(INVERSE_FLOOR if "Inverse" in function else FORWARD_FLOOR)


def is_inverse(function):
    return "Inverse" in function


def rises(function):
    """Whether the function rises with its first argument."""
    return function.endswith("Cumulative")


def beyond(relative, absolute, guarantee):
    """The detail that an open finding is measured against."""
    return f"relative error {relative:.3g}, guarantee {guarantee:.3g}, absolute error {absolute:.3g}"


# --------------------------------------------------------------------------
# One route, one case


class Checker:
    """The properties of one route. `functions` replaces the port of a
    function, which is how the negative fixtures break one."""

    def __init__(self, route, contracts, functions=None):
        self.route, self.contracts = route, contracts
        self.functions = dict(route.functions, **(functions or {}))
        self.counts = Counter()
        self.unmodelled = Counter()
        self.known = {}                                     # the values of the current case

    def value(self, function, args):
        """The port's value, or None where it has none (counted once)."""
        key = (function, args)
        if key not in self.known:
            try:
                v = self.functions[function](*args)
                self.known[key] = math.nan if v is None else v      # None is for a branch without a port
            except M.NotModelled as exc:
                self.unmodelled[re.split(r"[(:]", str(exc))[0]] += 1
                self.known[key] = None
        return self.known[key]

    def allowance(self, function, args, value):
        g = self.contracts.guarantee(function, self.route.regime(function, args))
        return g * abs(value) + 5e-324                       # one subnormal step at the bottom

    # The four predicates. Each returns the detail of a failure or None, so
    # that shrinking can ask again at other arguments.

    def out_of_range(self, function, args):
        v = self.value(function, args)
        if v is None:
            return None
        if not isinstance(v, float) or not math.isfinite(v):
            return f"returns {v!r}"
        if not is_inverse(function) and not 0.0 <= v <= 1.0:
            return f"returns {v!r}, outside [0, 1]"
        return None

    def backwards(self, function, first, second):
        """Between two points that differ in the first argument only."""
        if not first[0] < second[0]:
            return None
        a, b = self.value(function, first), self.value(function, second)
        if a is None or b is None or not math.isfinite(a) or not math.isfinite(b):
            return None
        back = a - b if rises(function) else b - a
        if back <= 0:
            return None
        self.counts["reversals"] += 1
        allowed = self.allowance(function, first, a) + self.allowance(function, second, b)
        return f"runs backwards by {back:.3g}, allowance {allowed:.3g}" if back > allowed else None

    def not_one(self, lower, upper, args):
        p, q = self.value(lower, args), self.value(upper, args)
        if p is None or q is None or not math.isfinite(p) or not math.isfinite(q):
            return None
        off = abs(math.fsum((p, q, -1.0)))
        allowed = self.allowance(lower, args, p) + self.allowance(upper, args, q)
        return f"|P + Q - 1| = {off:.3g}, allowance {allowed:.3g}" if off > allowed else None

    def no_round_trip(self, inverse, forward, args):
        """The probability asked lies between those of the two ends of the guarantee
        around the quantile. The distribution function is the high-precision one:
        with a port the comparison would lose its meaning close to one, where the
        port's own allowance hides a wrong quantile."""
        x = self.value(inverse, args)
        if x is None or not math.isfinite(x):
            return None                                     # out_of_range reports what is not finite
        self.counts["round trips"] += 1
        g = self.contracts.guarantee(inverse, self.route.regime(inverse, args))
        with mp.workdps(M.REFERENCE_DPS):
            # Below the smallest normal Double the quantile has no relative precision,
            # and zero is right only where the true quantile is that small.
            step = mp.mpf(g) * abs(x) if abs(x) >= MIN_NORMAL else mp.mpf(MIN_NORMAL)
            ends = [x - step, x + step]
            if not forward.startswith("Normal"):            # the others start at zero
                ends = [max(end, mp.mpf(0)) for end in ends]
            low, high = sorted(self.route.reference(forward, (end,) + args[1:]) for end in ends)
            if low <= args[0] <= high:
                return None
            if abs(x) < MIN_NORMAL or low == high:
                return f"returns {x!r}, whose probability is {mp.nstr((low + high) / 2, 20)}"
            # the distance in X, taking the distribution function as a straight line
            off = abs(args[0] - (low + high) / 2) / (high - low) * 2 * step
            return beyond(float(off / abs(x)), float(off), g)

    def reference(self, function, args):
        with mp.workdps(M.REFERENCE_DPS):
            return +self.route.reference(function, args)

    def misses_reference(self, function, args):
        v = self.value(function, args)
        if v is None or not math.isfinite(v):
            return None
        ref = self.reference(function, args)
        rounded = float(ref)
        self.counts["references"] += 1
        if rounded < MIN_NORMAL:
            # No Double holds the reference to full precision: only its size counts.
            return None if v <= 2 * MIN_NORMAL else f"{v!r} where the reference is {mp.nstr(ref, 8)}"
        silent = inv.silent_wrong([self.grid_row(function, args, ref, v)], self.contracts.governing)
        if silent.violations:
            return "silent wrong: " + silent.violations[0].detail
        off = abs(mp.mpf(v) - ref)
        error = float(off / abs(ref))
        allowed = self.contracts.guarantee(function, self.route.regime(function, args))
        return beyond(error, float(off), allowed) if error > allowed else None

    # ----------------------------------------------------------------------

    def grid_row(self, function, args, ref=None, observed=""):
        """A main-grid row; `ref` is computed when absent."""
        return grid_row(self.route, function, args, self.reference(function, args) if ref is None else ref,
                        observed if observed == "" else repr(observed))

    def case(self, case, reference_at=()):
        """Every property on one case; yields Failure."""
        points = [(x,) + case.params for x in case.xs]
        self.known.clear()
        self.counts["cases"] += 1
        for function in self.route.functions:
            for args in points:
                self.counts["values"] += 1
                detail = self.out_of_range(function, args)
                if detail:
                    yield Failure("range", function, (args,), detail)
            for first, second in zip(points, points[1:]):
                self.counts["steps"] += 1
                detail = self.backwards(function, first, second)
                if detail:
                    yield Failure("monotone", function, (first, second), detail)
        for lower, upper in self.route.pairs:
            for args in points:
                self.counts["sums"] += 1
                detail = self.not_one(lower, upper, args)
                if detail:
                    yield Failure("complement", lower, (args,), detail)
        for inverse, forward in self.route.inverses:
            for args in points:
                detail = self.no_round_trip(inverse, forward, args)
                if detail:
                    yield Failure("round trip", inverse, (args,), detail)
        if self.route.inverses:
            return                                          # the round trip is their reference
        for i in reference_at:
            args = points[i % len(points)]
            for function in self.route.functions:
                detail = self.misses_reference(function, args)
                if detail:
                    yield Failure("reference", function, (args,), detail)

    # ----------------------------------------------------------------------
    # Minimal reproducer

    def fails(self, check, function, points):
        """The detail when `check` still fails at `points`."""
        if check == "range":
            return self.out_of_range(function, points[0])
        if check == "monotone":
            return self.backwards(function, *points)
        if check == "complement":
            return self.not_one(*next(p for p in self.route.pairs if p[0] == function), points[0])
        if check == "round trip":
            return self.no_round_trip(*next(p for p in self.route.inverses if p[0] == function), points[0])
        return self.misses_reference(function, points[0])

    def shrink(self, failure):
        """The failure at the shortest decimal arguments that keep it."""
        points, detail = [list(p) for p in failure.points], failure.detail

        def attempt(changed):
            try:
                return self.fails(failure.check, failure.function, [tuple(p) for p in changed])
            except (ArithmeticError, ValueError):
                return None                                 # left the domain of the function

        for i in range(1, len(points[0])):                  # the parameters, shared by the points
            for digits in range(1, 17):
                short = float(f"{points[0][i]:.{digits - 1}e}")
                changed = [p[:i] + [short] + p[i + 1:] for p in points]
                found = attempt(changed)
                if found:
                    points, detail = changed, found
                    break
        for k in range(len(points)):                        # then the first argument of each
            for digits in range(1, 17):
                changed = [list(p) for p in points]
                changed[k][0] = float(f"{points[k][0]:.{digits - 1}e}")
                found = attempt(changed)
                if found:
                    points, detail = changed, found
                    break
        return Failure(failure.check, failure.function, tuple(tuple(p) for p in points), detail)


# --------------------------------------------------------------------------
# A whole route


def rng_of(seed, name):
    """A generator that depends on the seed and the route, not on the other routes."""
    return random.Random(f"{seed}/{name}")


def run_route(route, contracts, seed, cases, references, functions=None, limit=5):
    """(checker, failures, seconds): `cases` cases, `references` of them with a
    reference at one of their points. Stops after `limit` failures."""
    started = time.perf_counter()
    checker, failures = Checker(route, contracts, functions), []
    rng = rng_of(seed, route.name)
    sampler = route.sample(rng)
    chosen = random.Random(f"{seed}/{route.name}/reference")
    with_reference = set(chosen.sample(range(cases), min(references, cases)))
    for n in range(cases):
        at = (chosen.randrange(1 << 30),) if n in with_reference else ()
        failures += checker.case(next(sampler), at)
        if len(failures) >= limit:
            break
    return checker, failures[:limit], time.perf_counter() - started


def fidelity(route, rows):
    """How far the port is from the committed Excel observations."""
    count = exact = skipped = 0
    worst, worst_at = 0, None
    for r in rows:
        if r["function"] not in route.functions:
            continue
        observed = parse_observed(r["observed_vba"])
        if observed is None:
            continue
        args = tuple(float(r[k]) for k in ("arg1", "arg2", "arg3", "arg4") if (r.get(k) or "").strip())
        try:
            value = route.functions[r["function"]](*args)
        except M.NotModelled:
            skipped += 1
            continue
        apart = ulp_distance(float(observed), value)
        count, exact = count + 1, exact + (apart == 0)
        if apart > worst:
            worst, worst_at = apart, (r["function"], args)
    return Fidelity(count, exact, worst, worst_at, skipped)


# --------------------------------------------------------------------------
# Rows for the main grid

FIELDS = ("function", "vba_kernel", "claim", "metric", "arg1", "arg2", "arg3", "arg4", "reference",
          "observed_vba", "regime", "evidence_set", "expected_error")


def grid_row(route, function, args, reference, observed=""):
    from generate_reference_values import _CONTRACTS
    regime = route.regime(function, args)
    contract = _CONTRACTS.get((function, regime), {"claim": "", "metric": "rel"})
    texts = [repr(float(a)) for a in args] + [""] * (4 - len(args))
    return dict(zip(FIELDS, (function, "K_STATS_" + function, contract["claim"], contract["metric"], *texts,
                             mp.nstr(reference, 25), observed, regime, "main grid", "")))


def reproducer_rows(checker, failures):
    """The grid rows that carry the failures: both functions of a sum, both
    points of a reversal, the quantile's own reference for an inverse."""
    rows, seen = [], set()
    for f in failures:
        names = next(p for p in checker.route.pairs if p[0] == f.function) if f.check == "complement" \
            else (f.function,)
        for function in names:
            for args in f.points:
                if (function, args) in seen:
                    continue
                seen.add((function, args))
                if is_inverse(function):
                    reference = _quantile(checker, function, args)
                else:
                    reference = checker.reference(function, args)
                rows.append(checker.grid_row(function, args, reference))
    return rows


REFINE = 150          # halvings: 1E4 or 3000 down to far below 25 digits


def _quantile(checker, inverse, args):
    """The quantile by bisection on the forward reference, whatever the port answered."""
    forward = next(f for i, f in checker.route.inverses if i == inverse)
    p = args[0]
    up = rises(forward)
    with mp.workdps(M.REFERENCE_DPS):
        def below(x):
            return (checker.route.reference(forward, (x,) + args[1:]) < p) == up
        positive = not forward.startswith("Normal")
        if positive:                                        # bisect the logarithm
            low, high, at = mp.mpf(-3000), mp.mpf(3000), mp.exp
        else:
            low, high, at = mp.mpf(-1e4), mp.mpf(1e4), mp.mpf
        for _ in range(REFINE):
            middle = (low + high) / 2
            low, high = (middle, high) if below(at(middle)) else (low, middle)
        return at((low + high) / 2)


def reproducer(rows, notes):
    """The text of a generator module that emits exactly `rows`."""
    lines = ['"""Reproducer written by check_model_properties.py (#332).', ""]
    lines += [f"  {n}" for n in notes]
    functions = " ".join(f"--function {f}" for f in sorted({r["function"] for r in rows}))
    lines += ["", "Promote the rows into the main grid with", "",
              f"    python promote_grid_rows.py --generator THIS_FILE {functions} --allow-add --write", "",
              "add --allow-unclaimed when a row has no contract, export the blank observations",
              "with Export_Accuracy_MissingOnly, and add the same arguments to",
              "generate_reference_values.py so that check_generator_grid.py can explain them.", '"""', "",
              "ROWS = ["]
    lines += [f"    {r!r}," for r in rows]
    lines += ["]", "", "", "def build_rows():", "    return [dict(r) for r in ROWS]", ""]
    return "\n".join(lines)
