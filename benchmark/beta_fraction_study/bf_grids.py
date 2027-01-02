"""
#626: the grids of the study, from one generator each.

  variants  beta_fraction_variant_grid.csv: the value of the library and of the
            six candidates of bf_model at the same bits; study export
            bfv_variant. Classes: "cal" the calibration points, one cell per
            size of A + B, size of the logarithm of the factor and balance;
            "iss" the points of the issue; "reg" the additional regression
            points of regression_cases.json; "adj" runs of adjacent Doubles
            at the change of orientation, at the end of the deviance series
            and at the candidate thresholds;
  kernels   beta_fraction_kernel_cost_grid.csv: the time per call of each
            candidate; study export bfv_cost;
  holdout   ../excel_function_map/beta_fraction_holdout_grid.csv: public
            functions against Excel's own, in the format of the Excel floor
            grid; study export xbf_holdout. No threshold is chosen on it;
  public    ../pair_route_cost/beta_fraction_cost_grid.csv: the time per call
            of the public functions and inverses; study export xbf_cost.

    python bf_grids.py           write the four grids (blank measurements)
    python bf_grids.py --check   fail if the keys of a committed grid differ
"""
import argparse
import csv
import functools
import io
import json
import math
import os
import random
import struct
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "pair_gate_study"))
sys.path.insert(0, BENCH)
sys.path.insert(0, HERE)
import gate_study as S10  # noqa: E402
import _ibeta  # noqa: E402

S1, S9 = S10.S1, S10.S9
VARIANT = os.path.join(HERE, "beta_fraction_variant_grid.csv")
KERNEL = os.path.join(HERE, "beta_fraction_kernel_cost_grid.csv")
HOLDOUT = os.path.join(S1.MAP, "beta_fraction_holdout_grid.csv")
PUBLIC = os.path.join(BENCH, "pair_route_cost", "beta_fraction_cost_grid.csv")
REGRESSION = os.path.join(HERE, "regression_cases.json")
DPS = 50
SMALLEST = 1e-300
SIZES = (3.0, 30.0, 100.0, 300.0, 1000.0, 3000.0, 10000.0, 30000.0, 99000.0)
LOGS = (0.0, 20.0, 40.0, 60.0, 80.0, 100.0, 150.0, 300.0, 680.0)
PER_CELL = 2
SEED_CALIBRATION, SEED_HOLDOUT, SEED_TINY = 6261, 6262, 6263
ISSUE_POINTS = (
    ("S", 0.16230268996005714, 12834.544768291387, 66254.12196425539),
    ("C", 0.16230268996005714, 12834.544768291387, 66254.12196425539),
    ("S", 0.3820448870966016, 33838.79689125944, 55819.978481740545),
    ("C", 0.8727732189982099, 78907.67581707962, 11208.044405353097),
    ("S", 0.10737504133764049, 10255.645455483831, 85264.09230019702),
    ("C", 0.12204755904881903, 12204.0, 87795.99999999999),
    ("C", 0.12204755904881905, 12204.0, 87795.99999999999),
    ("S", 0.12204755904881903, 12204.0, 87795.99999999999),
    ("S", 0.12204755904881905, 12204.0, 87795.99999999999),
    ("S", 1 - 2.0 ** -53, 39.7683424382, 18.695954),
    ("S", 1 - 2.0 ** -53, 60.0, 20.0),
    ("S", 1 - 2.0 ** -53, 60.0, 19.0),
    ("S", 1 - 2.0 ** -53, 60.44280576410725, 16.361555280575804),
    ("S", 1 - 2.0 ** -50, 60.0, 20.0))
KERNELS = ("old", "fraction", "factor", "both", "lentz", "pair")
VARIANT_FIELDS = ("point_id", "class", "tail", "a", "b", "x", "reference", "library") + KERNELS
COST_FIELDS = ("point_id", "class", "kernel", "tail", "a", "b", "x", "calls", "us_per_call", "note")
PUBLIC_FIELDS = ("point_id", "class", "function", "arg1", "arg2", "arg3", "arg4",
                 "calls", "us_per_call", "note")


def bits(v):
    return struct.pack(">d", v).hex().upper()


def from_bits(text):
    return struct.unpack(">d", bytes.fromhex(text))[0]


@functools.lru_cache(maxsize=None)
def reference(which, x, a, b):
    """The tail at 50 digits, from the fraction of today and a log-gamma."""
    with mp.workdps(DPS):
        return +(_ibeta.ibeta_upper if which == "S" else _ibeta.ibeta)(x, a, b)


def log_factor(x, a, b):
    """The logarithm of X^A Y^B / Beta(A, B), to choose points; -inf outside."""
    if not 0.0 < x < 1.0:
        return -math.inf
    return (a * math.log(x) + b * math.log1p(-x) + math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b))


def at_log(a, b, target, upper):
    """The x beyond the mean, on one side, where the log of the factor is -target, or None."""
    mean = a / (a + b)
    near, far = mean, (1.0 - 2.0 ** -53 if upper else 1e-300)
    if log_factor(near, a, b) <= -target or log_factor(far, a, b) > -target:
        return None
    for _ in range(200):
        mid = 0.5 * (near + far) if upper else math.sqrt(near) * math.sqrt(far)
        if not min(near, far) < mid < max(near, far):
            break
        if log_factor(mid, a, b) > -target:
            near = mid
        else:
            far = mid
    return far


@functools.lru_cache(maxsize=None)
def _calibration():
    rng = random.Random(SEED_CALIBRATION)
    out = []
    for lo, hi in zip(SIZES, SIZES[1:]):
        for l0, l1 in zip(LOGS, LOGS[1:]):
            for balanced in (True, False):
                found = 0
                for _ in range(60):
                    if found == PER_CELL:
                        break
                    n = math.exp(rng.uniform(math.log(lo), math.log(hi)))
                    share = rng.uniform(1 / 11, 10 / 11) if balanced else 10 ** rng.uniform(-4, -1.05)
                    a, b = n * share, n * (1 - share)
                    if rng.random() < 0.5:
                        a, b = b, a
                    if min(a, b) < 0.5:
                        continue
                    target, upper = rng.uniform(l0, l1), rng.random() < 0.5
                    if l0 == 0.0:        # around the mean, where the factor is not monotone
                        sd = math.sqrt(a * b / (n * n * (n + 1.0)))
                        x = a / n + sd * rng.uniform(-5, 5)
                        upper = x > a / n if rng.random() < 0.8 else x <= a / n
                    else:
                        x = at_log(a, b, target, upper)
                    if x is None or not 0.0 < x < 1.0:
                        continue
                    which = "S" if upper else "C"
                    if reference(which, x, a, b) < SMALLEST:
                        continue
                    out.append(("cal", which, x, a, b))
                    found += 1
    return out


def _run(x, count=5):
    """count adjacent Doubles centred on x."""
    for _ in range(count // 2):
        x = math.nextafter(x, 0.0)
    out = [x]
    for _ in range(count - 1):
        out.append(math.nextafter(out[-1], 1.0))
    return out


def _adjacent():
    out = []
    shapes = ((3.5, 6.25), (40.5, 30.25), (350.0, 149.0), (900.5, 99.0), (1405.0, 8594.0),
              (20000.25, 9999.5), (12204.0, 87795.5), (700.0, 3.0))
    for a, b in shapes:
        places = [(a + 1.0) / (a + b + 2.0), a / (3.0 * (a + b))]       # the second: abs(v) = 1/2
        for target in (60.0, 100.0):
            x = at_log(a, b, target, False)
            if x is not None:
                places.append(x)
        for x in places:
            if 0.0 < x < 1.0 and reference("C", x, a, b) > SMALLEST:
                out += [("adj", which, v, a, b) for which in ("C", "S") for v in _run(x)]
    return out


def regression():
    """The additional points of the issue, each with the value stored beside it."""
    with open(REGRESSION, encoding="utf-8") as f:
        data = json.load(f)
    out = []
    for triple in data["triples"]:
        which = {"Beta_Cumulative": "C", "Beta_Survival": "S"}[triple["function"]]
        for case in triple["cases"]:
            x = from_bits(case["x_bits_be"])
            if x != float(case["x"]):
                raise SystemExit(f"{triple['id']}: the text and the bits of x differ")
            out.append((which, x, float(triple["A"]), float(triple["B"]), case["reference"]))
    return out


def _tiny():
    """AMENDMENT_1.md: arguments below the range of the pair logarithm, 1E-100."""
    rng = random.Random(SEED_TINY)
    out = []
    while len(out) < 24:
        a = rng.uniform(0.5, 3.0)
        b = max(0.5, a * 10 ** rng.uniform(-1, 1)) if len(out) % 2 else 10 ** rng.uniform(1, 4.9)
        x = 10 ** rng.uniform(-300, -95)
        if reference("C", x, a, b) > SMALLEST:
            out.append(("tin", "C", x, a, b))
    return out


def variant_points():
    return (_calibration() + [("iss",) + p for p in ISSUE_POINTS]
            + [("reg",) + p[:4] for p in regression()] + _adjacent() + _tiny())


def variant_rows():
    return [[f"v{i:04d}", cls, which, bits(a), bits(b), bits(x), mp.nstr(reference(which, x, a, b), 34)]
            + [""] * 7 for i, (cls, which, x, a, b) in enumerate(variant_points(), 1)]


def kernel_points():
    """(class, tail, x, a, b): ordinary arguments, the large sums, the far tails."""
    out = []
    for a, b in ((2.5, 4.0), (12.0, 30.0), (150.0, 90.0), (600.0, 300.0), (3000.0, 5000.0),
                 (9000.0, 21000.0), (49999.0, 49999.0), (12204.0, 87795.0)):
        mean = a / (a + b)
        sd = math.sqrt(a * b / ((a + b) ** 2 * (a + b + 1.0)))
        out.append(("ordinary", "C", mean - 0.7 * sd, a, b))
        out.append(("ordinary", "S", mean + 2.0 * sd if mean + 2.0 * sd < 1 else 0.9, a, b))
        for target in (80.0, 300.0):
            x = at_log(a, b, target, False)
            if x is not None and reference("C", x, a, b) > SMALLEST:
                out.append(("far", "C", x, a, b))
    return out


def kernel_rows():
    rows = [["k001", "ctl", "empty", "", "", "", "", "", "", ""]]
    for cls, which, x, a, b in kernel_points():
        for kernel in KERNELS:
            rows.append([f"k{len(rows) + 1:03d}", cls, kernel, which, bits(a), bits(b), bits(x), "", "", ""])
    return rows


def _sig(v, digits=12):
    return float(f"{v:.{digits}g}")


@functools.lru_cache(maxsize=None)
def holdout_design():
    """(class, function, arguments) of public functions; a seed apart from the calibration."""
    rng = random.Random(SEED_HOLDOUT)
    out = []

    def add(cls, fn, *args):
        args = tuple(float(v) for v in args)
        with mp.workdps(DPS):
            ref = _references()[fn](*[mp.mpf(v) for v in args])
        if mp.isfinite(ref) and ref > mp.mpf(10) ** -290 and (cls, fn, args) not in out:
            out.append((cls, fn, args))

    def shapes(integer=False):
        n = math.exp(rng.uniform(math.log(6.0), math.log(95000.0)))
        share = rng.uniform(0.1, 0.9) if rng.random() < 0.75 else 10 ** rng.uniform(-3, -1)
        a, b = n * share, n * (1 - share)
        if integer:
            return max(1, round(a)), max(1, round(b))
        return max(0.5, _sig(a, 8)), max(0.5, _sig(b, 8))

    def place(a, b):
        upper = rng.random() < 0.5
        if rng.random() < 0.5:
            x = a / (a + b) + rng.uniform(-5, 5) * math.sqrt(a * b / ((a + b) ** 2 * (a + b + 1.0)))
            return x, x > a / (a + b)
        return at_log(a, b, rng.uniform(15.0, 400.0), upper), upper

    while sum(p[0] == "bt" for p in out) < 60:
        a, b = shapes()
        x, upper = place(a, b)
        if x is not None and 0.0 < x < 1.0 and 0.0 < _sig(x) < 1.0:
            add("bt", "Beta_Survival" if upper else "Beta_Cumulative", _sig(x), a, b)
    while sum(p[0] == "fd" for p in out) < 24:
        d1, d2 = shapes(True)
        x, upper = place(d1 / 2, d2 / 2)
        if x is not None and 0.0 < x < 1.0:
            add("fd", "F_Survival" if upper else "F_Cumulative", _sig(x / (1 - x) * d2 / d1), d1, d2)
    while sum(p[0] == "st" for p in out) < 16:
        df = round(math.exp(rng.uniform(math.log(3.0), math.log(90000.0))))
        add("st", "StudentT_Survival", _sig(rng.uniform(0.5, 15.9), 8), df)
    while sum(p[0] == "bn" for p in out) < 24:
        a, b = shapes(True)
        x, upper = place(a, b)
        if x is not None and 1e-12 < x < 1.0 and a >= 2 and b >= 2:
            n = a + b - 1
            if upper:
                add("bn", "Binomial_Cumulative", a - 1, n, _sig(x))
            else:
                add("bn", "Binomial_Survival", a - 1, n, _sig(x))
    while sum(p[0] == "nb" for p in out) < 20:
        a, b = shapes(True)
        x, upper = place(a, b)
        if x is not None and 1e-12 < x < 1.0 and b >= 2:
            add("nb", "NegativeBinomial_Survival" if upper else "NegativeBinomial_Cumulative",
                b - 1, a, _sig(x))
    for a, b in ((2.5, 7.25), (45.0, 120.0), (900.0, 300.0), (7000.0, 2500.0), (30000.0, 60000.0)):
        for p in (1e-30, 0.003, 0.6):
            add("in", "Beta_InverseCumulative", p, a, b)
    for d1, d2 in ((7, 31), (400, 900), (30000, 50000)):
        for p in (1e-20, 0.02, 0.7):
            add("in", "F_InverseCumulative", p, d1, d2)
    return out


@functools.lru_cache(maxsize=None)
def _references():
    refs = dict(S1.REFERENCE)

    def lower(x, a, b):
        return _ibeta.ibeta(x, a, b)

    def upper(x, a, b):
        return _ibeta.ibeta_upper(x, a, b)

    def quantile(p, a, b):
        """Bisection to a start in 20 digits, then Newton on Log(I) at the working precision."""
        with mp.workdps(20):
            lo, hi = mp.mpf(0), mp.mpf(1)
            for _ in range(60):
                mid = (lo + hi) / 2
                if lower(mid, a, b) < p:
                    lo = mid
                else:
                    hi = mid
        x = (lo + hi) / 2
        for _ in range(6):
            value = lower(x, a, b)
            density = mp.exp((a - 1) * mp.log(x) + (b - 1) * mp.log(1 - x) - mp.loggamma(a)
                             - mp.loggamma(b) + mp.loggamma(a + b))
            x -= mp.log(value / p) * value / density
        if abs(lower(x, a, b) / p - 1) > mp.mpf(10) ** (-mp.mp.dps + 12):
            raise SystemExit(f"the reference quantile did not settle at {p}, {a}, {b}")
        return x

    refs.update({
        "Beta_Cumulative": lower, "Beta_Survival": upper,
        "F_Cumulative": lambda x, d1, d2: lower(d1 * x / (d1 * x + d2), d1 / 2, d2 / 2),
        "F_Survival": lambda x, d1, d2: _ibeta.f_sf(x, d1, d2),
        "StudentT_Survival": lambda t, df: _ibeta.t_cdf(-t, df),
        "Binomial_Cumulative": lambda k, n, p: upper(p, k + 1, n - k),
        "Binomial_Survival": lambda k, n, p: lower(p, k + 1, n - k),
        "NegativeBinomial_Cumulative": lambda f, s, p: lower(p, s, f + 1),
        "NegativeBinomial_Survival": lambda f, s, p: upper(p, s, f + 1),
        "Beta_InverseCumulative": quantile,
        "F_InverseCumulative": lambda p, d1, d2: _f_quantile(quantile(p, d1 / 2, d2 / 2), d1, d2)})
    return refs


def _f_quantile(u, d1, d2):
    return u / (1 - u) * d2 / d1


def with_holdout(function, *args):
    """Run a function of the shared study module on this holdout and its references."""
    saved = S1.design, S1.GRID, dict(S1.REFERENCE)
    S1.design, S1.GRID = holdout_design, HOLDOUT
    S1.REFERENCE.update(_references())
    try:
        return function(*args)
    finally:
        S1.design, S1.GRID = saved[0], saved[1]
        S1.REFERENCE.clear()
        S1.REFERENCE.update(saved[2])


def overlap():
    """Points of the holdout that an earlier holdout holds: must be none."""
    earlier = set()
    for d in (S1.design, S9.S8.S7.S2.design, S9.S8.S7.S4.design, S9.S8.S7.S5.design,
              S9.S8.S7.S6.design, S9.S8.S7.design, S9.S8.design, S9.design, S10.design):
        earlier |= {(fn, args) for _, fn, args in d()}
    return [(fn, args) for _, fn, args in holdout_design() if (fn, args) in earlier]


PUBLIC_POINTS = (
    ("ctl", "Empty", ()),
    ("ctl", "NormalStandard_Cumulative", (1.3,)),
    ("ctl", "Beta_Cumulative", (0.501, 60000, 60000)),
    # ordinary arguments
    ("ordinary", "Beta_Cumulative", (0.3, 2.5, 4)),
    ("ordinary", "Beta_Cumulative", (0.27, 12, 30)),
    ("ordinary", "Beta_Survival", (0.66, 150, 90)),
    ("ordinary", "Beta_Cumulative", (0.42, 300, 400)),
    ("ordinary", "Beta_Survival", (0.38, 3000, 5000)),
    ("ordinary", "Beta_Cumulative", (0.5, 49999, 49999)),
    ("ordinary", "F_Cumulative", (1.2, 5, 9)),
    ("ordinary", "F_Survival", (1.1, 300, 900)),
    ("ordinary", "F_Survival", (1.02, 40000, 60000)),
    ("ordinary", "StudentT_Survival", (2, 30)),
    ("ordinary", "StudentT_Survival", (1.5, 900)),
    ("ordinary", "StudentT_Survival", (2.5, 50000)),
    ("ordinary", "Binomial_Cumulative", (40, 100, 0.4)),
    ("ordinary", "Binomial_Survival", (1210, 4000, 0.3)),
    ("ordinary", "Binomial_Cumulative", (24950, 50000, 0.5)),
    ("ordinary", "NegativeBinomial_Cumulative", (12, 8, 0.4)),
    ("ordinary", "NegativeBinomial_Survival", (1500, 1000, 0.4)),
    ("ordinary", "NegativeBinomial_Cumulative", (30000, 20000, 0.4)),
    # far tails
    ("far", "Beta_Cumulative", (0.02, 60, 90)),
    ("far", "Beta_Cumulative", (0.1, 1405, 8594)),
    ("far", "Beta_Survival", (0.55, 20000, 30000)),
    ("far", "F_Survival", (3, 400, 600)),
    ("far", "Binomial_Survival", (2000, 4000, 0.3)),
    ("far", "NegativeBinomial_Survival", (2600, 1000, 0.4)),
    ("far", "StudentT_Survival", (15, 900)),
    # inverses
    ("inverse", "Beta_InverseCumulative", (0.2, 2.5, 4)),
    ("inverse", "Beta_InverseCumulative", (0.01, 300, 400)),
    ("inverse", "Beta_InverseCumulative", (0.7, 20000, 30000)),
    ("inverse", "F_InverseCumulative", (0.95, 5, 9)),
    ("inverse", "F_InverseCumulative", (0.01, 300, 900)),
    ("inverse", "F_InverseCumulative", (0.5, 40000, 60000)),
    ("inverse", "StudentT_InverseCumulative", (0.975, 7)),
    ("inverse", "StudentT_InverseCumulative", (0.999, 5000)),
    ("inverse", "Binomial_InverseCumulative", (0.3, 100, 0.4)),
    ("inverse", "Binomial_InverseCumulative", (0.99, 50000, 0.5)),
    ("inverse", "NegativeBinomial_InverseCumulative", (0.3, 8, 0.4)),
    ("inverse", "NegativeBinomial_InverseCumulative", (0.99, 20000, 0.4)))


def public_rows():
    return [[f"b{i:03d}", cls, fn] + [repr(v) for v in args] + [""] * (4 - len(args)) + ["", "", ""]
            for i, (cls, fn, args) in enumerate(PUBLIC_POINTS, 1)]


def _text(fields, rows):
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(fields)
    w.writerows(rows)
    return buf.getvalue()


def grids():
    """(path, text, key columns) of every grid but the holdout."""
    return ((VARIANT, _text(VARIANT_FIELDS, variant_rows()), 7),
            (KERNEL, _text(COST_FIELDS, kernel_rows()), 7),
            (PUBLIC, _text(PUBLIC_FIELDS, public_rows()), 7))


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    status = 0
    for path, text, keys in grids():
        name = os.path.basename(path)
        if a.check:
            with open(path, encoding="utf-8-sig", newline="") as f:
                committed = [row[:keys] for row in csv.reader(f)]
            if committed != [row[:keys] for row in csv.reader(io.StringIO(text))]:
                print(f"FAIL: {name} differs from its generator; rebuild it")
                status = 1
            else:
                print(f"PASS: {name} matches its generator ({len(committed) - 1} rows)")
        else:
            with open(path, "w", encoding="utf-8", newline="") as f:
                f.write(text)
            print(f"wrote {name}: {len(text.splitlines()) - 1} rows")
    return max(status, with_holdout(S1.build, a.check))


if __name__ == "__main__":
    raise SystemExit(main())
