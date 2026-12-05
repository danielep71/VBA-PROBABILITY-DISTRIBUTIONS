"""
The grid of the pair route cost study: public functions and arguments whose
time per call is measured in Excel, on the source of before the pair rules and
on the source of now.

Each row is point_id, class, function, arg1 to arg4, then three measurement
columns the exporter fills: calls, us_per_call and note. A class is "ctl"
(a route no pair rule changed, to compare the two runs) or the issue whose
rule serves the row.

    python build_grid.py           write pair_route_cost_grid.csv (blank measurements)
    python build_grid.py --check   fail if the committed grid's keys differ
"""
import argparse
import csv
import io
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
GRID = os.path.join(HERE, "pair_route_cost_grid.csv")
FIELDS = ("point_id", "class", "function", "arg1", "arg2", "arg3", "arg4",
          "calls", "us_per_call", "note")
KEYS = 7

# (class, function, arguments)
POINTS = (
    # the timing loop alone, and routes no pair rule changed
    ("ctl", "Empty", ()),
    ("ctl", "NormalStandard_Cumulative", (1.3,)),
    ("ctl", "Beta_Cumulative", (0.3, 2.5, 4)),
    ("ctl", "Beta_Cumulative", (0.42, 300, 400)),
    ("ctl", "Binomial_Cumulative", (40, 100, 0.4)),
    ("ctl", "StudentT_Survival", (2, 30)),
    ("ctl", "StudentT_Survival", (16, 1000)),
    ("ctl", "StudentT_Survival", (16, 50000)),
    ("ctl", "Beta_Cumulative", (0.5, 49999, 49999)),
    # #498: the Loader deviance as a pair
    ("#498", "Poisson_PMF", (3, 2.5)),
    ("#498", "Poisson_PMF", (120, 100)),
    ("#498", "Poisson_PMF", (1002000, 1000000)),
    ("#498", "Binomial_PMF", (4, 10, 0.3)),
    ("#498", "Binomial_PMF", (60, 200, 0.25)),
    ("#498", "Binomial_PMF", (4990000, 10000000, 0.5)),
    ("#498", "Gamma_Density", (2.5, 3, 1)),
    ("#498", "Gamma_Density", (90, 100, 1)),
    ("#498", "Gamma_Density", (1020000, 1000000, 1)),
    # #501: the Beta, F and Student t densities
    ("#501", "Beta_Density", (0.3, 2.5, 4)),
    ("#501", "Beta_Density", (0.42, 300, 400)),
    ("#501", "Beta_Density", (0.5003, 1000000, 1000000)),
    ("#501", "F_Density", (1.2, 5, 9)),
    ("#501", "F_Density", (0.9, 300, 900)),
    ("#501", "F_Density", (1.001, 1000000, 2000000)),
    ("#501", "StudentT_Density", (1.5, 7)),
    ("#501", "StudentT_Density", (5, 1000)),
    ("#501", "StudentT_Density", (20, 1000000)),
    # #496: the Hypergeometric mass
    ("#496", "Hypergeometric_PMF", (3, 10, 20, 50)),
    ("#496", "Hypergeometric_PMF", (120, 500, 2000, 9000)),
    ("#496", "Hypergeometric_PMF", (40000, 100000, 400000, 1000000)),
    # #504: the Negative Binomial and Geometric mass
    ("#504", "NegativeBinomial_PMF", (4, 3, 0.4)),
    ("#504", "NegativeBinomial_PMF", (300, 200, 0.4)),
    ("#504", "NegativeBinomial_PMF", (21622, 150000, 0.9)),
    ("#504", "Geometric_PMF", (3, 0.2)),
    ("#504", "Geometric_PMF", (5000, 0.002)),
    # #365: the Student t tail beyond |t| = 16
    ("#365", "StudentT_Survival", (20, 30)),
    ("#365", "StudentT_Survival", (20, 1000)),
    ("#365", "StudentT_Survival", (24, 50000)),
    ("#365", "StudentT_Survival", (40, 1999)),
    # #495: the incomplete beta from A + B = 1E5
    ("#495", "Beta_Cumulative", (0.5, 60000, 60000)),
    ("#495", "Beta_Cumulative", (0.5, 1000000, 1000000)),
    ("#495", "Beta_Cumulative", (0.5021, 1000000, 1000000)),
    ("#495", "Beta_Cumulative", (0.5, 50000000, 50000000)),
    ("#495", "Beta_Survival", (0.5003, 50000000, 50000000)),
    ("#495", "Binomial_Cumulative", (125000, 250000, 0.5)),
    ("#495", "Binomial_Cumulative", (5000000, 10000000, 0.5)),
    ("#495", "Binomial_Survival", (5004800, 10000000, 0.5)),
    ("#495", "NegativeBinomial_Cumulative", (554000, 5000000, 0.9)),
    ("#495", "F_Cumulative", (1, 200000, 300000)),
    ("#495", "F_Cumulative", (1, 100000000, 100000000)),
    ("#495", "F_Survival", (1.0008, 100000000, 100000000)),
)


def rows():
    out = []
    for index, (cls, fn, args) in enumerate(POINTS, 1):
        tokens = [repr(float(a)) if isinstance(a, float) else str(a) for a in args]
        tokens += [""] * (4 - len(tokens))
        out.append([f"c{index:03d}", cls, fn, *tokens, "", "", ""])
    return out


def render():
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(FIELDS)
    for r in rows():
        if any("," in field for field in r):
            raise SystemExit(f"a field holds a comma: {r}")
        w.writerow(r)
    return buf.getvalue()


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = render()
    if a.check:
        with open(GRID, encoding="utf-8") as f:
            committed = [line.split(",")[:KEYS] for line in f.read().splitlines()]
        if committed != [line.split(",")[:KEYS] for line in text.splitlines()]:
            print("FAIL: pair_route_cost_grid.csv differs from its generator; rebuild it")
            return 1
        print(f"PASS: pair_route_cost_grid.csv matches its generator ({len(POINTS)} points)")
        return 0
    with open(GRID, "w", encoding="utf-8", newline="") as f:
        f.write(text)
    print(f"wrote {os.path.basename(GRID)}: {len(POINTS)} points")
    return 0


if __name__ == "__main__":
    sys.exit(main())
