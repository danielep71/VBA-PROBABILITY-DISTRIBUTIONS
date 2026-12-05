"""#518, second attempt: the fresh holdout, its Excel grid and the cost grid.

Seed 51802, drawn as the first attempt's (seed 51801), whose holdout and the
study's (seed 518) are now development evidence (DEVELOPMENT.md). 200 points:
a and b log-uniform in [1E-5, 0.125] (so a + b <= 0.25), a target quantile q0
uniform in [0.02, 0.98], p = I_q0(a, b) rounded to a Double; a point with p
within 1E-12 of 0 or 1 is drawn again. The reference is the root at the
binary64 p, a and b at 100 digits (../beta_inverse_tiny_shape_study/reference.py).

The Excel grid has the format of the floor grid, every argument as #X and its
16 hexadecimal digits (study export xbi_pol). The cost grid has the format of
../pair_route_cost/ (study export xbc_cost): the timing loop alone, then every
tenth point of the holdout (20), the time per call of K_STATS_Beta_InverseCumulative.

    python build.py            write holdout.csv and both grids (keeping observations)
    python build.py --check    fail if any differs from this generator
"""
import argparse
import csv
import io
import os
import random
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
STUDY = os.path.join(BENCH, "beta_inverse_tiny_shape_study")
sys.path.insert(0, STUDY)
import reference as R  # noqa: E402

SEED = 51802
POINTS = 200
COST_EVERY = 10
HOLDOUT = os.path.join(HERE, "holdout.csv")
GRID = os.path.join(BENCH, "excel_function_map", "beta_inverse_pair_polish_grid.csv")
COST = os.path.join(BENCH, "pair_route_cost", "beta_inverse_cost_grid.csv")
FIELDS = ["point", "p_bits", "p", "a", "b", "q", "sensitivity_per_ulp"]
GRID_FIELDS = ["point_id", "kind", "excel_formula", "kstats_call", "reference",
               "observed_excel", "observed_kstats"]
COST_FIELDS = ["point_id", "class", "function", "arg1", "arg2", "arg3", "arg4",
               "calls", "us_per_call", "note"]


def bits(x):
    return struct.pack(">d", float(x)).hex().upper()


def holdout_rows():
    rng = random.Random(SEED)
    out = []
    while len(out) < POINTS:
        a = 10.0 ** rng.uniform(-5.0, -0.903089986991944)   # 0.125
        b = 10.0 ** rng.uniform(-5.0, -0.903089986991944)
        q0 = rng.uniform(0.02, 0.98)
        p = float(R.forward(q0, a, b))
        if not 1e-12 < p < 1.0 - 1e-12:
            continue
        q = R.quantile(p, a, b, q0)
        out.append({"point": f"g{len(out):03d}", "p_bits": bits(p), "p": repr(p), "a": repr(a),
                    "b": repr(b), "q": R.mp.nstr(q, 40),
                    "sensitivity_per_ulp": f"{R.sensitivity(p, q, a, b):.6e}"})
    return out


def render(rows, fields):
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=fields, lineterminator="\n")
    w.writeheader()
    w.writerows(rows)
    return buf.getvalue()


def grid_rows(points):
    out = []
    for r in points:
        args = ";".join("#X" + bits(r[k]) for k in ("p", "a", "b"))
        out.append({"point_id": f"y{r['point'][1:]}a", "kind": f"bp:{r['point']}:Beta_InverseCumulative",
                    "excel_formula": f"BETA.INV({args})",
                    "kstats_call": f"K_STATS_Beta_InverseCumulative({args})",
                    "reference": r["q"], "observed_excel": "", "observed_kstats": ""})
    return out


def cost_rows(points):
    """The timing loop alone, then every COST_EVERY-th point; arguments in the
    exponent form VBA's Val reads (17 significant digits)."""
    out = [{"point_id": "e000", "class": "ctl", "function": "Empty", "arg1": "", "arg2": "",
            "arg3": "", "arg4": "", "calls": "", "us_per_call": "", "note": ""}]
    for r in points[::COST_EVERY]:
        out.append({"point_id": f"k{r['point'][1:]}", "class": "#518",
                    "function": "Beta_InverseCumulative",
                    "arg1": f"{float(r['p']):.16E}", "arg2": f"{float(r['a']):.16E}",
                    "arg3": f"{float(r['b']):.16E}", "arg4": "",
                    "calls": "", "us_per_call": "", "note": ""})
    return out


def keep(path, text, keys):
    """The new grid with the committed observations of every row whose keys are unchanged."""
    if not os.path.exists(path):
        return text
    with open(path, encoding="utf-8") as f:
        kept = {tuple(line.split(",")[:keys]): line for line in f.read().splitlines()}
    return "\n".join(kept.get(tuple(l.split(",")[:keys]), l) for l in text.splitlines()) + "\n"


def same_keys(path, text, keys):
    with open(path, encoding="utf-8") as f:
        return [l.split(",")[:keys] for l in f.read().splitlines()] == \
            [l.split(",")[:keys] for l in text.splitlines()]


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    points = holdout_rows()
    holdout = render(points, FIELDS)
    grid = render(grid_rows(points), GRID_FIELDS)
    cost = render(cost_rows(points), COST_FIELDS)
    if a.check:
        with open(HOLDOUT, encoding="utf-8") as f:
            ok = f.read() == holdout
        ok = ok and same_keys(GRID, grid, 5) and same_keys(COST, cost, 7)
        print("PASS" if ok else "FAIL: holdout.csv or a grid differs from build.py")
        return 0 if ok else 1
    merged_grid = keep(GRID, grid, 5)        # before either grid is opened for writing
    merged_cost = keep(COST, cost, 7)
    with open(HOLDOUT, "w", encoding="utf-8", newline="") as f:
        f.write(holdout)
    with open(GRID, "w", encoding="utf-8", newline="") as f:
        f.write(merged_grid)
    with open(COST, "w", encoding="utf-8", newline="") as f:
        f.write(merged_cost)
    print(f"wrote holdout.csv ({len(points)} points), the Excel grid and the cost grid "
          f"({len(points[::COST_EVERY])} points)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
