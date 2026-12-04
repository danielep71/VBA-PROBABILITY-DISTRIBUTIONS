"""#518 fix: the fresh holdout of the registered rule, its references and its Excel grid.

Seed 51801, independent of the study's holdout (seed 518), which shaped the
rule and is now development evidence. 200 points: a and b log-uniform in
[1E-5, 0.125] (so a + b <= 0.25, the region of the rule), a target quantile q0
uniform in [0.02, 0.98], p = I_q0(a, b) rounded to a Double; a point with p
within 1E-12 of 0 or 1 is drawn again. The reference is the root at the binary64
p, a and b at 100 digits (../beta_inverse_tiny_shape_study/reference.py).

The Excel grid has the format of the floor grid: BETA.INV and the library call
with every argument as #X and its 16 hexadecimal digits (study export xbi_fix).

    python build.py            write holdout.csv and the Excel grid (keeping observations)
    python build.py --check    fail if either differs from this generator
"""
import argparse
import csv
import io
import os
import random
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
STUDY = os.path.join(HERE, "..", "beta_inverse_tiny_shape_study")
sys.path.insert(0, STUDY)
import reference as R  # noqa: E402

SEED = 51801
POINTS = 200
HOLDOUT = os.path.join(HERE, "holdout.csv")
GRID = os.path.join(HERE, "..", "excel_function_map", "beta_inverse_small_shape_fix_grid.csv")
FIELDS = ["point", "p_bits", "p", "a", "b", "q", "sensitivity_per_ulp"]
GRID_FIELDS = ["point_id", "kind", "excel_formula", "kstats_call", "reference",
               "observed_excel", "observed_kstats"]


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
        out.append({"point": f"f{len(out):03d}", "p_bits": bits(p), "p": repr(p), "a": repr(a),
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
        out.append({"point_id": f"x{r['point'][1:]}a", "kind": f"bf:{r['point']}:Beta_InverseCumulative",
                    "excel_formula": f"BETA.INV({args})",
                    "kstats_call": f"K_STATS_Beta_InverseCumulative({args})",
                    "reference": r["q"], "observed_excel": "", "observed_kstats": ""})
    return out


def keep_observations(text):
    """The new grid with the committed observations of every unchanged row."""
    if not os.path.exists(GRID):
        return text
    with open(GRID, encoding="utf-8") as f:
        kept = {tuple(line.split(",")[:5]): line for line in f.read().splitlines()}
    return "\n".join(kept.get(tuple(l.split(",")[:5]), l) for l in text.splitlines()) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    points = holdout_rows()
    holdout = render(points, FIELDS)
    grid = render(grid_rows(points), GRID_FIELDS)
    if a.check:
        with open(HOLDOUT, encoding="utf-8") as f:
            ok = f.read() == holdout
        with open(GRID, encoding="utf-8") as f:
            ok = ok and [l.split(",")[:5] for l in f.read().splitlines()] == \
                [l.split(",")[:5] for l in grid.splitlines()]
        print("PASS" if ok else "FAIL: holdout.csv or the Excel grid differs from build.py")
        return 0 if ok else 1
    merged = keep_observations(grid)          # before the grid is opened for writing
    with open(HOLDOUT, "w", encoding="utf-8", newline="") as f:
        f.write(holdout)
    with open(GRID, "w", encoding="utf-8", newline="") as f:
        f.write(merged)
    print(f"wrote holdout.csv ({len(points)} points) and the Excel grid")
    return 0


if __name__ == "__main__":
    sys.exit(main())
