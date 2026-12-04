"""#518: the Excel grid of the study's holdout, in the format of the floor grid.

Each of the 160 holdout points (holdout.csv) becomes one row: BETA.INV and the
library call at the same binary64 p, a and b, every argument written as #X and
the 16 hexadecimal digits of its Double. The exporter
(M_STATS_PROBDIST_XFM.Export_BetaInverseTinyShapeHoldout, study export xbi_tiny)
passes such an argument through a cell, so both sides see the exact Double.

    python build_excel_grid.py            write the grid, keeping committed observations
    python build_excel_grid.py --check    fail if the committed grid's keys differ
"""
import argparse
import csv
import io
import os
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
GRID = os.path.join(HERE, "..", "excel_function_map", "beta_inverse_tiny_shape_holdout_grid.csv")
FIELDS = ["point_id", "kind", "excel_formula", "kstats_call", "reference",
          "observed_excel", "observed_kstats"]


def exact(x):
    return "#X" + struct.pack(">d", float(x)).hex().upper()


def render():
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = list(csv.DictReader(f))
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(FIELDS)
    for r in points:
        args = ";".join(exact(r[k]) for k in ("p", "a", "b"))
        w.writerow([f"b{r['point'][1:]}a", f"bi:{r['point']}:Beta_InverseCumulative",
                    f"BETA.INV({args})", f"K_STATS_Beta_InverseCumulative({args})",
                    r["q"], "", ""])
    return buf.getvalue()


def keep_observations(text):
    if not os.path.exists(GRID):
        return text
    with open(GRID, encoding="utf-8") as f:
        kept = {tuple(line.split(",")[:5]): line for line in f.read().splitlines()}
    return "\n".join(kept.get(tuple(l.split(",")[:5]), l) for l in text.splitlines()) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = render()
    if a.check:
        with open(GRID, encoding="utf-8") as f:
            committed = [line.split(",")[:5] for line in f.read().splitlines()]
        if committed != [line.split(",")[:5] for line in text.splitlines()]:
            print("FAIL: beta_inverse_tiny_shape_holdout_grid.csv differs from build_excel_grid.py")
            return 1
        print(f"PASS: the Excel grid matches its generator ({len(committed) - 1} rows)")
        return 0
    # Merge first: opening the grid for writing truncates it.
    merged = keep_observations(text)
    with open(GRID, "w", encoding="utf-8", newline="") as f:
        f.write(merged)
    print("wrote", os.path.relpath(GRID, HERE))
    return 0


if __name__ == "__main__":
    sys.exit(main())
