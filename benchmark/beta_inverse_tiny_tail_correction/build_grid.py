"""
#361 correction: the untouched holdout of the beta inverse tiny-tail regime.

Same design and columns as ../beta_inverse_tiny_tail_regime/build_grid.py,
at shapes and probabilities that grid does not use. The candidate of
PREREGISTRATION.md is judged on it; it was written before any candidate ran.

  kind beta   eight pairs of shapes, seven probabilities from 1E-18 to
              1E-307 and two controls (1E-14, 1E-10);
  kind f      five first and three second degrees of freedom, five
              probabilities from 1E-18 to 1E-307 and one control (1E-14);
  kind diag   the Beta point of the regime grid that raised a runtime fault
              (row b097: p = 1E-15, shapes 1E12 and 2) and four neighbours.
              Diagnostic only: reported, never part of the holdout verdict.

path is "legacy" where the routine before the correction answers with its
old loop (the complement 1 - p rounds to one and the quantile is above 1/2)
and "new" otherwise, predicted from 120-digit arithmetic.

Columns (18). The first 14 are the design:
    point_id, kind, func, path, p_bits, a_bits, b_bits,
    pp_bits, pq_bits, pa_bits, pb_bits, ref_x, ref_y, ref_public
M_STATS_PROBDIST_BTH.bas writes the last four:
    pair_status, x_bits, y_bits, public

Run:
    python3 build_grid.py --write   (only when the file is absent)
    python3 build_grid.py --check   (the committed file is the design)
"""
import argparse
import csv
import io
import itertools
import os
import struct
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import _ibeta as oracle  # noqa: E402

GRID = os.path.join(HERE, "beta_inverse_tiny_tail_holdout_grid.csv")
FIELDS = ["point_id", "kind", "func", "path", "p_bits", "a_bits", "b_bits",
          "pp_bits", "pq_bits", "pa_bits", "pb_bits", "ref_x", "ref_y", "ref_public",
          "pair_status", "x_bits", "y_bits", "public"]
KEY_COLUMNS = 14
DIGITS = 120

REGIME_P = (1e-18, 1e-25, 1e-40, 1e-80, 1e-150, 1e-250, 1e-307)
CONTROL_P = (1e-14, 1e-10)
BETA_SHAPES = ((300.0, 1.5), (3000.0, 2.0), (3e4, 0.75), (3e5, 4.0), (3e7, 1.0),
               (3e9, 2.5), (3e11, 1.5), (3e14, 0.75))
F_P = (1e-18, 1e-40, 1e-150, 1e-250, 1e-307)
F_CONTROL_P = (1e-14,)
F_D1 = (500.0, 5e4, 5e6, 5e8, 5e9)
F_D2 = (3.0, 8.0, 40.0)
DIAG = ((1e-15, 1e12, 2.0), (5e-16, 1e12, 2.0), (2e-15, 1e12, 2.0),
        (1e-14, 1e12, 2.0), (1e-15, 1e12, 3.0))


def bits(x):
    return f"{struct.unpack('>Q', struct.pack('>d', x))[0]:016X}"


def from_bits(text):
    return struct.unpack(">d", struct.pack(">Q", int(text, 16)))[0]


def points():
    rows = [("beta", "Beta", p, a, b) for (a, b), p in
            itertools.product(BETA_SHAPES, REGIME_P + CONTROL_P)]
    rows += [("f", "F", p, d1, d2) for d1, d2, p in
             itertools.product(F_D1, F_D2, F_P + F_CONTROL_P)]
    rows += [("diag", "Beta", p, a, b) for p, a, b in DIAG]
    return rows


def row(kind, func, p, a, b):
    q = 1.0 - p
    pa, pb = (a, b) if func == "Beta" else (0.5 * a, 0.5 * b)
    with mp.workdps(DIGITS):
        x = oracle.beta_invcdf(mp.mpf(p), mp.mpf(pa), mp.mpf(pb))
        y = 1 - x
        half = oracle.ibeta(mp.mpf(1) / 2, mp.mpf(pa), mp.mpf(pb))
        public = x if func == "Beta" else mp.mpf(b) / mp.mpf(a) * x / y
        legacy = q == 1.0 and mp.mpf(p) > half
        refs = [mp.nstr(v, 40) for v in (x, y, public)]
    return {"kind": kind, "func": func, "path": "legacy" if legacy else "new",
            "p_bits": bits(p), "a_bits": bits(a), "b_bits": bits(b),
            "pp_bits": bits(p), "pq_bits": bits(q), "pa_bits": bits(pa), "pb_bits": bits(pb),
            "ref_x": refs[0], "ref_y": refs[1], "ref_public": refs[2]}


def build():
    out, counts = [], {}
    for kind, func, p, a, b in points():
        n = counts.get(kind, 0)
        counts[kind] = n + 1
        r = row(kind, func, p, a, b)
        r["point_id"] = f"{kind[0]}{n:03d}"
        out.append(r)
    return out


def render(rows):
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=FIELDS, lineterminator="\n", restval="")
    writer.writeheader()
    writer.writerows(rows)
    return buf.getvalue()


def identity(text):
    return [r[:KEY_COLUMNS] for r in csv.reader(io.StringIO(text))]


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    mode = ap.add_mutually_exclusive_group(required=True)
    mode.add_argument("--write", action="store_true")
    mode.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = render(build())
    if a.check:
        with open(GRID, encoding="utf-8") as handle:
            if identity(handle.read()) != identity(text):
                print("FAIL: the identity columns of the grid differ from a fresh build")
                return 1
    elif os.path.exists(GRID):
        print(f"refusing: {GRID} exists; it may hold observations. Use --check.")
        return 1
    else:
        with open(GRID, "w", encoding="utf-8", newline="") as handle:
            handle.write(text)
    rows = identity(text)[1:]
    legacy = sum(r[3] == "legacy" for r in rows)
    print(f"{'PASS' if a.check else 'wrote'}: {len(rows)} rows, {legacy} predicted on the old routine")
    return 0


if __name__ == "__main__":
    sys.exit(main())
