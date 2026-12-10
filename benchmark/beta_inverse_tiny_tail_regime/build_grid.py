"""
#361: the regime the pair reconstruction of #35 leaves to the old routine.

PROB_TryBetaInvRegularized solves for the member of the pair (x, 1 - x) that
is at most 1/2. Where the lower-tail target of that member rounds to one in
binary64 - a probability within 2^-54 of zero whose quantile lies above 1/2 -
it runs the routine it had before #35, which solves for the member near one
and forms the small one as 1 - U. This grid measures that regime in Excel.

Every row calls two things at the same binary64 arguments:

  the pair      PROB_TryBetaInvRegularized(pp, pq, pa, pb), recording both
                members, X and Y;
  the public    K_STATS_Beta_InverseCumulative(p, a, b) for func Beta, or
                K_STATS_F_InverseCumulative(p, d1, d2) for func F.

The pair arguments are those the public function passes: (p, 1 - p, a, b)
for Beta and (p, 1 - p, d1 / 2, d2 / 2) for F, formed here in binary64.

  kind beta   ten pairs of shapes, eight probabilities from 2^-54 to 1E-300
              and three controls above the regime (2^-53, 1E-15, 1E-12);
  kind f      five first and four second degrees of freedom, five
              probabilities from 2^-54 to 1E-300 and two controls.

path is "legacy" where this file predicts that the old routine answers (the
complement 1 - p rounds to one and the quantile is above 1/2) and "new"
otherwise. It is a prediction from 120-digit arithmetic, not an observation.

Columns (18). The first 14 are the design:
    point_id, kind, func, path, p_bits, a_bits, b_bits,
    pp_bits, pq_bits, pa_bits, pb_bits, ref_x, ref_y, ref_public
M_STATS_PROBDIST_BTR.bas writes the last four:
    pair_status, x_bits, y_bits, public
Arguments and observations are the 16 hexadecimal digits of the Doubles.
ref_x and ref_y = 1 - ref_x are the Beta quantile and its complement, and
ref_public the public function's quantile, to 40 digits from 120-digit
arithmetic.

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

GRID = os.path.join(HERE, "beta_inverse_tiny_tail_grid.csv")
FIELDS = ["point_id", "kind", "func", "path", "p_bits", "a_bits", "b_bits",
          "pp_bits", "pq_bits", "pa_bits", "pb_bits", "ref_x", "ref_y", "ref_public",
          "pair_status", "x_bits", "y_bits", "public"]
KEY_COLUMNS = 14
DIGITS = 120

REGIME_P = (2.0 ** -54, 1e-17, 1e-20, 1e-30, 1e-50, 1e-100, 1e-200, 1e-300)
CONTROL_P = (2.0 ** -53, 1e-15, 1e-12)
BETA_SHAPES = ((100.0, 2.0), (1000.0, 1.0), (1e4, 0.5), (1e4, 3.0), (1e6, 1.0),
               (1e8, 0.5), (1e8, 3.0), (1e10, 1.0), (1e12, 2.0), (1e15, 1.0))
F_P = (2.0 ** -54, 1e-20, 1e-50, 1e-100, 1e-300)
F_CONTROL_P = (2.0 ** -53, 1e-12)
F_D1 = (200.0, 2e4, 2e6, 2e8, 1e10)
F_D2 = (1.0, 2.0, 6.0, 20.0)


def bits(x):
    return f"{struct.unpack('>Q', struct.pack('>d', x))[0]:016X}"


def from_bits(text):
    return struct.unpack(">d", struct.pack(">Q", int(text, 16)))[0]


def points():
    rows = [("beta", "Beta", p, a, b) for (a, b), p in
            itertools.product(BETA_SHAPES, REGIME_P + CONTROL_P)]
    rows += [("f", "F", p, d1, d2) for d1, d2, p in
             itertools.product(F_D1, F_D2, F_P + F_CONTROL_P)]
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
