"""#518: build the holdout of the Beta inverse at small shapes, with references.

Seed 518. Each point draws a and b log-uniformly in [1E-5, 1E-1] and a target
quantile q0 uniformly in [0.02, 0.98]; its probability is p = I_q0(a, b)
rounded to the nearest Double, and the reference is the root of I_q(a, b) = p
at that Double, at 100 digits (reference.py). A point whose p is within 1E-12
of 0 or 1 is drawn again. The development points (the ten Beta inverse points
of the Excel floor grid with both shapes below one) are written apart and are
not part of the holdout.

    python build_holdout.py            write holdout.csv and development.csv
    python build_holdout.py --check    fail if either differs from the committed file
"""
import argparse
import csv
import io
import math
import os
import random
import struct
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import reference as R  # noqa: E402

SEED = 518
POINTS = 160
FIELDS = ["point", "p_bits", "p", "a", "b", "q", "sensitivity_per_ulp"]
DEVELOPMENT = [  # floor grid kind, p, a, b (benchmark/excel_function_map/excel_floor_grid.csv)
    ("main:L1500", 0.020391305237761687, 0.5, 0.05),
    ("main:L1501", 0.011614828246796624, 0.2, 0.01),
    ("main:L1502", 0.023229656493593247, 0.2, 0.01),
    ("main:L1503", 0.09081818114602173, 0.0001, 1e-05),
    ("main:L1504", 0.09090818114535563, 0.0001, 1e-05),
    ("holdout:L549", 0.0238030898383022, 0.3, 0.02),
    ("holdout:L550", 0.01996001125517588, 0.15, 0.008),
    ("holdout:L551", 0.03992002251035176, 0.15, 0.008),
    ("holdout:L552", 0.1297826050674942, 0.0002, 3e-05),
    ("holdout:L553", 0.1304282572233576, 0.0002, 3e-05),
]


def bits(x):
    return struct.pack(">d", x).hex().upper()


def from_bits(h):
    return struct.unpack(">d", bytes.fromhex(h))[0]


def row(point, p, a, b, guess=None):
    q = R.quantile(p, a, b, guess)
    return {"point": point, "p_bits": bits(p), "p": repr(p), "a": repr(a), "b": repr(b),
            "q": R.mp.nstr(q, 40), "sensitivity_per_ulp": f"{R.sensitivity(p, q, a, b):.6e}"}


def holdout_rows():
    rng = random.Random(SEED)
    out = []
    while len(out) < POINTS:
        a = 10.0 ** rng.uniform(-5.0, -1.0)
        b = 10.0 ** rng.uniform(-5.0, -1.0)
        q0 = rng.uniform(0.02, 0.98)
        p = float(R.forward(q0, a, b))
        if not 1e-12 < p < 1.0 - 1e-12:
            continue
        out.append(row(f"h{len(out):03d}", p, a, b, q0))
    return out


def development_rows():
    return [row(k, p, a, b) for k, p, a, b in DEVELOPMENT]


def render(rows):
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=FIELDS, lineterminator="\n")
    w.writeheader()
    w.writerows(rows)
    return buf.getvalue()


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    files = {"development.csv": render(development_rows()), "holdout.csv": render(holdout_rows())}
    for name, text in files.items():
        path = os.path.join(HERE, name)
        if a.check:
            with open(path, encoding="utf-8") as f:
                if f.read() != text:
                    print(f"FAIL: {name} differs from build_holdout.py")
                    return 1
        else:
            with open(path, "w", encoding="utf-8", newline="") as f:
                f.write(text)
    print("PASS" if a.check else "wrote development.csv and holdout.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
