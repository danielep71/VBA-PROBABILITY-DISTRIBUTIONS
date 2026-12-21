"""#518: judge the Excel export of the study's holdout (study export xbi_tiny).

For each of the 160 points: the library's value and BETA.INV's, measured in
Excel, against the reference at 100 digits; their relative error and E, the
error in units in the last place of p (see RESULT.md). It also counts the
points where the library is behind Excel above the floor of 1E-12, as
floor_check.py would.

    python evaluate_excel.py                 the committed grid
    python evaluate_excel.py --grid FILE     an artifact's copy, before it is applied
"""
import argparse
import csv
import math
import os
import statistics
import struct
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import reference as R  # noqa: E402

GRID = os.path.join(HERE, "..", "excel_function_map", "beta_inverse_tiny_shape_holdout_grid.csv")
FLOOR = 1e-12


def value(bits):
    bits = (bits or "").strip()
    return struct.unpack(">d", bytes.fromhex(bits))[0] if len(bits) == 16 else None


def judge(path):
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = {f"b{r['point'][1:]}a": r for r in csv.DictReader(f)}
    with open(path, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    out = []
    for r in rows:
        h = points[r["point_id"]]
        p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
        with mp.workdps(R.DPS):
            q = mp.mpf(h["q"])
            f_q = R.density(q, a, b)
            sides = {}
            for name, bits in (("library", r["observed_kstats"]), ("excel", r["observed_excel"])):
                x = value(bits)
                if x is None:
                    sides[name] = None
                    continue
                sides[name] = {"rel": float(abs(mp.mpf(x) / q - 1)),
                               "E": float(abs(mp.mpf(x) - q) * f_q / mp.mpf(math.ulp(p)))}
        lib, xl = sides["library"], sides["excel"]
        inferior = (lib is not None and xl is not None
                    and xl["rel"] < lib["rel"] and lib["rel"] > FLOOR)
        out.append({"point": h["point"], "library": lib, "excel": xl, "inferior": inferior})
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--grid", default=GRID)
    a = ap.parse_args(argv)
    res = judge(a.grid)
    blank = sum(1 for r in res if r["library"] is None and r["excel"] is None)
    if blank == len(res):
        print("FAIL: the grid holds no observation: export it first")
        return 1
    for side in ("library", "excel"):
        ok = [r[side] for r in res if r[side] is not None]
        es = [m["E"] for m in ok]
        print(f"{side:8s} answered {len(ok):3d} of {len(res)}  E median {statistics.median(es):7.2f}"
              f"  E max {max(es):9.2f}  E>2 {sum(e > 2 for e in es):3d}"
              f"  rel max {max(m['rel'] for m in ok):.2e}")
    inferior = [r for r in res if r["inferior"]]
    print(f"library behind Excel above {FLOOR:g}: {len(inferior)}")
    for r in sorted(inferior, key=lambda r: -r["library"]["rel"])[:10]:
        print(f"  {r['point']}  library {r['library']['rel']:.2e}  Excel {r['excel']['rel']:.2e}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
