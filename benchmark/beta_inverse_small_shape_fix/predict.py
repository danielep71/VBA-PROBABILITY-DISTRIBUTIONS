"""#518 fix: the predictions of the registration, from the Python model.

On the fresh holdout (holdout.csv): the source (S) and the rule (C3: R1 and
R2 of PREREGISTRATION.md, source_model.py of the study with small_factor and
direct_matched_tail), E and relative error against the references, and the
operation counts per call. Written before any Excel measurement of the holdout.

    python predict.py            write predictions.json and print the summary
    python predict.py --check    fail if predictions.json differs
"""
import argparse
import csv
import json
import math
import os
import statistics
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
STUDY = os.path.join(HERE, "..", "beta_inverse_tiny_shape_study")
sys.path.insert(0, STUDY)
import reference as R  # noqa: E402
import source_model as M  # noqa: E402

OUT = os.path.join(HERE, "predictions.json")
VARIANTS = {"S": {}, "C3": {"small_factor": True, "direct_matched_tail": True}}


def run():
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = list(csv.DictReader(f))
    out = {}
    for name, flags in VARIANTS.items():
        es, rels, failed = [], [], []
        counts = {k: 0 for k in M.COUNTS}
        for r in points:
            p, a, b = float(r["p"]), float(r["a"]), float(r["b"])
            for k in M.COUNTS:
                M.COUNTS[k] = 0
            try:
                x = M.inverse(p, a, b, **flags)
            except (M.NotModelled, M.Failed) as exc:
                failed.append(f"{r['point']}: {exc}")
                continue
            for k in M.COUNTS:
                counts[k] += M.COUNTS[k]
            with mp.workdps(R.DPS):
                q = mp.mpf(r["q"])
                rels.append(float(abs(mp.mpf(x) / q - 1)))
                es.append(float(abs(mp.mpf(x) - q) * R.density(q, a, b) / mp.mpf(math.ulp(p))))
        n = len(es)
        out[name] = {"answered": n, "not_answered": failed,
                     "E_median": round(statistics.median(es), 2), "E_max": round(max(es), 2),
                     "E_over_2": sum(e > 2 for e in es), "E_over_50": sum(e > 50 for e in es),
                     "rel_max": float(f"{max(rels):.3g}"),
                     "per_call": {k: round(v / n, 2) for k, v in counts.items()}}
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    res = run()
    text = json.dumps(res, indent=1) + "\n"
    if a.check:
        with open(OUT, encoding="utf-8") as f:
            ok = f.read() == text
        print("PASS" if ok else "FAIL: predictions.json differs from predict.py")
        return 0 if ok else 1
    with open(OUT, "w", encoding="utf-8", newline="") as f:
        f.write(text)
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
