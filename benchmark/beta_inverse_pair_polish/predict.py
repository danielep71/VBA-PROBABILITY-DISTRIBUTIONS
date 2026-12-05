"""#518, second attempt: the model's predictions on the fresh holdout, before any Excel.

For each of the 200 points of holdout.csv: the source (S, source_model.py)
and the rule (C4, develop.py), their E and relative error against the
reference, and C4's pair evaluations per call. Points that settle on the pair
loop of #359 are not modelled and are counted apart.

    python predict.py           write predictions.json and print it
    python predict.py --check   fail if predictions.json differs
"""
import argparse
import csv
import json
import os
import statistics
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import develop as D  # noqa: E402

OUT = os.path.join(HERE, "predictions.json")


def predict():
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = list(csv.DictReader(f))
    per = {"S": [], "C4": []}
    evals, unmodelled = [], []
    for h in points:
        p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
        with mp.workdps(D.R.DPS):
            q = mp.mpf(h["q"])
        try:
            per["S"].append(D.measure(D.M.inverse(p, a, b), q, p, a, b))
        except (D.M.NotModelled, D.M.Failed):
            pass
        x, start, n = D.c4(p, a, b)
        if x is None:
            unmodelled.append(h["point"])
            continue
        per["C4"].append(D.measure(x, q, p, a, b))
        evals.append(n)
    out = {"points": len(points), "not_modelled": unmodelled}
    for name, ms in per.items():
        es = [m["E"] for m in ms]
        out[name] = {"modelled": len(ms), "E_median": round(statistics.median(es), 3),
                     "E_max": round(max(es), 3), "E_over_1": sum(e > 1 for e in es),
                     "E_over_50": sum(e > 50 for e in es),
                     "rel_max": float(f"{max(m['rel'] for m in ms):.2e}")}
    out["C4"]["pair_evaluations_median"] = statistics.median(evals)
    out["C4"]["pair_evaluations_max"] = max(evals)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    text = json.dumps(predict(), indent=1, sort_keys=True) + "\n"
    if a.check:
        with open(OUT, encoding="utf-8") as f:
            ok = f.read() == text
        print("PASS" if ok else "FAIL: predictions.json differs from predict.py")
        return 0 if ok else 1
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
