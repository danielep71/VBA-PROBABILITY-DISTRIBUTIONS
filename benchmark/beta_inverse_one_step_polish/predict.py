"""#518, third attempt: the model's predictions on the fresh holdout, before any Excel.

For each of the 200 points of holdout.csv: the source (S, source_model.py)
and the rule (one-step polish, cost_model.py: variant one65536 with the pair
fraction stopped at 2^-64), their E and relative error against the reference,
and the rule's pair evaluations and fraction steps per call. Points that settle on the pair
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
import cost_model as C  # noqa: E402

D = C.D
P = C.P
STRATEGY, STOP = "one65536", 2.0 ** -64

OUT = os.path.join(HERE, "predictions.json")


def predict():
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = list(csv.DictReader(f))
    per = {"S": [], "R": []}
    evals, unmodelled = [], []
    for h in points:
        p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
        with mp.workdps(D.R.DPS):
            q = mp.mpf(h["q"])
        try:
            per["S"].append(D.measure(D.M.inverse(p, a, b), q, p, a, b))
        except (D.M.NotModelled, D.M.Failed):
            pass
        P.STATS.update(evaluations=0, fraction_steps=0)
        try:
            x = C.polish(p, a, b, STRATEGY, STOP)
        except D.M.NotModelled:
            unmodelled.append(h["point"])
            continue
        per["R"].append(D.measure(x, q, p, a, b))
        evals.append((P.STATS["evaluations"], P.STATS["fraction_steps"]))
    out = {"points": len(points), "not_modelled": unmodelled}
    for name, ms in per.items():
        es = [m["E"] for m in ms]
        out[name] = {"modelled": len(ms), "E_median": round(statistics.median(es), 3),
                     "E_max": round(max(es), 3), "E_over_1": sum(e > 1 for e in es),
                     "E_over_50": sum(e > 50 for e in es),
                     "rel_max": float(f"{max(m['rel'] for m in ms):.2e}")}
    out["R"]["pair_evaluations_max"] = max(e for e, _ in evals)
    out["R"]["pair_evaluations_over_1"] = sum(e > 1 for e, _ in evals)
    out["R"]["fraction_steps_median"] = statistics.median(s for _, s in evals)
    out["R"]["fraction_steps_max"] = max(s for _, s in evals)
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
