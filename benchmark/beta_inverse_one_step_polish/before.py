"""#518, third attempt: the source of before on the fresh holdout and the
cost grid, as exported by Excel run 47532871270 on the registration commit.

    python before.py          print the figures, write before.json
    python before.py --check  fail if before.json differs from the grids
"""
import json
import os
import statistics
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import judge as J  # noqa: E402

SECOND = J.SECOND


def figures():
    rows = J.judge_holdout(os.path.join(HERE, "holdout.csv"), os.path.join(J.BENCH, J.FRESH), "z")
    out = {}
    for side in ("library", "excel"):
        ms = [r[side] for r in rows if r[side] is not None]
        es = [m["E"] for m in ms]
        out[side] = {"answered": len(ms), "E_median": round(statistics.median(es), 3),
                     "E_max": round(max(es), 3), "E_over_1": sum(e > 1 for e in es),
                     "rel_max": float(f"{max(m['rel'] for m in ms):.2e}")}
    out["library"]["behind_excel_above_floor"] = sum(r["inferior"] for r in rows)
    out["library"]["steps_from_nearest"] = {str(k): sum(r["steps"] == k for r in rows) for k in (0, 1, 2)}
    cost = J.SECOND.FIRST.rows(os.path.join(J.BENCH, J.COST))
    empty = next(float(r["us_per_call"]) for r in cost if r["function"] == "Empty")
    net = [float(r["us_per_call"]) - empty for r in cost if r["class"] == "#518"]
    out["cost_us_per_call_net"] = {"points": len(net), "median": round(statistics.median(net), 3),
                                   "max": round(max(net), 3)}
    return out


def main(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    path = os.path.join(HERE, "before.json")
    out = figures()
    text = json.dumps(out, indent=1, sort_keys=True) + "\n"
    if "--check" in argv:
        with open(path, encoding="utf-8") as f:
            ok = f.read() == text
        print("PASS" if ok else "FAIL", "before.json")
        return 0 if ok else 1
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
