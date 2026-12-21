"""
The cost of the pair routes: the two exports of the grid, compared.

pair_route_cost_before.csv is the grid as Excel measured it on the source of
before the pair rules; pair_route_cost_pairs.csv, on the source with the pair
rules at every argument (evidence 82f2756). pair_route_cost_grid.csv is the
live grid, exported again by later waves (#513). Each
time is the fastest of three rounds; the time of the timing loop alone (the
row Empty of the same export) is subtracted from every other row.

    python analyze.py           write cost_result.json and print the table
    python analyze.py --check   fail if cost_result.json differs from the two exports
"""
import argparse
import csv
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BEFORE = os.path.join(HERE, "pair_route_cost_before.csv")
AFTER = os.path.join(HERE, "pair_route_cost_pairs.csv")
OUT = os.path.join(HERE, "cost_result.json")
KEYS = ("point_id", "class", "function", "arg1", "arg2", "arg3", "arg4")
CLASSES = ("ctl", "#498", "#501", "#496", "#504", "#365", "#495")


def read(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def net(rows):
    """{point_id: microseconds per call less the timing loop}; exits on a bad row."""
    empty = None
    for r in rows:
        if r["note"] != "ok=1" or not r["us_per_call"]:
            raise SystemExit(f"FAIL: row {r['point_id']} holds no measurement: export the grid")
        if r["function"] == "Empty":
            empty = float(r["us_per_call"])
    if empty is None:
        raise SystemExit("FAIL: the grid has no Empty row")
    return {r["point_id"]: float(r["us_per_call"]) - empty for r in rows}, empty


def compare(before, after):
    if [[r[k] for k in KEYS] for r in before] != [[r[k] for k in KEYS] for r in after]:
        raise SystemExit("FAIL: the two exports do not hold the same rows")
    b, b_empty = net(before)
    a, a_empty = net(after)
    points = []
    for r in after:
        if r["function"] == "Empty":
            continue
        k = r["point_id"]
        args = [r[f"arg{i}"] for i in range(1, 5) if r[f"arg{i}"]]
        points.append({"point_id": k, "class": r["class"],
                       "call": f"{r['function']}({'; '.join(args)})",
                       "before_us": round(b[k], 3), "after_us": round(a[k], 3),
                       "ratio": round(a[k] / b[k], 2)})
    classes = {}
    for cls in CLASSES:
        rows = [p for p in points if p["class"] == cls]
        if not rows:
            continue
        classes[cls] = {"points": len(rows),
                        "before_us": [min(p["before_us"] for p in rows),
                                      max(p["before_us"] for p in rows)],
                        "after_us": [min(p["after_us"] for p in rows),
                                     max(p["after_us"] for p in rows)],
                        "ratio": [min(p["ratio"] for p in rows), max(p["ratio"] for p in rows)]}
    return {"empty_us": {"before": b_empty, "after": a_empty}, "classes": classes,
            "points": points}


def render(result):
    return json.dumps(result, indent=1) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    result = compare(read(BEFORE), read(AFTER))
    text = render(result)
    if a.check:
        with open(OUT, encoding="utf-8") as f:
            if f.read() != text:
                print("FAIL: cost_result.json differs from the two exports; run analyze.py")
                return 1
        print(f"PASS: cost_result.json follows the two exports ({len(result['points'])} points)")
        return 0
    with open(OUT, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)
    for cls, c in result["classes"].items():
        print(f"  {cls:5s} {c['points']:>2} points  before {c['before_us'][0]:9.2f} to "
              f"{c['before_us'][1]:9.2f}  after {c['after_us'][0]:10.2f} to "
              f"{c['after_us'][1]:10.2f}  ratio {c['ratio'][0]:7.2f} to {c['ratio'][1]:7.2f}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
