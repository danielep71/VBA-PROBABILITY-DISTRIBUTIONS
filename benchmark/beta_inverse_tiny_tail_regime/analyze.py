"""
#361: judge the Excel export of beta_inverse_tiny_tail_grid.csv
(PREREGISTRATION.md).

For every row: the relative error of X, of Y and of the public result
against the 120-digit references, the pair status and any worksheet error.
The floor of Y is the error Y would have if the old routine returned the
correctly rounded member near one and formed Y = 1 - U exactly: no
reconstruction through 1 - U can do better.

    python3 analyze.py            report; exit 1 if the grid is not exported
    python3 analyze.py --floor    the floor only, before any export
    python3 analyze.py --json     also write results.json
"""
import argparse
import csv
import json
import os
import struct
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
GRID = os.path.join(HERE, "beta_inverse_tiny_tail_grid.csv")
RESULTS = os.path.join(HERE, "results.json")
GUARANTEE = mp.mpf("1e-12")   # inverse guarantee of the accuracy tiers (#327)


def from_bits(text):
    return struct.unpack(">d", struct.pack(">Q", int(text, 16)))[0]


def rel(observed, reference):
    reference = mp.mpf(reference)
    return abs(mp.mpf(observed) - reference) / abs(reference)


def floor_y(r):
    """Zero off the legacy path, where the small member is solved directly."""
    if r["path"] != "legacy":
        return mp.mpf(0)
    x = float(mp.mpf(r["ref_x"]))   # the member near one, correctly rounded
    return rel(1.0 - x, r["ref_y"])


def load():
    with open(GRID, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def judge(rows):
    groups = {}
    for r in rows:
        g = groups.setdefault((r["kind"], r["path"]), {
            "rows": 0, "pair_fail": 0, "public_error": 0, "worst_x": 0, "worst_y": 0,
            "worst_public": 0, "worst_floor_y": 0, "above_guarantee": 0, "worst_row": ""})
        g["rows"] += 1
        g["worst_floor_y"] = max(g["worst_floor_y"], floor_y(r))
        if r["pair_status"] == "OK":
            g["worst_x"] = max(g["worst_x"], rel(from_bits(r["x_bits"]), r["ref_x"]))
            g["worst_y"] = max(g["worst_y"], rel(from_bits(r["y_bits"]), r["ref_y"]))
        else:
            g["pair_fail"] += 1
        if r["public"] in ("CVERR", "ERROR"):
            g["public_error"] += 1
            continue
        e = rel(from_bits(r["public"]), r["ref_public"])
        if e > GUARANTEE:
            g["above_guarantee"] += 1
        if e > g["worst_public"]:
            g["worst_public"], g["worst_row"] = e, r["point_id"]
    return groups


def fmt(x):
    return mp.nstr(mp.mpf(x), 3) if x else "0"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--floor", action="store_true")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    mp.mp.dps = 60
    rows = load()
    if a.floor:
        for kind in ("beta", "f"):
            sel = [r for r in rows if r["kind"] == kind and r["path"] == "legacy"]
            worst = max((floor_y(r) for r in sel), default=0)
            over = sum(floor_y(r) > GUARANTEE for r in sel)
            print(f"{kind:5} legacy rows {len(sel):3}  floor of Y worst {fmt(worst)}"
                  f"  above 1E-12: {over}")
        return 0
    missing = [r["point_id"] for r in rows if not r["pair_status"] or not r["public"]]
    if missing:
        print(f"refusing: {len(missing)} rows are not exported (first {missing[0]})")
        return 1
    groups = judge(rows)
    print("kind  path    rows  pair fail  cell err  worst X    worst Y    floor Y    "
          "worst public  above 1E-12")
    for (kind, path), g in sorted(groups.items()):
        print(f"{kind:5} {path:7} {g['rows']:4}  {g['pair_fail']:9}  {g['public_error']:8}  "
              f"{fmt(g['worst_x']):9}  {fmt(g['worst_y']):9}  {fmt(g['worst_floor_y']):9}  "
              f"{fmt(g['worst_public']):9} {g['worst_row']:5} {g['above_guarantee']:4}")
    legacy = [g for (k, p), g in groups.items() if p == "legacy"]
    defect = any(g["above_guarantee"] or g["pair_fail"] or g["public_error"] for g in legacy)
    print("decision rule:", "a defect to correct" if defect else "a limitation to document")
    if a.json:
        out = {f"{k}/{p}": {key: (fmt(v) if key.startswith("worst_") and key != "worst_row" else v)
                            for key, v in g.items()} for (k, p), g in sorted(groups.items())}
        out["decision"] = "correct" if defect else "document"
        with open(RESULTS, "w", encoding="utf-8") as f:
            json.dump(out, f, indent=2, sort_keys=True)
            f.write("\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
