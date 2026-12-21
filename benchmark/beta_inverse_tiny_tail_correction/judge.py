"""
#361 correction: judge the candidate export against PREREGISTRATION.md.

Reads the holdout grid (beta_inverse_tiny_tail_holdout_grid.csv) and the
regime grid (../beta_inverse_tiny_tail_regime/beta_inverse_tiny_tail_grid.csv)
as they stand in the working tree, and the same files at the baseline
evidence commit given with --baseline-ref.

  H1  every holdout and regime row: the pair returns OK and the public
      function a value (kind diag excluded);
  H2  on those rows, X, Y and the public result are each within 1E-12 of
      the 120-digit references;
  H3  every "new" row that was OK at the baseline returns the same bits
      (pair members and public result);
  H4  the production holdout of #35 (fip_holdout, fip_baseline) has the same
      observation columns as at the baseline;
  D   (addendum, R3) every kind diag row returns OK and a value, X, Y and
      the public result within 1E-12.

Kind diag rows count only for D.

    python3 judge.py --baseline-ref SHA            report; exit 1 on a fail
    python3 judge.py --baseline-ref SHA --json     also write results.json
    python3 judge.py --baseline                    report the baseline alone
"""
import argparse
import csv
import io
import json
import os
import struct
import subprocess
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
GRIDS = {
    "holdout": "benchmark/beta_inverse_tiny_tail_correction/beta_inverse_tiny_tail_holdout_grid.csv",
    "regime": "benchmark/beta_inverse_tiny_tail_regime/beta_inverse_tiny_tail_grid.csv",
}
FIP = ("benchmark/f_inverse_large_df_study/production/f_inverse_pair_grid.csv",
       "benchmark/f_inverse_large_df_study/production/f_inverse_pair_baseline.csv")
RESULTS = os.path.join(HERE, "results.json")
GUARANTEE = mp.mpf("1e-12")   # inverse guarantee of the accuracy tiers (#327)


def from_bits(text):
    return struct.unpack(">d", struct.pack(">Q", int(text, 16)))[0]


def rel(observed, reference):
    reference = mp.mpf(reference)
    return abs(mp.mpf(observed) - reference) / abs(reference)


def read_tree(path):
    with open(os.path.join(ROOT, path), encoding="utf-8") as f:
        return f.read()


def read_ref(ref, path):
    return subprocess.run(["git", "-C", ROOT, "show", f"{ref}:{path}"], check=True,
                          capture_output=True, text=True).stdout


def rows_of(text):
    return list(csv.DictReader(io.StringIO(text)))


def errors(r):
    """(X, Y, public) relative errors, None where there is no value."""
    ex = ey = ep = None
    if r["pair_status"] == "OK":
        ex = rel(from_bits(r["x_bits"]), r["ref_x"])
        ey = rel(from_bits(r["y_bits"]), r["ref_y"])
    if r["public"] not in ("CVERR", "ERROR"):
        ep = rel(from_bits(r["public"]), r["ref_public"])
    return ex, ey, ep


def summary(rows):
    groups = {}
    for r in rows:
        g = groups.setdefault((r["kind"], r["path"]), {
            "rows": 0, "pair_fail": 0, "public_error": 0, "worst_x": 0, "worst_y": 0,
            "worst_public": 0, "above_guarantee": 0})
        g["rows"] += 1
        ex, ey, ep = errors(r)
        if ex is None:
            g["pair_fail"] += 1
        else:
            g["worst_x"] = max(g["worst_x"], ex)
            g["worst_y"] = max(g["worst_y"], ey)
        if ep is None:
            g["public_error"] += 1
        else:
            g["worst_public"] = max(g["worst_public"], ep)
        if any(e is not None and e > GUARANTEE for e in (ex, ey, ep)):
            g["above_guarantee"] += 1
    return groups


def fmt(x):
    return mp.nstr(mp.mpf(x), 3) if x else "0"


def show(name, rows):
    print(f"{name}: kind  path    rows  pair fail  cell err  worst X    worst Y    "
          "worst public  rows above 1E-12")
    for (kind, path), g in sorted(summary(rows).items()):
        print(f"{'':{len(name) + 2}}{kind:5} {path:7} {g['rows']:4}  {g['pair_fail']:9}  "
              f"{g['public_error']:8}  {fmt(g['worst_x']):9}  {fmt(g['worst_y']):9}  "
              f"{fmt(g['worst_public']):12}  {g['above_guarantee']}")
    for r in rows:
        if r["kind"] == "diag" or r["pair_status"] != "OK":
            print(f"{'':{len(name) + 2}}{r['point_id']} {r['kind']} {r['path']}: "
                  f"{r['pair_status']} | public {r['public'][:16]}")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    mode = ap.add_mutually_exclusive_group(required=True)
    mode.add_argument("--baseline-ref")
    mode.add_argument("--baseline", action="store_true")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    mp.mp.dps = 60
    now = {k: rows_of(read_tree(p)) for k, p in GRIDS.items()}
    for k, rows in now.items():
        missing = [r["point_id"] for r in rows if not r["pair_status"] or not r["public"]]
        if missing:
            print(f"refusing: {k} grid has {len(missing)} rows not exported (first {missing[0]})")
            return 1
        show(k, rows)
    if a.baseline:
        return 0

    checks = {}
    judged = [r for rows in now.values() for r in rows if r["kind"] != "diag"]
    checks["H1"] = [r["point_id"] for r in judged
                    if r["pair_status"] != "OK" or r["public"] in ("CVERR", "ERROR")]
    checks["H2"] = [r["point_id"] for r in judged
                    if any(e is not None and e > GUARANTEE for e in errors(r))]
    changed = []
    for k, p in GRIDS.items():
        before = {r["point_id"]: r for r in rows_of(read_ref(a.baseline_ref, p))}
        for r in now[k]:
            b = before[r["point_id"]]
            if r["kind"] == "diag" or b["path"] != "new" or b["pair_status"] != "OK":
                continue
            if any(r[c] != b[c] for c in ("x_bits", "y_bits", "public")):
                changed.append(f"{k}:{r['point_id']}")
    checks["H3"] = changed
    checks["H4"] = [p for p in FIP if read_tree(p) != read_ref(a.baseline_ref, p)]
    diag = [r for rows in now.values() for r in rows if r["kind"] == "diag"]
    checks["D"] = [r["point_id"] for r in diag
                   if r["pair_status"] != "OK" or r["public"] in ("CVERR", "ERROR")
                   or any(e is not None and e > GUARANTEE for e in errors(r))]

    for name in ("H1", "H2", "H3", "H4", "D"):
        bad = checks[name]
        print(f"{name}: {'PASS' if not bad else 'FAIL'}"
              + (f" ({len(bad)}: {', '.join(bad[:8])}{' ...' if len(bad) > 8 else ''})" if bad else ""))
    verdict = "accept" if not any(checks.values()) else "reject"
    print("verdict:", verdict)
    if a.json:
        out = {"baseline_ref": a.baseline_ref, "verdict": verdict,
               "checks": {k: v for k, v in checks.items()}}
        for k, rows in now.items():
            out[k] = {f"{kind}/{path}": {key: (fmt(v) if key.startswith("worst_") else v)
                                         for key, v in g.items()}
                      for (kind, path), g in sorted(summary(rows).items())}
        with open(RESULTS, "w", encoding="utf-8") as f:
            json.dump(out, f, indent=2, sort_keys=True)
            f.write("\n")
    return 0 if verdict == "accept" else 1


if __name__ == "__main__":
    sys.exit(main())
