"""#518 fix: judge the export of the candidate against rules K1 to K4.

Run on the artifact of the Excel wave, before it is applied, against the
committed grids (the source of before):

    python judge.py --artifact DIR

K1, K2: the fresh holdout (beta_inverse_small_shape_fix_grid.csv).
K3: the study holdout (beta_inverse_tiny_shape_holdout_grid.csv).
K4: every other grid of the artifact: a changed observation must be a Beta
    inverse row with a + b <= 0.25 or an F inverse row with d1 + d2 <= 0.5,
    within 1E-12 of its reference or nearer to it than before; floor_check.py
    on the artifact's floor grid must report no inferior point without a
    disposition.
K5 (regression, strict gate) is read from the run and from refresh_evidence.py.
"""
import argparse
import csv
import io
import math
import os
import re
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
STUDY = os.path.join(BENCH, "beta_inverse_tiny_shape_study")
sys.path.insert(0, STUDY)
sys.path.insert(0, BENCH)
import evaluate_excel as X  # noqa: E402

FRESH = "excel_function_map/beta_inverse_small_shape_fix_grid.csv"
STUDY_GRID = "excel_function_map/beta_inverse_tiny_shape_holdout_grid.csv"
FLOOR = 1e-12
E_LIMIT = 50.0
SMALL_SHAPES = {"Beta_InverseCumulative": (1, 2, 0.25), "F_InverseCumulative": (1, 2, 0.5)}


def judge_fresh(path):
    """K1, K2 on the fresh holdout: the library and BETA.INV against the references."""
    import mpmath as mp
    import reference as R
    with open(os.path.join(HERE, "holdout.csv"), encoding="utf-8") as f:
        points = {f"x{r['point'][1:]}a": r for r in csv.DictReader(f)}
    out = []
    for g in rows(path):
        h = points[g["point_id"]]
        p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
        sides = {}
        with mp.workdps(R.DPS):
            q = mp.mpf(h["q"])
            f_q = R.density(q, a, b)
            for name, bits in (("library", g["observed_kstats"]), ("excel", g["observed_excel"])):
                x = X.value(bits)
                sides[name] = None if x is None else {
                    "rel": float(abs(mp.mpf(x) / q - 1)),
                    "E": float(abs(mp.mpf(x) - q) * f_q / mp.mpf(math.ulp(p)))}
        lib, xl = sides["library"], sides["excel"]
        out.append({"point": h["point"], "library": lib, "excel": xl,
                    "inferior": (lib is not None and xl is not None and xl["rel"] < lib["rel"]
                                 and lib["rel"] > FLOOR)})
    return out


FRESH_POINTS = 200
STUDY_POINTS = 160


def unanswered(results, expected):
    """Why a holdout cannot pass: rows missing, or a side with no number (ERROR or
    blank), which judge_fresh and evaluate_excel.judge leave as None and never count
    as behind."""
    problems = []
    if len({r["point"] for r in results}) != expected:
        problems.append(f"{len({r['point'] for r in results})} of {expected} points")
    blank = [r["point"] for r in results if r["library"] is None or r["excel"] is None]
    if blank:
        problems.append(f"{len(blank)} point(s) without a number on both sides, first {blank[0]}")
    return problems


def rows(path):
    with open(path, encoding="utf-8-sig") as f:
        text = f.read()
    delimiter = "|" if "|" in text.splitlines()[0] else ","
    return list(csv.DictReader(io.StringIO(text), delimiter=delimiter))


def function_and_args(r):
    """The function and its arguments: from function/argN in the main grids, from
    kind and kstats_call in the floor grid (its exact arguments as "#X" + 16 hex)."""
    if "function" in r:
        return r["function"], [r.get(f"arg{k}", "") for k in range(1, 6)]
    if "kstats_call" in r and "kind" in r:
        call = r["kstats_call"]
        return r["kind"].rsplit(":", 1)[-1], call[call.index("(") + 1:call.rindex(")")].split(";")
    return "", []


def number(text):
    text = text.strip()
    if text.startswith("#X") and len(text) == 18:
        return X.value(text[2:])
    return float(text)


def observed(text, parse_observed):
    """An observation: 16 hex digits of a Double (floor grid) or the main grids' text."""
    from decimal import Decimal
    text = (text or "").strip()
    if len(text) == 16 and all(c in "0123456789ABCDEFabcdef" for c in text):
        return Decimal(X.value(text))
    return parse_observed(text)


def in_region(r):
    fn, args = function_and_args(r)
    if fn not in SMALL_SHAPES:
        return False
    i, j, limit = SMALL_SHAPES[fn]
    try:
        return number(args[i]) + number(args[j]) <= limit
    except (IndexError, ValueError):
        return False


def k4(artifact, skip=None):
    """Problems of rule K4 over every grid of the artifact but the holdouts in
    skip (by default the two of this rule)."""
    skip = (FRESH, STUDY_GRID) if skip is None else tuple(skip)
    sys.path.insert(0, BENCH)
    from _contract_eval import parse_observed, parse_reference
    problems, changed = [], 0
    grids = os.path.join(artifact, "grids", "benchmark")
    for root, _, files in os.walk(grids):
        for name in sorted(files):
            if not name.endswith(".csv"):
                continue
            rel = os.path.relpath(os.path.join(root, name), grids).replace(os.sep, "/")
            if rel in skip or rel.startswith("pair_route_cost/"):
                continue
            new = rows(os.path.join(root, name))
            old = rows(os.path.join(BENCH, rel))
            for a, b in zip(old, new):
                obs = [k for k in a if k.startswith("observed")]
                if all(a[k] == b[k] for k in obs):
                    continue
                changed += 1
                if not in_region(a):
                    problems.append(f"{rel}: {a.get('function') or a.get('kind')} changed outside the region")
                    continue
                lib = "observed_vba" if "observed_vba" in a else "observed_kstats"
                try:
                    ref = parse_reference(a["reference"])
                    before = abs(observed(a[lib], parse_observed) / ref - 1)
                    after = abs(observed(b[lib], parse_observed) / ref - 1)
                except Exception as exc:  # noqa: BLE001
                    problems.append(f"{rel}: unreadable row ({exc})")
                    continue
                if after > FLOOR and after > before:
                    problems.append(f"{rel}: {function_and_args(a)[0]} worse, {before:.2e} -> {after:.2e}")
    floor_grid = os.path.join(grids, "excel_function_map", "excel_floor_grid.csv")
    if not os.path.exists(floor_grid):
        # The committed record of a rejected candidate keeps the two holdouts only.
        problems.append("no floor grid: K4 cannot be judged on this directory")
        return changed, problems
    floor = subprocess.run([sys.executable, os.path.join(BENCH, "excel_function_map", "floor_check.py"),
                            "--grid", floor_grid,
                            "--out", os.devnull], capture_output=True, text=True)
    # K4 asks for no newly inferior point; a stale disposition (a point no longer
    # inferior) is a fix to record when the export is applied, not a problem.
    last = floor.stdout.strip().splitlines()[-1] if floor.stdout.strip() else "no output"
    m = re.search(r"(\d+) inferior point\(s\) without a disposition", last)
    if floor.returncode != 0 and (m is None or int(m.group(1)) > 0):
        problems.append("floor_check.py on the artifact: " + last)
    return changed, problems


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--artifact", required=True)
    a = ap.parse_args(argv)
    grids = os.path.join(a.artifact, "grids", "benchmark")
    verdict = True

    fresh = judge_fresh(os.path.join(grids, FRESH))
    missing = unanswered(fresh, FRESH_POINTS)
    behind = [r for r in fresh if r["inferior"]]
    lib = [r["library"] for r in fresh if r["library"] is not None]
    over = [r for r in fresh if r["library"] is None or r["library"]["E"] > E_LIMIT]
    for p in missing:
        print(f"K1, K2 fresh holdout incomplete: {p}")
    print(f"K1 fresh holdout behind BETA.INV above {FLOOR:g}: {len(behind)} -> "
          + ("held" if not behind and not missing else "FAILED"))
    spread = (f"E max {max(m['E'] for m in lib):.2f}, median "
              f"{sorted(m['E'] for m in lib)[len(lib) // 2]:.2f}") if lib else "no number"
    print(f"K2 fresh holdout E <= {E_LIMIT:g}: {len(over)} over ({spread}) -> "
          + ("held" if not over and not missing else "FAILED"))
    verdict &= not behind and not over and not missing

    study = X.judge(os.path.join(grids, STUDY_GRID))
    missing3 = unanswered(study, STUDY_POINTS)
    behind3 = [r for r in study if r["inferior"]]
    for p in missing3:
        print(f"K3 study holdout incomplete: {p}")
    print(f"K3 study holdout behind BETA.INV above {FLOOR:g}: {len(behind3)} -> "
          + ("held" if not behind3 and not missing3 else "FAILED"))
    verdict &= not behind3 and not missing3

    changed, problems = k4(a.artifact)
    print(f"K4 other grids: {changed} observation(s) changed, {len(problems)} problem(s) -> "
          + ("held" if not problems else "FAILED"))
    for p in problems[:20]:
        print("   ", p)
    verdict &= not problems

    print("ACCEPTED: K1 to K4 hold (K5: read the regression and the strict gate)" if verdict
          else "REJECTED")
    return 0 if verdict else 1


if __name__ == "__main__":
    sys.exit(main())
