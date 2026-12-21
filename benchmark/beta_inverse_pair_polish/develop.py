"""#518, second attempt: development of C4 (C3, then a polish on a pair residual).

C4 runs the source with the rule of the first attempt (C3: the small-shape
factor and the matched tail computed directly, source_model.py), then polishes
the settled member U with Newton steps on a residual evaluated with pair
precision: the matched tail at U minus its target, which mpmath at PAIR_DPS
digits stands in for. It then keeps the best of U and its two adjacent
Doubles by that residual.

Development only: both holdouts read here were seen when the first attempt
was judged. Their Excel observations (BETA.INV) are compared with C4.

    python develop.py              print the summary, write development.json
    python develop.py --precision  the same with the tail perturbed by a
                                   random relative error of 2^-k (seeds 1-3)
"""
import csv
import json
import math
import os
import statistics
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
STUDY = os.path.join(BENCH, "beta_inverse_tiny_shape_study")
sys.path.insert(0, STUDY)
import reference as R  # noqa: E402
import source_model as M  # noqa: E402

PAIR_DPS = 32           # about the precision of a pair of Doubles
MAX_STEPS = 4
FLOOR = 1e-12
SETS = (
    ("study", os.path.join(STUDY, "holdout.csv"),
     os.path.join(BENCH, "excel_function_map", "beta_inverse_tiny_shape_holdout_grid.csv"), "b"),
    ("fresh", os.path.join(BENCH, "beta_inverse_small_shape_fix", "holdout.csv"),
     os.path.join(BENCH, "excel_function_map", "beta_inverse_small_shape_fix_grid.csv"), "x"),
)
COUNT = {"pair": 0}


def bits(text):
    import struct
    text = (text or "").strip()
    return struct.unpack(">d", bytes.fromhex(text))[0] if len(text) == 16 else None


def matched_residual(u, sa, sb, match_lower, target):
    """The matched tail at U minus its target (or the target minus the upper tail)."""
    COUNT["pair"] += 1
    with mp.workdps(PAIR_DPS):
        U, A, B = mp.mpf(u), mp.mpf(sa), mp.mpf(sb)
        if match_lower:
            return mp.betainc(A, B, 0, U, regularized=True) - mp.mpf(target)
        return mp.mpf(target) - mp.betainc(A, B, U, 1, regularized=True)


def setup(p, a, b):
    """The member the source solves for, its shapes and the matched target."""
    complement = 1.0 - p
    lower_half, _ = M.tails(0.5, a, b, True)
    if p <= lower_half:
        direct, sa, sb, t_lower, t_upper = True, a, b, p, complement
    else:
        direct, sa, sb, t_lower, t_upper = False, b, a, complement, p
    match_lower = t_lower <= t_upper
    return direct, sa, sb, match_lower, (t_lower if match_lower else t_upper)


def c4(p, a, b):
    direct, sa, sb, match_lower, target = setup(p, a, b)
    try:
        x = M.inverse(p, a, b, small_factor=True, direct_matched_tail=True)
    except M.NotModelled as exc:
        # The pair loop of #359 is not ported (source_model.py): such points
        # are reported, not modelled.
        return None, f"not modelled: {exc}", 0
    start = "C3"
    COUNT["pair"] = 0
    u = x if direct else 1.0 - x
    lb = M.log_beta(sa, sb)
    for _ in range(MAX_STEPS):
        r = matched_residual(u, sa, sb, match_lower, target)
        dens = math.exp((sa - 1.0) * math.log(u) + (sb - 1.0) * math.log1p(-u) - lb)
        new = float(mp.mpf(u) - r / dens)
        if new == u or not 0.0 < new < 1.0:
            break
        u = new
    best_u, best = u, abs(matched_residual(u, sa, sb, match_lower, target))
    for v in (math.nextafter(u, 0.0), math.nextafter(u, 1.0)):
        if 0.0 < v < 1.0:
            r = abs(matched_residual(v, sa, sb, match_lower, target))
            if r < best:
                best_u, best = v, r
    u = best_u
    x = u if direct else 1.0 - u
    return x, start, COUNT["pair"]


def measure(x, q, p, a, b):
    with mp.workdps(R.DPS):
        return {"rel": float(abs(mp.mpf(x) / q - 1)),
                "E": float(abs(mp.mpf(x) - q) * R.density(q, a, b) / mp.mpf(math.ulp(p)))}


def run():
    out = {}
    for name, holdout, grid, prefix in SETS:
        with open(holdout, encoding="utf-8") as f:
            points = {f"{prefix}{r['point'][1:]}a": r for r in csv.DictReader(f)}
        with open(grid, encoding="utf-8-sig") as f:
            excel = {r["point_id"]: bits(r["observed_excel"]) for r in csv.DictReader(f)}
        rows = []
        for pid, h in points.items():
            p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
            x, start, evals = c4(p, a, b)
            with mp.workdps(R.DPS):
                q = mp.mpf(h["q"])
            row = {"point": h["point"], "start": start, "pair_evaluations": evals}
            if x is not None:
                row["c4"] = measure(x, q, p, a, b)
            if excel.get(pid) is not None:
                row["excel"] = measure(excel[pid], q, p, a, b)
            if "c4" in row and "excel" in row:
                row["behind"] = (row["excel"]["rel"] < row["c4"]["rel"]
                                 and row["c4"]["rel"] > FLOOR)
            rows.append(row)
        out[name] = rows
    return out


def summary(out):
    for name, rows in out.items():
        done = [r for r in rows if "c4" in r]
        es = [r["c4"]["E"] for r in done]
        ev = [r["pair_evaluations"] for r in done]
        print(f"{name}: {len(done)} of {len(rows)} modelled; C4 E median {statistics.median(es):.3f}, "
              f"max {max(es):.3f}; rel max {max(r['c4']['rel'] for r in done):.2e}; "
              f"behind BETA.INV above {FLOOR:g}: {sum(r.get('behind', False) for r in done)}; "
              f"pair evaluations per call median {statistics.median(ev):.0f}, max {max(ev)}")


def precision_sweep():
    """How accurate the residual must be: the tail carries a uniform random
    relative error in [-2^-k, 2^-k]; points behind BETA.INV and E max."""
    import random
    for k in (49, 50, 51, 52, 53, 56, 60):
        for seed in (1, 2, 3):
            random.seed(seed)

            def noisy(u, sa, sb, match_lower, target, k=k):
                COUNT["pair"] += 1
                with mp.workdps(40):
                    U, A, B = mp.mpf(u), mp.mpf(sa), mp.mpf(sb)
                    tail = (mp.betainc(A, B, 0, U, regularized=True) if match_lower
                            else mp.betainc(A, B, U, 1, regularized=True))
                    tail *= 1 + mp.mpf(random.uniform(-1, 1)) * mp.mpf(2) ** (-k)
                    return tail - mp.mpf(target) if match_lower else mp.mpf(target) - tail

            globals()["matched_residual"] = noisy
            out = run()
            print(f"2^-{k} seed {seed}: " + "; ".join(
                f"{name} behind {sum(r.get('behind', False) for r in rows)}, "
                f"E max {max(r['c4']['E'] for r in rows if 'c4' in r):.2f}"
                for name, rows in out.items()))


def main():
    if "--precision" in sys.argv[1:]:
        precision_sweep()
        return 0
    out = run()
    with open(os.path.join(HERE, "development.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(out, f, indent=1, sort_keys=True)
        f.write("\n")
    summary(out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
