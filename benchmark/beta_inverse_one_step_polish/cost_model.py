"""#518, third attempt: the cost of the pair polish, modelled before any VBA.

The second attempt (../beta_inverse_pair_polish, rejected on cost) left two
measured cost grids of the same 20 points: the source of before and the
candidate C4. Its residual is modelled Double by Double (pair_model.py), so
the work of each call can be counted: evaluations of the pair residual and
steps of the pair continued fraction. The extra time of C4 over before is
fitted as ALPHA * steps + BETA * evaluations; the fit then prices variants:

    C4        the rejected rule: up to 4 Newton steps, then U and its two
              neighbours compared (5 evaluations)
    one<L>    Newton steps on the pair residual, each rounded U - r / f; the
              loop ends after a step of at most L Doubles, without
              evaluating the residual again

with the pair fraction stopped at 2^-K instead of 2^-100. Accuracy of each
variant is measured on the 557 modelled points of the three holdouts seen so
far (all development data now) against the 100-digit references and the
BETA.INV observations.

    python cost_model.py      print the fit and the table, write cost_model.json
"""
import collections
import csv
import json
import math
import os
import statistics
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
POLISH = os.path.join(BENCH, "beta_inverse_pair_polish")
sys.path.insert(0, POLISH)
import develop as D  # noqa: E402
import pair_model as P  # noqa: E402

BEFORE = os.path.join(BENCH, "pair_route_cost", "beta_inverse_cost_grid.csv")
C4_COST = os.path.join(POLISH, "rejected_candidate_47530723432", "grids", "benchmark",
                       "pair_route_cost", "beta_inverse_cost_grid.csv")
C4_MEASURED_MEDIAN = 24.50          # judge.py on run 47530723432
SETS = list(D.SETS) + [("pair_polish", os.path.join(POLISH, "holdout.csv"),
                        os.path.join(BENCH, "excel_function_map", "beta_inverse_pair_polish_grid.csv"),
                        "y")]
VARIANTS = [("C4", k) for k in (100, 64, 56)] + [
    (f"one{lim}", k) for lim in (1, 256, 65536) for k in (64, 56, 52)]


def rows(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def polish(p, a, b, strategy, stop):
    """The quantile after the variant's polish of the source with R1 and R2."""
    P.FRACTION_STOP = stop
    direct, sa, sb, ml, target = D.setup(p, a, b)
    x = D.M.inverse(p, a, b, small_factor=True, direct_matched_tail=True)
    u0 = u = x if direct else 1.0 - x
    lb = D.M.log_beta(sa, sb)

    def density(v):
        return math.exp((sa - 1.0) * math.log(v) + (sb - 1.0) * math.log1p(-v) - lb)

    try:
        if strategy == "C4":
            r_at = None
            for _ in range(4):
                r = P.residual(u, sa, sb, ml, target)
                r_at = u
                new = u - r / density(u)
                if new == u or not 0.0 < new < 1.0:
                    break
                u = new
            best_u = u
            best = abs(r if r_at == u else P.residual(u, sa, sb, ml, target))
            for v in (math.nextafter(u, 0.0), math.nextafter(u, 1.0)):
                rv = abs(P.residual(v, sa, sb, ml, target))
                if rv < best:
                    best_u, best = v, rv
            u = best_u
        else:
            limit = float(strategy[3:])
            for _ in range(4):
                r = P.residual(u, sa, sb, ml, target)
                step = r / density(u)
                new = u - step
                if not 0.0 < new < 1.0:
                    break
                small = abs(step) <= limit * (math.nextafter(u, 1.0) - u)
                u = new
                if small:
                    break
    except P.Declined:
        u = u0
    return u if direct else 1.0 - u


def work(p, a, b, strategy, stop):
    P.STATS.update(evaluations=0, fraction_steps=0)
    polish(p, a, b, strategy, stop)
    return P.STATS["fraction_steps"], P.STATS["evaluations"]


def fit():
    """Least squares, no intercept: extra microseconds of C4 per call."""
    before, after = rows(BEFORE), rows(C4_COST)
    eb, ea = float(before[0]["us_per_call"]), float(after[0]["us_per_call"])
    xs, ys = [], []
    for b, a in zip(before[1:], after[1:]):
        xs.append(work(float(a["arg1"]), float(a["arg2"]), float(a["arg3"]), "C4", 2.0 ** -100))
        ys.append((float(a["us_per_call"]) - ea) - (float(b["us_per_call"]) - eb))
    s11 = sum(x[0] * x[0] for x in xs)
    s12 = sum(x[0] * x[1] for x in xs)
    s22 = sum(x[1] * x[1] for x in xs)
    t1 = sum(x[0] * y for x, y in zip(xs, ys))
    t2 = sum(x[1] * y for x, y in zip(xs, ys))
    det = s11 * s22 - s12 * s12
    alpha, beta = (t1 * s22 - t2 * s12) / det, (s11 * t2 - s12 * t1) / det
    worst = max(abs(y - alpha * x[0] - beta * x[1]) / y for x, y in zip(xs, ys))
    return alpha, beta, worst


def ratios(strategy, stop, alpha, beta):
    before = rows(BEFORE)
    eb = float(before[0]["us_per_call"])
    out = []
    for r in before[1:]:
        base = float(r["us_per_call"]) - eb
        steps, evals = work(float(r["arg1"]), float(r["arg2"]), float(r["arg3"]), strategy, stop)
        out.append((base + alpha * steps + beta * evals) / base)
    return out


def accuracy(strategy, stop):
    es, behind, evals = [], 0, collections.Counter()
    for _, holdout, grid, prefix in SETS:
        with open(holdout, encoding="utf-8") as f:
            points = {f"{prefix}{r['point'][1:]}a": r for r in csv.DictReader(f)}
        excel = {r["point_id"]: D.bits(r["observed_excel"]) for r in rows(grid)}
        for pid, h in points.items():
            p, a, b = float(h["p"]), float(h["a"]), float(h["b"])
            try:
                P.STATS.update(evaluations=0, fraction_steps=0)
                x = polish(p, a, b, strategy, stop)
            except D.M.NotModelled:
                continue
            evals[P.STATS["evaluations"]] += 1
            with mp.workdps(D.R.DPS):
                q = mp.mpf(h["q"])
            m = D.measure(x, q, p, a, b)
            es.append(m["E"])
            if excel.get(pid) is not None:
                e = D.measure(excel[pid], q, p, a, b)
                behind += e["rel"] < m["rel"] and m["rel"] > D.FLOOR
    return {"points": len(es), "E_max": round(max(es), 3), "E_over_half": sum(e > 0.5 for e in es),
            "behind": behind, "evaluations": dict(sorted(evals.items()))}


def main():
    alpha, beta, worst = fit()
    c4 = statistics.median(ratios("C4", 2.0 ** -100, alpha, beta))
    scale = C4_MEASURED_MEDIAN / c4
    print(f"fit: {alpha:.2f} us per fraction step, {beta:.2f} us per evaluation; "
          f"worst relative misfit {worst:.3f}; C4 modelled median {c4:.2f} against "
          f"{C4_MEASURED_MEDIAN} measured: calibration x{scale:.3f}")
    out = {"alpha_us_per_step": round(alpha, 3), "beta_us_per_evaluation": round(beta, 3),
           "worst_misfit": round(worst, 3), "calibration": round(scale, 3), "variants": []}
    print("| Variant | Stop | E max | E > 0.5 | Behind | Evaluations | Ratio median | Ratio max |"
          " Calibrated median | Calibrated max |")
    print("| --- | --- | ---: | ---: | ---: | --- | ---: | ---: | ---: | ---: |")
    for strategy, k in VARIANTS:
        rs = ratios(strategy, 2.0 ** -k, alpha, beta)
        acc = accuracy(strategy, 2.0 ** -k)
        med, mx = statistics.median(rs), max(rs)
        out["variants"].append({"strategy": strategy, "stop": f"2^-{k}", **acc,
                                "ratio_median": round(med, 2), "ratio_max": round(mx, 2),
                                "calibrated_median": round(med * scale, 2),
                                "calibrated_max": round(mx * scale, 2)})
        print(f"| {strategy} | 2^-{k} | {acc['E_max']} | {acc['E_over_half']} | {acc['behind']} | "
              f"{acc['evaluations']} | {med:.1f} | {mx:.1f} | {med * scale:.1f} | {mx * scale:.1f} |")
    with open(os.path.join(HERE, "cost_model.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(out, f, indent=1)
        f.write("\n")
    return 0


if __name__ == "__main__":
    sys.exit(main())
