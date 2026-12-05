"""
#513 (PREREGISTRATION.md): the holdout of the gated pair routes, and the judge
of its rules.

The grid is benchmark/excel_function_map/pair_gate_holdout_grid.csv, in the
format of the Excel floor grid, exported by Export_PairGateHoldout as the
study export xpg_gate. No point of it is in an earlier holdout.

Each point is placed on one side of a gate: at a target size of the
logarithm of the result (2, 30, 50, 70 or 150), at shapes on both sides of
the shape gate. Its class says which route the rule gives it:

  fs  the route in one Double;
  pr  the pair route;
  ht  the Hypergeometric cumulative and survival, which take the mass at
      their anchor from the changed procedure and sum by recurrence.

Rules, on the exported grids (--check), against the export of the source of
before (gate_before.json, written by --freeze-before):

  G1  fast        every fs point is within FAST of the reference and is not
                  inferior to Excel (floor 1E-12);
  G2  pair        no pr observation changes;
  G2b tails       no ht point is inferior to Excel, and an ht observation that
                  changes is within FAST of its reference or no less accurate
                  than before;
  G3  numbers     every row holds an observation and no library value is
                  ERROR;
  G4  elsewhere   in the floor grid of #493 and in the eight earlier holdouts,
                  every observation that changes is within FAST of its
                  reference, and no point is newly inferior to Excel;
  G5  cost        on the cost grid (../pair_route_cost), every row the rule
                  sends to the route in one Double is within twice its time
                  before the pair rules, and every row it sends to the pair
                  route is within PAIR_COST of its time before this rule.

    python gate_study.py --build           write the holdout grid (blank observations)
    python gate_study.py --build --check   fail if the committed grid's keys differ
    python gate_study.py --model           the rule against today on the holdout, in the model
    python gate_study.py --freeze-before   keep the verdicts of the source of before
    python gate_study.py --check           judge the exported grids; exit 0 when G1-G5 hold
"""
import argparse
import csv
import json
import math
import os
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "beta_large_shape_pair_study"))
sys.path.insert(0, os.path.join(BENCH, "pair_route_cost"))
sys.path.insert(0, HERE)
import ls_study as S9  # noqa: E402
import gate_model as GM  # noqa: E402

S1, P = S9.S1, S9.P
GRID = os.path.join(S1.MAP, "pair_gate_holdout_grid.csv")
BEFORE = os.path.join(HERE, "gate_before.json")
COST_BEFORE_RULES = os.path.join(BENCH, "pair_route_cost", "pair_route_cost_before.csv")
COST_GRID = os.path.join(BENCH, "pair_route_cost", "pair_route_cost_grid.csv")
ISSUE = "#513"
FAST = 1e-13             # G1, G4
FAST_COST = 2.0          # G5: a fast row within twice its time before the pair rules
PAIR_COST = 1.5          # G5: a pair row within this factor of its time before this rule
ELSEWHERE = S9.ELSEWHERE + (("holdout of #495", S9.GRID),)
TARGETS = (2.0, 30.0, 50.0, 70.0, 150.0)
LOG_SMALLEST = math.log(1e-290)

S1.REFERENCE.setdefault("Geometric_PMF", lambda k, p: p * (1 - p) ** k)


def _hyper_tail(k, n, s, pop, upper):
    """P(X <= k), or P(X > k) with upper, summed term by term at the working precision."""
    pmf = S1.REFERENCE["Hypergeometric_PMF"]
    lo, hi = max(0, int(n + s - pop)), int(min(n, s))
    js = range(int(k) + 1, hi + 1) if upper else range(lo, int(k) + 1)
    return mp.fsum(pmf(mp.mpf(j), n, s, pop) for j in js)


S1.REFERENCE.setdefault("Hypergeometric_Cumulative",
                        lambda k, n, s, pop: _hyper_tail(k, n, s, pop, False))
S1.REFERENCE.setdefault("Hypergeometric_Survival",
                        lambda k, n, s, pop: _hyper_tail(k, n, s, pop, True))


def _log_one(fn, args):
    """The logarithm of the route in one Double; -1E9 where the model has no value."""
    try:
        v = GM.one_double(fn, args)
    except (ValueError, OverflowError, ZeroDivisionError):
        return -1e9
    return math.log(v) if v > 0 else -1e9


def _search(fn, make, lo, hi, target, integer):
    """The position t in [lo, hi], above the mode, where abs(log f) reaches target."""
    def size(t):
        return abs(_log_one(fn, make(round(t) if integer else t)))
    if size(lo) >= target or size(hi) < target:
        return None
    for _ in range(80):
        mid = 0.5 * (lo + hi)
        if size(mid) < target:
            lo = mid
        else:
            hi = mid
    t = round(hi) if integer else hi
    return make(t)


def _sig(v, digits=12):
    return float(f"{v:.{digits}g}")


def _configs():
    """(function, maker of the arguments from a position, mode, far end, integer)."""
    out = []
    for n in (3000, 9000, 11000, 30000):
        p = 0.3
        out.append(("Binomial_PMF", lambda k, n=n, p=p: (float(k), float(n), p), n * p, n - 1, True))
    for target_shape in (3000, 9000, 11000, 30000):
        p = 0.6
        r = round(target_shape * p)
        out.append(("NegativeBinomial_PMF", lambda f, r=r, p=p: (float(f), float(r), p),
                    r * (1 - p) / p, r * 40.0, True))
    for population in (3000, 9000, 11000, 30000):
        successes, sample = round(0.4 * population), round(0.3 * population)
        out.append(("Hypergeometric_PMF",
                    lambda k, s=successes, m=sample, N=population: (float(k), float(m), float(s), float(N)),
                    sample * 0.4, min(sample, successes) - 1, True))
    for total in (3000, 9000, 11000, 30000):
        a, b = float(round(0.35 * total)), float(round(0.65 * total))
        out.append(("Beta_Density", lambda x, a=a, b=b: (_sig(x), a, b),
                    (a - 1) / (a + b - 2), 1 - 1e-9, False))
    for half in (300, 900, 1100, 3000):
        d1, d2 = round(0.8 * half), round(1.2 * half)
        out.append(("F_Density", lambda x, d1=d1, d2=d2: (_sig(x), float(d1), float(d2)),
                    (d1 - 2) / d1 * d2 / (d2 + 2), 1e6, False))
    for mean in (5.5, 300.5, 20000.5, 500000.5):
        out.append(("Poisson_PMF", lambda k, m=mean: (float(k), m), mean, mean * 50 + 2000, True))
    for shp in (3.5, 300.5, 900.5, 1100.5, 500000.5):
        out.append(("Gamma_Density", lambda x, s=shp: (_sig(x), s, 2.5), (shp - 1) * 2.5,
                    shp * 2.5 * 50 + 5000, False))
    for df in (6, 600, 1800, 2200, 40000):
        out.append(("ChiSquare_Density", lambda x, df=df: (_sig(x), float(df)), df - 2.0,
                    df * 50.0 + 5000, False))
    for df in (5, 300, 20000, 500000):
        out.append(("StudentT_Density", lambda t, df=df: (_sig(t), float(df)), 0.0, 1e8, False))
    for p in (0.3, 0.01, 0.0001):
        out.append(("Geometric_PMF", lambda k, p=p: (float(k), p), 1.0, 2000.0 / p, True))
    return out


def design():
    """(class, function, arguments)."""
    out = []
    for fn, make, mode, far, integer in _configs():
        for target in TARGETS:
            args = _search(fn, make, mode, far, target, integer)
            if args is None:
                continue
            with mp.workdps(S1.DPS):
                ref = S1.REFERENCE[fn](*[mp.mpf(a) for a in args])
            if not (mp.isfinite(ref) and ref > S1.SMALLEST):
                continue
            cls = "pr" if GM.pair_needed(fn, args, GM.one_double(fn, args)) else "fs"
            point = (cls, fn, args)
            if point not in out:
                out.append(point)
    for population in (3000, 9000, 11000, 30000):
        successes, sample = round(0.4 * population), round(0.3 * population)
        mode = sample * 0.4

        def make(k, s=successes, m=sample, N=population):
            return (float(k), float(m), float(s), float(N))
        for target in TARGETS[:4]:
            up = _search("Hypergeometric_PMF", lambda t: make(round(mode + t)), 0.0,
                         min(sample, successes) - mode - 1, target, True)
            down = _search("Hypergeometric_PMF", lambda t: make(round(mode - t)), 0.0,
                           mode - 1, target, True)
            for fn, args in (("Hypergeometric_Survival", up), ("Hypergeometric_Cumulative", down)):
                if args is not None and ("ht", fn, args) not in out:
                    out.append(("ht", fn, args))
    return out


def _with_design(function, *args):
    saved = S1.design, S1.GRID
    S1.design, S1.GRID = design, GRID
    try:
        return function(*args)
    finally:
        S1.design, S1.GRID = saved


def overlap():
    """Points of this design that are in an earlier holdout: must be none."""
    earlier = set()
    for d in (S1.design, S9.S8.S7.S2.design, S9.S8.S7.S4.design, S9.S8.S7.S5.design,
              S9.S8.S7.S6.design, S9.S8.S7.design, S9.S8.design, S9.design):
        earlier |= {(fn, args) for _, fn, args in d()}
    return [(fn, args) for _, fn, args in design() if (fn, args) in earlier]


def model():
    rows = {}
    for cls, fn, args in design():
        if cls == "ht":
            continue
        with mp.workdps(60):
            ref = S1.REFERENCE[fn](*[mp.mpf(a) for a in args])
        e = P.rel(GM.value(fn, args), ref)
        s = rows.setdefault((cls, fn), [0, 0.0, None])
        s[0] += 1
        if e >= s[1]:
            s[1], s[2] = e, args
    for (cls, fn), (n, worst, where) in sorted(rows.items()):
        if cls == "ht":
            continue
        print(f"  {cls}  {fn:22s} {n:>3} points: rule worst {worst:.3g} at {where}")
    return 0


def read_cost(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    empty = float(next(r for r in rows if r["function"] == "Empty")["us_per_call"])
    return {r["point_id"]: r for r in rows}, empty


def cost_route(row):
    """'fs', 'pr' or None (a row the rule does not touch) for a row of the cost grid."""
    fn = row["function"]
    args = tuple(float(row[f"arg{i}"]) for i in range(1, 5) if row[f"arg{i}"])
    try:
        return "pr" if GM.pair_needed(fn, args, GM.one_double(fn, args)) else "fs"
    except (KeyError, ValueError):
        return None


def freeze_before():
    cost, empty = read_cost(COST_GRID)
    data = {"issue": ISSUE, "holdout": S1._slim(S1.verdicts(GRID)),
            "elsewhere": {name: S1._slim(S1.verdicts(path)) for name, path in ELSEWHERE},
            "cost_us": {k: float(r["us_per_call"]) - empty for k, r in cost.items()
                        if r["function"] != "Empty"}}
    with open(BEFORE, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, indent=1)
        f.write("\n")
    print(f"kept {len(data['holdout'])} holdout verdicts, the verdicts of "
          f"{len(data['elsewhere'])} other grids and {len(data['cost_us'])} times in {BEFORE}")
    return 0


def judge(holdout, elsewhere, cost_after, cost_before_rules, routes, before):
    """(failures, report). cost_after and cost_before_rules map a point to its net time."""
    failures, report = [], {"classes": {}, "new": [], "changed": {}, "cost": []}
    for k, p in sorted(holdout.items()):
        cls = k.split(":")[0]
        c = report["classes"].setdefault(cls, {"points": 0, "worst": 0.0, "worst_before": 0.0,
                                              "inferior": 0, "changed": 0})
        prior = before["holdout"][k]
        c["points"] += 1
        c["worst_before"] = max(c["worst_before"], prior["library_rel"] or 0.0)
        if p["verdict"] == "library error" or p.get("library_missing") or p.get("library_rel") is None:
            failures.append(f"G3 {p['kstats_call']}: no number from the library")
            continue
        e = p["library_rel"]
        c["worst"] = max(c["worst"], e)
        c["inferior"] += p["verdict"] == "inferior"
        c["changed"] += e != prior["library_rel"]
        if cls == "ht":
            if p["verdict"] == "inferior":
                failures.append(f"G2b {p['kstats_call']}: inferior to Excel ({e:.3g})")
            if e != prior["library_rel"] and e > max(FAST, prior["library_rel"] or 0.0):
                failures.append(f"G2b {p['kstats_call']}: changed to {e:.3g}, above "
                                f"{FAST:g} and above {prior['library_rel']:.3g} before")
        if cls == "pr" and e != prior["library_rel"]:
            failures.append(f"G2 {p['kstats_call']}: the pair route's observation changed")
        if cls == "fs":
            if e > FAST:
                failures.append(f"G1 {p['kstats_call']}: {e:.3g} above {FAST:g}")
            if p["verdict"] == "inferior":
                failures.append(f"G1 {p['kstats_call']}: inferior to Excel ({e:.3g})")
    for name, after in elsewhere.items():
        prior = before["elsewhere"][name]
        changed = [k for k in after if k in prior
                   and after[k].get("library_rel") != prior[k]["library_rel"]]
        report["changed"][name] = len(changed)
        for k in changed:
            e = after[k].get("library_rel")
            if e is None or e > FAST:
                failures.append(f"G4 {after[k]['kstats_call']}: changed to {e} in the {name}")
            if after[k]["verdict"] == "inferior" and prior[k]["verdict"] != "inferior":
                report["new"].append((name, after[k]["kstats_call"]))
                failures.append(f"G4 {after[k]['kstats_call']}: newly inferior in the {name}")
    for k, route in sorted(routes.items()):
        if route is None:
            continue
        now = cost_after[k]
        if route == "fs":
            limit, base = FAST_COST, cost_before_rules[k]
        else:
            limit, base = PAIR_COST, before["cost_us"][k]
        report["cost"].append((k, route, base, now))
        if now > limit * base:
            failures.append(f"G5 {k} ({route}): {now:.1f} us, above {limit:g} x {base:.1f}")
    return failures, report


def check():
    with open(BEFORE, encoding="utf-8") as f:
        before = json.load(f)
    after_rows, after_empty = read_cost(COST_GRID)
    rules_rows, rules_empty = read_cost(COST_BEFORE_RULES)
    cost_after = {k: float(r["us_per_call"]) - after_empty for k, r in after_rows.items()}
    cost_rules = {k: float(r["us_per_call"]) - rules_empty for k, r in rules_rows.items()}
    routes = {k: cost_route(r) for k, r in after_rows.items() if r["function"] != "Empty"}
    failures, report = judge(S1.verdicts(GRID),
                             {name: S1.verdicts(path) for name, path in ELSEWHERE},
                             cost_after, cost_rules, routes, before)
    for cls, c in sorted(report["classes"].items()):
        print(f"  {cls}  {c['points']:>3} points: worst {c['worst']:.3g} (before "
              f"{c['worst_before']:.3g}); inferior to Excel {c['inferior']}; changed {c['changed']}")
    for name, n in report["changed"].items():
        print(f"  {name}: changed {n}")
    for k, route, base, now in report["cost"]:
        print(f"  cost {k} {route}: {base:9.2f} -> {now:9.2f} us")
    for text in failures:
        print(f"FAIL: {text}")
    if failures:
        print(f"REJECTED: {len(failures)} finding(s)")
        return 1
    print("ACCEPTED: G1 to G5 hold")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    ap.add_argument("--build", action="store_true")
    ap.add_argument("--freeze-before", action="store_true")
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--model", action="store_true")
    a = ap.parse_args(argv)
    if a.model:
        return model()
    if a.build:
        return _with_design(S1.build, a.check)
    if a.freeze_before:
        return freeze_before()
    if a.check:
        return check()
    ap.error("choose --build, --freeze-before, --check or --model")
    return 2


if __name__ == "__main__":
    sys.exit(main())
