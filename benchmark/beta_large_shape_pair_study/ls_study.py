"""
#495 (PREREGISTRATION.md): the holdout of the incomplete beta at large shapes
carried as pairs of Doubles, and the judge of its rules.

The grid is benchmark/excel_function_map/beta_large_shape_holdout_grid.csv,
in the format of the Excel floor grid, exported by
Export_BetaLargeShapeHoldout as the study export xls_shape. No point of it is
in an earlier holdout. Every shape is an integer, so that the reference is a
Binomial tail summed term by term (ls_reference.py).

Classes of points, all with A + B >= 1E5 but the last:

  bt  K_STATS_Beta_Cumulative and _Survival;
  bn  K_STATS_Binomial_Cumulative and _Survival;
  nb  K_STATS_NegativeBinomial_Cumulative and _Survival;
  fd  K_STATS_F_Cumulative and _Survival;
  in  K_STATS_Beta_InverseCumulative and K_STATS_F_InverseCumulative;
  ed  the Beta and Binomial cumulative with A + B below 1E5, where the rule
      does not answer;
  cp  the Binomial cumulative and survival with more trials than the library
      accepts (PROB_DS_MAX_BINOMIAL_KERNEL_N): it returns an error there
      (Amendment 1).

Rules, on the exported grids (--check), against the export of the source of
before (ls_before.json, written by --freeze-before):

  L1  accuracy    every bt, bn, nb and fd point is within ACCURACY of the
                  reference;
  L2  floor       no such point is inferior to Excel, every row holds an
                  observation and no library value is ERROR;
  L3  the defect  each of the 16 floor-grid points of the issue is within
                  ACCURACY;
  L4  inverse     every in point is within INVERSE and is not newly inferior
                  to Excel;
  L5  edges       no ed observation changes, and the library still refuses
                  every cp point;
  L6  elsewhere   in the floor grid of #493 and in the seven earlier holdouts
                  no point is newly inferior to Excel with a library error
                  above LOSS, and none has more inferior points than before.

    python ls_study.py --build           write the holdout grid (blank observations)
    python ls_study.py --build --check   fail if the committed grid's keys differ
    python ls_study.py --model           the rule against today on the holdout, in the model
    python ls_study.py --freeze-before   keep the verdicts of the source of before
    python ls_study.py --check           judge the exported grids; exit 0 when L1-L6 hold
"""
import argparse
import json
import math
import os
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(BENCH, "student_t_far_tail_study"))
sys.path.insert(0, HERE)
import tt_study as S8  # noqa: E402
import ls_model as LS  # noqa: E402
import ls_reference as R  # noqa: E402

S1, P = S8.S1, S8.P
GRID = os.path.join(S1.MAP, "beta_large_shape_holdout_grid.csv")
BEFORE = os.path.join(HERE, "ls_before.json")
ISSUE = "#495"
ACCURACY = 1e-14         # L1, L3: the floor of CONTRIBUTING.md
INVERSE = 1e-12          # L4: the inverse guarantee of #327
LOSS = 3e-14             # L6: a newly inferior point above it is a real loss
ELSEWHERE = S8.ELSEWHERE + (("holdout of #365", S8.GRID),)
JUDGED = ("bt", "bn", "nb", "fd")
Z = (-5.5, -2.5, -0.7, 0.2, 1.3, 3.4, 6.1)       # standard deviations from the mean
BETA_SHAPES = ((60000, 60000), (30000, 270000), (4000000, 1000000), (500000, 20000000),
               (50000000, 50000000))
BINOMIAL = ((250000, 0.5), (3000000, 0.2), (40000000, 0.03), (100000000, 0.5))
NEGATIVE_BINOMIAL = ((150000, 0.4), (5000000, 0.9))
F_DF = ((200000, 300000), (2000000, 400000), (60000000, 80000000))
INVERSE_P = (0.01, 0.5, 0.975)
INVERSE_BETA = ((60000, 60000), (4000000, 1000000))
INVERSE_F = ((200000, 300000), (60000000, 80000000))
EDGE_BETA = (49999, 49999)
EDGE_BINOMIAL = (99990, 0.3)
EDGE_Z = (-2.5, 0.2, 3.4)
BINOMIAL_MAX_N = 10000000        # PROB_DS_MAX_BINOMIAL_KERNEL_N: beyond it the library refuses
DEFECT_CALLS = (
    "K_STATS_Beta_Survival(0.500003535533906;10000000000;10000000000)",
    "K_STATS_Beta_Cumulative(0.500003535533906;10000000000;10000000000)",
    "K_STATS_F_Cumulative(1;100000000;100000000)",
    "K_STATS_F_Survival(1;100000000;100000000)",
    "K_STATS_Binomial_Survival(5000000;10000000;0.5)",
    "K_STATS_Binomial_Cumulative(5000000;10000000;0.5)",
    "K_STATS_Binomial_Survival(9002846;10000000;0.9)",
    "K_STATS_Binomial_Survival(501500;1000000;0.5)",
    "K_STATS_Beta_Survival(0.5;1000000;1000000)",
    "K_STATS_Beta_Cumulative(0.5;1000000;1000000)",
    "K_STATS_Binomial_Survival(9000000;10000000;0.9)",
    "K_STATS_Binomial_Cumulative(9000000;10000000;0.9)",
    "K_STATS_Binomial_Survival(500000;1000000;0.5)",
    "K_STATS_Binomial_Cumulative(500000;1000000;0.5)",
    "K_STATS_F_Cumulative(1;1000000;1000000)",
    "K_STATS_F_Survival(1;1000000;1000000)")


def _f_arg(x, d1, d2):
    return d1 * x / (d1 * x + d2)


def _f_quantile(p, d1, d2):
    u = R.quantile(p, d1 / 2, d2 / 2)
    return u / (1 - u) * d2 / d1


# function -> the value from the Binomial tail, at mpf arguments; integer shapes
REFERENCE = {
    "Beta_Cumulative": lambda x, a, b: R.lower(x, a, b),
    "Beta_Survival": lambda x, a, b: R.upper(x, a, b),
    "Binomial_Cumulative": lambda k, n, p: R.lower(1 - p, n - k, k + 1),
    "Binomial_Survival": lambda k, n, p: R.lower(p, k + 1, n - k),
    "NegativeBinomial_Cumulative": lambda f, s, p: R.lower(p, s, f + 1),
    "NegativeBinomial_Survival": lambda f, s, p: R.lower(1 - p, f + 1, s),
    "F_Cumulative": lambda x, d1, d2: R.lower(_f_arg(x, d1, d2), d1 / 2, d2 / 2),
    "F_Survival": lambda x, d1, d2: R.upper(_f_arg(x, d1, d2), d1 / 2, d2 / 2),
    "Beta_InverseCumulative": lambda p, a, b: R.quantile(p, a, b),
    "F_InverseCumulative": _f_quantile,
}


def _digits(value):
    """The Double nearest value that 15 significant digits write exactly."""
    return float(f"{value:.15g}")


def design():
    """(class, function, arguments)."""
    out = []

    def add(cls, fn, *args):
        point = (cls, fn, tuple(float(a) for a in args))
        if point not in out:
            out.append(point)

    def beta_x(a, b, z):
        n = a + b
        return _digits(a / n + z * math.sqrt(a * b / (n * n * (n + 1.0))))

    for a, b in BETA_SHAPES:
        for z in Z:
            for fn in ("Beta_Cumulative", "Beta_Survival"):
                add("bt", fn, beta_x(a, b, z), a, b)
    for n, p in BINOMIAL:
        for z in Z:
            k = round(n * p + z * math.sqrt(n * p * (1 - p)))
            for fn in ("Binomial_Cumulative", "Binomial_Survival"):
                add("bn" if n <= BINOMIAL_MAX_N else "cp", fn, k, n, p)
    for s, p in NEGATIVE_BINOMIAL:
        for z in Z:
            f = round(s * (1 - p) / p + z * math.sqrt(s * (1 - p)) / p)
            for fn in ("NegativeBinomial_Cumulative", "NegativeBinomial_Survival"):
                add("nb", fn, f, s, p)
    for d1, d2 in F_DF:
        for z in Z:
            u = beta_x(d1 / 2, d2 / 2, z)
            x = _digits(u / (1 - u) * d2 / d1)
            for fn in ("F_Cumulative", "F_Survival"):
                add("fd", fn, x, d1, d2)
    for a, b in INVERSE_BETA:
        for p in INVERSE_P:
            add("in", "Beta_InverseCumulative", p, a, b)
    for d1, d2 in INVERSE_F:
        for p in INVERSE_P:
            add("in", "F_InverseCumulative", p, d1, d2)
    for z in EDGE_Z:
        add("ed", "Beta_Cumulative", beta_x(*EDGE_BETA, z), *EDGE_BETA)
        n, p = EDGE_BINOMIAL
        add("ed", "Binomial_Cumulative", round(n * p + z * math.sqrt(n * p * (1 - p))), n, p)
    return out


def _with_design(function, *args):
    saved = S1.design, S1.GRID, dict(S1.REFERENCE)
    S1.design, S1.GRID = design, GRID
    S1.REFERENCE.update(REFERENCE)
    try:
        return function(*args)
    finally:
        S1.design, S1.GRID = saved[0], saved[1]
        S1.REFERENCE.clear()
        S1.REFERENCE.update(saved[2])


def overlap():
    """Points of this design that are in an earlier holdout: must be none."""
    earlier = set()
    for d in (S1.design, S8.S7.S2.design, S8.S7.S4.design, S8.S7.S5.design, S8.S7.S6.design,
              S8.S7.design, S8.design):
        earlier |= {(fn, args) for _, fn, args in d()}
    return [(fn, args) for _, fn, args in design() if (fn, args) in earlier]


def model_value(fn, args, rule=True):
    """The library's value in the model, for the judged classes and the edges."""
    if fn == "Beta_Cumulative":
        x, a, b = args
        return LS.beta_regularized(x, 1.0 - x, a, b, rule)
    if fn == "Beta_Survival":
        x, a, b = args
        return LS.beta_regularized(1.0 - x, x, b, a, rule)
    if fn == "Binomial_Cumulative":
        k, n, p = args
        return LS.beta_regularized(1.0 - p, p, n - k, k + 1.0, rule)
    if fn == "Binomial_Survival":
        k, n, p = args
        return LS.beta_regularized(p, 1.0 - p, k + 1.0, n - k, rule)
    if fn == "NegativeBinomial_Cumulative":
        f, s, p = args
        return LS.beta_regularized(p, 1.0 - p, s, f + 1.0, rule)
    if fn == "NegativeBinomial_Survival":
        f, s, p = args
        return LS.beta_regularized(1.0 - p, p, f + 1.0, s, rule)
    if fn in ("F_Cumulative", "F_Survival"):
        return LS.f_tail(*args, upper=fn == "F_Survival", rule=rule)
    raise KeyError(fn)


def model():
    by_class = {}
    for cls, fn, args in design():
        if cls not in JUDGED:
            continue
        with mp.workdps(60):
            ref = REFERENCE[fn](*[mp.mpf(a) for a in args])
        s = by_class.setdefault(cls, [0, 0.0, 0.0, 0, None])
        today = P.rel(model_value(fn, args, rule=False), ref)
        rule = P.rel(model_value(fn, args), ref)
        s[0] += 1
        s[1] = max(s[1], today)
        if rule >= s[2]:
            s[2], s[4] = rule, (fn, args)
        s[3] += today > 1e-13
    for cls, (n, today, rule, above, where) in sorted(by_class.items()):
        print(f"  {cls}  {n:>3} points: today worst {today:.3g}, {above} above 1E-13; "
              f"rule worst {rule:.3g} at {where[0]}{where[1]}")
    return 0


def defect_points(floor):
    """{call: library relative error} at the floor-grid points of the issue."""
    by_call = {p["kstats_call"]: p for p in floor.values()}
    return {call: (by_call[call].get("library_rel") if call in by_call else None)
            for call in DEFECT_CALLS}


def freeze_before():
    elsewhere = {name: S1._slim(S1.verdicts(path)) for name, path in ELSEWHERE}
    data = {"issue": ISSUE, "holdout": S1._slim(S1.verdicts(GRID)),
            "defect": defect_points(S1.verdicts(S1.FB.GRID)), "elsewhere": elsewhere}
    with open(BEFORE, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, indent=1)
        f.write("\n")
    print(f"kept {len(data['holdout'])} holdout verdicts, {len(data['defect'])} points of the "
          f"issue and the verdicts of {len(elsewhere)} other grids in {BEFORE}")
    return 0


def judge(holdout, defect, elsewhere, before):
    """(failures, report); elsewhere maps a grid's name to its verdicts after."""
    failures, report = [], {"classes": {}, "new": []}

    def inferior(points):
        return {k for k, p in points.items() if p["verdict"] == "inferior"}

    for k, p in sorted(holdout.items()):
        cls = k.split(":")[0]
        c = report["classes"].setdefault(cls, {
            "points": 0, "worst": 0.0, "worst_before": 0.0, "inferior": 0, "inferior_before": 0,
            "changed": 0})
        c["points"] += 1
        prior = before["holdout"][k]
        c["worst_before"] = max(c["worst_before"], prior["library_rel"] or 0.0)
        c["inferior_before"] += prior["verdict"] == "inferior"
        refused = p["verdict"] == "library error" or bool(p.get("library_missing"))
        if cls == "cp":
            if not refused:
                failures.append(f"L5 {p['kstats_call']}: the library answers beyond its cap")
            continue
        if refused:
            failures.append(f"L2 {p['kstats_call']}: the library returns an error")
            continue
        e = p.get("library_rel")
        if e is None:
            failures.append(f"L2 {p['kstats_call']}: no relative error")
            continue
        c["worst"] = max(c["worst"], e)
        c["inferior"] += p["verdict"] == "inferior"
        c["changed"] += e != prior["library_rel"]
        if cls == "ed":
            if e != prior["library_rel"]:
                failures.append(f"L5 {p['kstats_call']}: the observation changed where the "
                                "rule does not answer")
        elif cls == "in":
            if e > INVERSE:
                failures.append(f"L4 {p['kstats_call']}: {e:.3g} above {INVERSE:g}")
            if p["verdict"] == "inferior" and prior["verdict"] != "inferior":
                failures.append(f"L4 {p['kstats_call']}: newly inferior to Excel ({e:.3g})")
        else:
            if e > ACCURACY:
                failures.append(f"L1 {p['kstats_call']}: {e:.3g} above {ACCURACY:g}")
            if p["verdict"] == "inferior":
                failures.append(f"L2 {p['kstats_call']}: inferior to Excel ({e:.3g}, "
                                f"Excel {p.get('excel_rel', 0.0):.3g})")
    worst = 0.0
    for call in sorted(before["defect"]):
        e = defect.get(call)
        if e is None or e > ACCURACY:
            failures.append(f"L3 {call}: {e} above {ACCURACY:g}")
        worst = max(worst, 1.0 if e is None else e)
    report["defect"] = {"points": len(before["defect"]), "worst": worst,
                        "worst_before": max(v or 0.0 for v in before["defect"].values())}
    for name, after in elsewhere.items():
        prior = before["elsewhere"][name]
        now, then = inferior(after), inferior(prior)
        report[name] = {"inferior_before": len(then), "inferior_after": len(now),
                        "changed": sum(after[k].get("library_rel") != prior[k]["library_rel"]
                                       for k in after if k in prior)}
        for k in sorted(now - then):
            p = after[k]
            e = p.get("library_rel", 1.0)
            report["new"].append((name, p["kstats_call"], prior[k]["library_rel"], e,
                                  p.get("excel_rel")))
            if e > LOSS:
                failures.append(f"L6 {p['kstats_call']}: newly inferior in the {name} at "
                                f"{e:.3g}, above {LOSS:g}")
        if len(now) > len(then):
            failures.append(f"L6 {len(now)} points of the {name} inferior, {len(then)} before")
    return failures, report


def check():
    with open(BEFORE, encoding="utf-8") as f:
        before = json.load(f)
    elsewhere = {name: S1.verdicts(path) for name, path in ELSEWHERE}
    failures, report = judge(S1.verdicts(GRID), defect_points(elsewhere["floor grid"]),
                             elsewhere, before)
    for cls, c in sorted(report["classes"].items()):
        print(f"  {cls}  {c['points']:>3} points: worst {c['worst']:.3g} (before "
              f"{c['worst_before']:.3g}); inferior to Excel {c['inferior']} (before "
              f"{c['inferior_before']}); changed {c['changed']}")
    d = report["defect"]
    print(f"  the {d['points']} floor-grid points of {ISSUE}: worst {d['worst']:.3g} "
          f"(before {d['worst_before']:.3g})")
    for name, _ in ELSEWHERE:
        r = report[name]
        print(f"  {name}: inferior to Excel {r['inferior_after']} (before "
              f"{r['inferior_before']}); changed {r['changed']}")
    for name, call, was, now, excel in report["new"]:
        print(f"  newly inferior ({name}): {call}  {was:.3g} -> {now:.3g}  Excel {excel:.3g}")
    for text in failures:
        print(f"FAIL: {text}")
    if failures:
        print(f"REJECTED: {len(failures)} finding(s)")
        return 1
    print("ACCEPTED: L1 to L6 hold")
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
