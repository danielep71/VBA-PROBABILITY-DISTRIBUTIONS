#!/usr/bin/env python3
"""
Negative and positive fixtures of check_model_properties.py (#332).

  1. Each property: a port broken for that property alone fails it, and the
     port as it stands does not.
  2. Each seam between two algorithms: a step placed at the seam, far smaller
     than the distance between random points can show, is found by the Doubles
     on either side of it.
     So are two defects the library itself had: the jump at |t| = 8 until
     #213, and the lost residual of the Normal inverse until #629. The balanced
     Beta errors until #626 are the finding of fixture 6.
  3. Reproducers: a failure shrinks to short arguments that still fail, and
     promote_grid_rows.py appends its rows to a copy of the main grid without
     changing any other row.
  4. Source binding: a changed statement or constant within reach changes the
     digest; a comment, the layout or an unrelated procedure does not.
  5. Fidelity: one moved observation, a lost observation, a stale source and a
     port that answers too few of the sampled values are refused.
  6. Open findings: only the listed function, regime, size and limit are
     covered, a silent wrong value never is, and a point that no longer fails
     is reported.
  7. Configuration: a missing, unknown, thinned or malformed entry is refused.
  8. The run is the same for the same seed and differs for another.

Run: python3 test_model_properties.py   (exit 0 = pass, 1 = fail)
"""
import contextlib
import copy
import csv
import io
import json
import math
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import _property_checks as P  # noqa: E402
import _property_models as M  # noqa: E402
import check_model_properties as C  # noqa: E402

fails = []
CONTRACTS = P.Contracts()
CONFIG = C.load()


def check(condition, message):
    if not condition:
        fails.append(message)


def run(route, functions=None, cases=25, references=0, limit=1):
    return P.run_route(M.by_name(route), CONTRACTS, 332, cases, references, functions, limit)


def scaled(function, factor, where=lambda *a: True):
    """The port of `function` times `factor` where `where(*args)` holds."""
    port = M.model_of(function)
    return {function: lambda *a: min(port(*a) * factor, 1.0) if where(*a) else port(*a)}


def unknown(route, found):
    """The failures that no open finding accounts for."""
    return [f for f in found if not any(C.covered(k, M.by_name(route), f) for k in CONFIG["open_findings"])]


# 1. Every property has a port that fails it --------------------------------
def returns(function, value):
    port = M.model_of(function)
    return {function: lambda *a: value if a[0] > 1.0 else port(*a)}


def wave(function):
    """Alternates by 1E-11 from one Double to the next."""
    port = M.model_of(function)
    return {function: lambda *a: port(*a) * (1 - 1e-11 * (int(a[0].hex().split("p")[0][-1], 16) % 2))}


BROKEN = (
    ("range", "normal", returns("NormalStandard_Cumulative", 1.0 + 2.0 ** -52), 0),
    ("range", "normal", returns("NormalStandard_Survival", math.nan), 0),
    ("range", "normal", returns("NormalStandard_Survival", -5e-324), 0),
    ("range", "student_t", returns("StudentT_Survival", 0), 0),             # an integer is not a Double
    ("range", "normal", returns("NormalStandard_Survival", None), 0),       # nor is nothing at all
    ("monotone", "normal", wave("NormalStandard_Cumulative"), 0),
    ("monotone", "gamma", wave("Gamma_Survival"), 0),
    ("complement", "normal", scaled("NormalStandard_Survival", 1 + 5e-13), 0),
    ("complement", "chi_square", scaled("ChiSquare_Cumulative", 1 - 2e-9), 0),
    ("round trip", "normal_inverse",
     {"NormalStandard_InverseCumulative": lambda p: M.model_of("NormalStandard_InverseCumulative")(p) * (1 + 5e-12)}, 0),
    ("round trip", "gamma_inverse_log",
     {"Gamma_InverseCumulative": lambda *a: M.model_of("Gamma_InverseCumulative")(*a) * (1 + 2e-10)}, 0),
    ("reference", "normal_location_scale", dict(scaled("Normal_Survival", 1 + 3e-13)), 25),
    ("reference", "f", dict(scaled("F_Cumulative", 1 + 3e-10)), 25),
)
for prop, route, functions, references in BROKEN:
    _, found, _ = run(route, functions, references=references, limit=10 ** 6)
    name = next(iter(functions))
    check(any(f.check == prop and f.function in (name, name.replace("Survival", "Cumulative")) for f in found),
          f"{prop}: a broken {name} passes")
# Broken for one property alone: the four others must stay quiet, so that the
# fixture proves this property and not its neighbour.
for prop, route, functions, references in (BROKEN[7], BROKEN[9], BROKEN[11]):
    _, found, _ = run(route, functions, references=references if prop == "reference" else 0, limit=10 ** 6)
    others = {f.check for f in found} - {prop} - ({"complement"} if prop == "reference" else set())
    check(not others, f"{prop}: the fixture of {route} also fails {sorted(others)}")

# A quantile of zero is right only where the true quantile underflows. Constant, so
# neither the range nor the monotone property can see it.
for route, name in (("normal_inverse", "NormalStandard_InverseCumulative"),
                    ("normal_inverse", "NormalStandard_InverseSurvival"),
                    ("lognormal_inverse", "Lognormal_InverseCumulative"),
                    ("gamma_inverse_log", "Gamma_InverseCumulative")):
    for tiny in (0.0, 5e-324):
        _, found, _ = run(route, {name: lambda *a, v=tiny: v}, limit=10 ** 6)
        found = unknown(route, found)
        check({f.check for f in found} == {"round trip"} and all(f.function == name for f in found),
              f"{name} may return {tiny} everywhere")
# Close to one the probability hardly moves with the quantile: the wrong answer is
# 1E-14 away in P and five percent away in X.
for name, sign in (("NormalStandard_InverseCumulative", 1), ("NormalStandard_InverseSurvival", -1)):
    port = M.model_of(name)
    _, found, _ = run("normal_inverse", {name: lambda p, f=port, s=sign: s * 8.0 if p > 1 - 2e-14 else f(p)},
                      cases=CONFIG["routes"]["normal_inverse"]["cases"], limit=10 ** 6)
    check(any(f.check == "round trip" and f.function == name for f in found), f"{name} may return 8 close to one")
    # The guarantee is 1E-12 at every one of these, and is asked for in full.
    checker = P.Checker(M.by_name("normal_inverse"), CONTRACTS)
    for p in (1 - 2.0 ** -53, 1 - 1e-14, 0.99, 0.5 + 2.0 ** -40, 0.01, 1e-300):
        true = float(P._quantile(checker, name, (p,)))
        for off, wrong in ((0.0, False), (0.9e-12, False), (-0.9e-12, False), (1.1e-12, True), (-1.1e-12, True)):
            checker.known[name, (p,)] = true * (1 + off)
            check(bool(checker.no_round_trip(name, name.replace("Inverse", ""), (p,))) == wrong,
                  f"{name}({p!r}) off by {off}: {'accepted' if wrong else 'refused'}")
checker = P.Checker(M.by_name("gamma_inverse_log"), CONTRACTS)
check(checker.value("Gamma_InverseCumulative", (1e-300, 0.5, 1.0)) == 0.0
      and checker.no_round_trip("Gamma_InverseCumulative", "Gamma_Cumulative", (1e-300, 0.5, 1.0)) is None,
      "a quantile that underflows is not accepted as zero")

zero = {"Normal_Survival": lambda *a: 0.0 if a[0] > a[1] else M.model_of("Normal_Survival")(*a)}
_, silent, _ = run("normal_location_scale", zero, references=25, limit=10 ** 6)
check(any(f.detail.startswith("silent wrong") for f in silent), "an exact 0 for a real tail is not reported as silent wrong")

for route in ("normal", "normal_inverse", "student_t", "lognormal"):
    checker, found, _ = run(route, references=5, limit=10 ** 6)
    found = unknown(route, found)
    check(not found, f"{route}: the port as it stands fails: {found[:1]}")
    check(checker.counts["values"] > 0, f"{route}: nothing evaluated")

# 2. Every seam in the first argument is sampled on both sides ---------------
SEAMS = (
    ("normal", scaled("NormalStandard_Survival", 1 + 1e-11, lambda z: z >= M.KM.COEFFICIENTS["raw"]["split"])),
    ("normal_inverse", {"NormalStandard_InverseSurvival":
                        lambda p: M.model_of("NormalStandard_InverseSurvival")(p) * (1 - 1e-10 * (p > 0.97575))}),
    ("beta", scaled("Beta_Cumulative", 1 - 1e-9, lambda x, a, b: x >= (a + 1) / (a + b + 2))),
    ("f", scaled("F_Cumulative", 1 - 1e-9, lambda x, a, b: a != b and x >= (b / a) * (a + 2) / (b + 2))),
    ("student_t", scaled("StudentT_Survival", 1 + 1e-11, lambda t, df: df >= 1e5 and t > 8)),
    ("student_t", scaled("StudentT_Survival", 1 + 1e-11, lambda t, df: df < 1e5 and t > 16)),
    ("student_t", scaled("StudentT_Survival", 1 + 1e-11, lambda t, df: df == 1 and t > 1)),
    ("gamma", scaled("Gamma_Cumulative", 1 - 1e-11, lambda x, a, s: x / s >= a + 1)),
    ("chi_square", scaled("ChiSquare_Cumulative", 1 - 1e-8, lambda x, df: x / 2 >= df / 2 + 1)),
)
for route, functions in SEAMS:
    name = next(iter(functions))
    checker, found, _ = run(route, functions, cases=CONFIG["routes"][route]["cases"], limit=1)
    steps = [f for f in found if f.check == "monotone" and f.function == name]
    if not steps:                                           # P + Q may see it first
        _, found, _ = run(route, functions, limit=10 ** 6)
        steps = [f for f in found if f.check == "monotone" and f.function == name]
    check(steps, f"{route}: a step at the seam of {name} is not found")
    if steps:
        a, b = steps[0].points
        check(P.ulp_distance(a[0], b[0]) <= 4, f"{route}: the seam of {name} is found only between distant points")

# A defect the library had: until #213 the tail above |t| = 8 at large df took the
# continued fraction at a rounded argument, and jumped at the seam.
import above8_model  # noqa: E402


def before_213(t, df):
    if df >= 1e5 and 8 < t < 1e3:
        return above8_model.current_tail(t, df)
    return M.model_of("StudentT_Survival")(t, df)


_, found, _ = run("student_t", {"StudentT_Survival": before_213},
                  cases=CONFIG["routes"]["student_t"]["cases"], limit=1)
check(found and found[0].check == "monotone", f"the source of before #213 passes: {found}")


# Until #629 the refinement of the Normal inverse took CDF(X) - P as it came: lost
# in rounding around the median and towards P = 1.
def before_629(p):
    x = M.KM.inv_cdf_raw(p)
    return M.KM._halley(x, M.KM.cdf(x) - p, M.KM.candidate_pdf(x))


_, found, _ = run("normal_inverse", {"NormalStandard_InverseCumulative": before_629},
                  cases=CONFIG["routes"]["normal_inverse"]["cases"], limit=10 ** 6)
found = [f.points[0][0] for f in found if f.check == "round trip" and f.function == "NormalStandard_InverseCumulative"]
check(any(0 < abs(p - 0.5) < 1e-4 for p in found), "the source of before #629 passes around the median")
check(any(1 - 1e-5 < p for p in found), "the source of before #629 passes towards one")
check(all(abs(p - 0.5) < 1e-2 or p > 0.999 for p in found), "the source of before #629 fails elsewhere too")

# 3. Reproducers ---------------------------------------------------------------
broken = scaled("StudentT_Survival", 1 + 1e-9, lambda t, df: t > 2)
checker, found, _ = run("student_t", broken, references=25, limit=10 ** 6)
first = next(f for f in found if f.check == "reference")
short = checker.shrink(first)
check(checker.misses_reference(short.function, short.points[0]), "the shrunk arguments do not fail")
check(sum(len(repr(v)) for v in short.points[0]) <= 8, f"the reproducer is not short: {short.points[0]}")
ugly = P.Failure("reference", "StudentT_Survival", ((3.1234567890123, 37.123456789012),), "")
check(len(repr(checker.shrink(ugly).points[0][1])) <= 4, "a parameter is not shrunk")
step = next(f for f in found if f.check in ("monotone", "complement"))
pair = checker.shrink(step)
check(checker.fails(pair.check, pair.function, pair.points), "a shrunk step or sum does not fail")

inverse = {"NormalStandard_InverseCumulative": lambda p: 1.5 * M.model_of("NormalStandard_InverseCumulative")(p)}
other, lost, _ = run("normal_inverse", inverse, limit=1)
rows = P.reproducer_rows(checker, [short]) + P.reproducer_rows(other, [other.shrink(lost[0])])
z = float(rows[-1]["reference"])
check(abs(M.model_of("NormalStandard_Cumulative")(z) - float(rows[-1]["arg1"])) < 1e-13 * float(rows[-1]["arg1"]),
      "the reference of an inverse's row is not the quantile")
rows[0]["arg1"] = "2.3125"                                  # arguments the grid does not hold yet
rows[0]["reference"] = P.grid_row(M.by_name("student_t"), short.function, (2.3125, short.points[0][1]),
                                  checker.reference(short.function, (2.3125, short.points[0][1])))["reference"]
rows[-1]["arg1"] = "0.0703125"
rows[-1]["reference"] = "-1.4735"
with tempfile.TemporaryDirectory() as folder:
    grid, module = os.path.join(folder, "grid.csv"), os.path.join(folder, "reproducer.py")
    shutil.copy(C.GRID, grid)
    with open(module, "w", encoding="utf-8") as f:
        f.write(P.reproducer(rows, ["fixture"]))
    command = [sys.executable, "promote_grid_rows.py", "--grid", grid, "--generator", module,
               "--function", rows[0]["function"], "--function", rows[-1]["function"]]
    refused = subprocess.run(command + ["--write"], cwd=HERE, capture_output=True, text=True)
    check(refused.returncode != 0, "promote_grid_rows.py takes new rows without --allow-add")
    done = subprocess.run(command + ["--allow-add", "--write"], cwd=HERE, capture_output=True, text=True)
    check(done.returncode == 0, f"promote_grid_rows.py refuses the reproducer: {done.stdout[-400:]}{done.stderr[-400:]}")
    with open(C.GRID, newline="", encoding="utf-8") as f, open(grid, newline="", encoding="utf-8") as g:
        before, after = list(csv.DictReader(f)), list(csv.DictReader(g))
    check(after[:len(before)] == before, "the promotion changed an existing row")
    check(len(after) == len(before) + 2, f"{len(after) - len(before)} rows appended, not 2")
    check(all(r["observed_vba"] == "" and r["claim"] for r in after[len(before):]),
          "a promoted row has an observation, or no claim")

# 4. Source binding ------------------------------------------------------------
with tempfile.TemporaryDirectory() as folder:
    shutil.copytree(os.path.join(M.ROOT, "src", "modules"), os.path.join(folder, "src", "modules"))
    roots = M.by_name("student_t").roots
    base = M.source_digest(roots, M.read_sources(folder))[0]
    check(base == M.source_digest(roots, M.read_sources())[0], "the digest depends on the folder")

    def digest_with(module, old, new):
        path = os.path.join(folder, "src", "modules", f"M_STATS_PROBDIST_{module}.bas")
        with open(path, "rb") as f:
            raw = f.read()
        check(raw.count(old.encode()) == 1, f"fixture text {old!r} is not unique in {module}")
        try:
            with open(path, "wb") as f:
                f.write(raw.replace(old.encode(), new.encode()))
            return M.source_digest(roots, M.read_sources(folder))[0]
        finally:
            with open(path, "wb") as f:
                f.write(raw)

    # The reach, by another walk: grow the set of names until it is stable.
    index = M.read_sources(folder)
    names = {r.lower() for r in roots}
    while True:
        words = {w.lower() for n in names for text in index[n] for w in M._WORD.findall(text)}
        if words & set(index) <= names:
            break
        names |= words & set(index)
    reach = {text for n in names for text in index[n]}
    check(M.source_digest(roots, index)[1] == len(reach) > 100, "the digest misses code the function can reach")

    seam = "Private Const PROB_T_LDF_MAX_ABS_T As Double = 8#"
    near = "BetaY = BetaY / (DegreesFreedom + BetaY)"
    check(digest_with("TFAMILY", seam, seam.replace("8#", "9#")) != base, "a changed seam keeps the digest")
    check(digest_with("TFAMILY", near, near.replace("+", "-")) != base, "a changed statement keeps the digest")
    deep = "    LogBt = LogBt + LogX + LogY"
    check(digest_with("SPECIALFUNCS", deep, "    LogBt = LogX + LogBt + LogY") != base,
          "a changed statement in another module keeps the digest")
    check(digest_with("TFAMILY", near, near + "      'a comment") == base, "a comment changes the digest")
    check(digest_with("TFAMILY", near, near.replace(" / ", "   /  ")) == base, "layout changes the digest")
    check(digest_with("DISCRETE", "Private Function PROB_DS_TryPoissonCDF( _",
                      "Private Function PROB_DS_TryPoissonCDFx( _") == base,
          "an unrelated procedure changes the digest")

# 5. Fidelity ------------------------------------------------------------------
with open(C.GRID, newline="", encoding="utf-8") as f:
    grid_rows = [r for r in csv.DictReader(f) if r["function"].startswith("StudentT_")]
t_route = M.by_name("student_t")
entry = CONFIG["routes"]["student_t"]
whole = P.fidelity(t_route, grid_rows)
result = {"name": "student_t", "digest": entry["source_sha256"], "fidelity": whole,
          "counts": {"values": 100}, "unmodelled": {"a branch": 20}}
check(C.source_and_fidelity(result, entry) == [], f"the Student t port is refused: {C.source_and_fidelity(result, entry)}")
moved = copy.deepcopy(grid_rows)
row = next(r for r in moved if r["function"] == "StudentT_Survival" and r["observed_vba"])
value = float(P.parse_observed(row["observed_vba"]))
row["observed_vba"] = repr(value * (1 + 16 * 2.0 ** -52))
after_move = P.fidelity(t_route, moved)
check(whole.exact - 1 <= after_move.exact < whole.rows and after_move.exact <= whole.exact,
      "the count of equal observations ignores a moved one")
refusal = C.source_and_fidelity(dict(result, fidelity=after_move), entry)
check([k for k, _ in refusal] == ["fidelity"], "an observation moved by sixteen units or more is accepted")
fewer = [r for r in grid_rows if r is not next(g for g in grid_rows if g["function"] == "StudentT_Survival")]
check(C.source_and_fidelity(dict(result, fidelity=P.fidelity(t_route, fewer)), entry), "a lost observation is accepted")
check([k for k, _ in C.source_and_fidelity(dict(result, digest="0" * 64), entry)] == ["source"],
      "a changed source is accepted")
check([k for k, _ in C.source_and_fidelity(dict(result, unmodelled={"a": 11, "b": 10}), entry)] == ["coverage"],
      "a port that leaves a fifth of the values unanswered is accepted")


def silent_port(*args):
    raise M.NotModelled("nothing")


checker, found, _ = run("normal", {"NormalStandard_Survival": silent_port})
check(not found and 2 * sum(checker.unmodelled.values()) == checker.counts["values"],
      "the values without a port are not counted")

# 6. Open findings -------------------------------------------------------------
beta = M.by_name("beta")
finding = {"issue": 1, "check": "reference", "functions": ["Beta_Survival"], "regimes": ["balanced"],
           "domain": {"parameter_sum": [2e4, 1e5]}, "limit": {"relative": 3e-13},
           "points": {"Beta_Survival": [[0.7, 30000.0, 20000.0]]}}


def failure(function="Beta_Survival", args=(0.7, 3e4, 2e4), detail=P.beyond(1.5e-13, 1e-15, 1e-13),
            kind="reference"):
    return P.Failure(kind, function, (args,), detail)


check(C.covered(finding, beta, failure()), "a failure inside an open finding is not covered")
for label, f in (("another function", failure("Beta_Cumulative")),
                 ("smaller shapes", failure(args=(0.7, 3e3, 2e3))),
                 ("another regime", failure(args=(0.05, 2e3, 4e4))),
                 ("a larger error", failure(detail=P.beyond(3.1e-13, 1e-15, 1e-13))),
                 ("a silent wrong value", failure(detail="silent wrong: relative error 1e-13 > 1E-6")),
                 ("another property", failure(kind="monotone"))):
    check(not C.covered(finding, beta, f), f"an open finding covers {label}")
half = {"issue": 1, "check": "round trip", "functions": ["NormalStandard_InverseCumulative"], "regimes": ["all"],
        "domain": {"distance_to_half": [0.0, 1e-3]}, "limit": {"absolute": 3e-16}, "points": {}}
one = dict(half, regimes=["deep_tail"], domain={"distance_to_one": [0.0, 1e-5]}, limit={"relative": 2e-9})
for entry_, p, accepted, refused in ((half, 0.5 + 1e-9, P.beyond(1e-7, 2.9e-16, 1e-12), P.beyond(1e-7, 3.1e-16, 1e-12)),
                                     (one, 1 - 1e-14, P.beyond(1e-9, 1e-8, 1e-12), P.beyond(2.1e-9, 1e-17, 1e-12))):
    at = {"function": "NormalStandard_InverseCumulative", "kind": "round trip"}
    normal = M.by_name("normal_inverse")
    check(C.covered(entry_, normal, failure(args=(p,), detail=accepted, **at)), f"the finding at {p!r} is not covered")
    check(not C.covered(entry_, normal, failure(args=(p,), detail=refused, **at)), f"a larger error at {p!r} is covered")
    check(not C.covered(entry_, normal, failure(args=(1.0 - p if entry_ is one else 0.51,), detail=accepted, **at)),
          f"the finding at {p!r} covers another probability")
    check(not C.covered(entry_, normal, failure(args=(p,), detail="returns 0.0, whose probability is 0.5", **at)),
          f"the finding at {p!r} covers a quantile of zero")
def reports(entry_, functions=None):
    return [message.split(":")[0] for _, _, message in C.witness_problems(entry_, CONTRACTS, functions)]


check(reports(dict(finding, points={"Beta_Survival": [[0.5, 3.0, 3.0]]})) == ["no longer fails"],
      "a listed point that passes is not reported")
# The finding #626 closed, with the route it was about: a pair only from A + B = 1E5.
CLOSED_626 = {"issue": 626, "check": "reference", "functions": ["Beta_Cumulative", "Beta_Survival"],
              "regimes": ["balanced"], "domain": {"parameter_sum": [2e4, 1e5]}, "limit": {"relative": 3e-13},
              "points": {"Beta_Cumulative": [[0.16230268996005714, 12834.544768291387, 66254.12196425539],
                                             [0.8727732189982099, 78907.67581707962, 11208.044405353097]],
                         "Beta_Survival": [[0.16230268996005714, 12834.544768291387, 66254.12196425539],
                                           [0.3820448870966016, 33838.79689125944, 55819.978481740545]]}}
BEFORE_626 = {"Beta_Cumulative": lambda x, a, b: M.BM.beta_regularized(x, 1.0 - x, a, b, pair=a + b >= 1e5),
              "Beta_Survival": lambda x, a, b: M.BM.beta_regularized(1.0 - x, x, b, a, pair=a + b >= 1e5)}
check(reports(CLOSED_626) == ["no longer fails"] * 4, "a point of #626 fails again")
check(all(f["issue"] != 626 for f in CONFIG["open_findings"]), "#626 is still listed as open")
for live, source in [(f, {}) for f in CONFIG["open_findings"]] + [(CLOSED_626, BEFORE_626)]:
    check(reports(live, source) == [], f"finding #{live['issue']} has points that pass or outgrow it")
    name = live["functions"][0]
    port = source.get(name) or M.model_of(name)
    at = len(live["points"][name])
    # The points hold the limit whatever the seed samples.
    for factor in (1 - 1e-8, 1 + 1e-8):
        worse = dict(source, **{name: lambda *a, f=port, k=factor: f(*a) * k})
        check(reports(live, worse) == ["not covered by the entry"] * at,
              f"a point of finding #{live['issue']} may grow beyond its limit")
    check(reports(live, dict(source, **{name: lambda *a: 0.25})) == ["not covered by the entry"] * at,
          f"a point of finding #{live['issue']} may take any value")
    check(set(reports(dict(live, limit={k: v / 1e6 for k, v in live["limit"].items()}), source))
          == {"not covered by the entry"}, f"the limit of finding #{live['issue']} is not asked of its points")
    check("not covered by the entry" in reports(dict(live, domain={k: [-2.0, -1.0] for k in live["domain"]}), source),
          f"the points of finding #{live['issue']} may lie outside its domain")

# 7. Configuration -------------------------------------------------------------
check(C.config_problems(CONFIG) == [], f"the configuration is refused: {C.config_problems(CONFIG)}")


def mutated(change):
    config = copy.deepcopy(CONFIG)
    change(config)
    return C.config_problems(config)


good = dict(finding)
for label, change in (
        ("a missing route", lambda c: c["routes"].pop("beta")),
        ("an unknown route", lambda c: c["routes"].update(other=dict(c["routes"]["beta"]))),
        ("a thinned route", lambda c: c["routes"]["beta"].update(cases=5, references=5)),
        ("a route without observations", lambda c: c["routes"]["beta"].update(observations=0)),
        ("a missing field", lambda c: c["routes"]["beta"].pop("source_sha256")),
        ("a seed that is not a number", lambda c: c.update(seed="332")),
        ("a finding without an issue", lambda c: c["open_findings"].append(dict(good, issue=None))),
        ("a finding without points", lambda c: c["open_findings"].append(dict(good, points={}))),
        ("a function of a finding without a point",
         lambda c: c["open_findings"].append(dict(good, functions=["Beta_Survival", "Beta_Cumulative"]))),
        ("a finding with an empty list of points",
         lambda c: c["open_findings"].append(dict(good, points={"Beta_Survival": []}))),
        ("a finding with an infinite limit",
         lambda c: c["open_findings"].append(dict(good, limit={"relative": math.inf}))),
        ("a finding with an infinite domain",
         lambda c: c["open_findings"].append(dict(good, domain={"parameter_sum": [0, math.inf]}))),
        ("a finding with a limit that is not a number",
         lambda c: c["open_findings"].append(dict(good, limit={"relative": math.nan}))),
        ("a finding of another property", lambda c: c["open_findings"].append(dict(good, check="monotone"))),
        ("a finding without a domain", lambda c: c["open_findings"].append(dict(good, domain={}))),
        ("a finding with an unknown domain", lambda c: c["open_findings"].append(dict(good, domain={"x": [0, 1]}))),
        ("a finding with two limits",
         lambda c: c["open_findings"].append(dict(good, limit={"relative": 1e-9, "absolute": 1e-9}))),
        ("a finding without a limit",
         lambda c: c["open_findings"].append({k: v for k, v in good.items() if k != "limit"}))):
    check(mutated(change), f"the configuration accepts {label}")

# The command itself: exit code and message, on the cheapest route.
def command(config, *arguments):
    with tempfile.TemporaryDirectory() as folder:
        path = os.path.join(folder, "model_properties.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump(config, f)
        saved, C.CONFIG, out = C.CONFIG, path, io.StringIO()
        load, C.load = C.load, lambda: load(path)
        try:
            with contextlib.redirect_stdout(out):
                code = C.main(["--jobs", "1", *arguments])
        finally:
            C.CONFIG, C.load = saved, load
        with open(path, encoding="utf-8") as f:
            return code, out.getvalue(), json.load(f)


code, text, _ = command(CONFIG, "--route", "normal")
check(code == 0 and "PASS: model properties" in text, f"the command fails on the live state: {text}")
other_source = copy.deepcopy(CONFIG)
other_source["routes"]["normal"]["source_sha256"] = "0" * 64
code, text, after = command(other_source, "--route", "normal")
check(code == 1 and "FAIL source" in text, "the command passes with a changed source")
code, text, after = command(other_source, "--route", "normal", "--rebind")
check(code == 1 and after == other_source, "--rebind records the source after a partial run")
code, text, _ = command(dict(CONFIG, seed="332"), "--route", "normal")
check(code == 1, "the command passes with a malformed configuration")

# 8. Same seed, same cases -------------------------------------------------------
for route in M.ROUTES:
    draws = []
    for seed in (332, 332, 333):
        sampler = route.sample(P.rng_of(seed, route.name))
        draws.append([next(sampler) for _ in range(5)])
    check(draws[0] == draws[1] != draws[2], f"{route.name}: the cases do not follow the seed")

if fails:
    print("FAIL: model properties")
    for message in fails:
        print("  - " + message)
    sys.exit(1)
print(f"PASS: model properties: {len(BROKEN)} broken ports, {len(SEAMS)} seams, reproducer promoted, "
      "source, fidelity, finding and configuration refusals")
