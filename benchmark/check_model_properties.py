#!/usr/bin/env python3
"""
Properties of the modelled routes, on seeded random inputs (#332).

Excel grids find an error at the points they hold. A distribution function
also has properties that hold everywhere: it is monotone, P + Q is one, an
inverse takes its probability back. This check asks for them at thousands of
random points, at the seams between two algorithms and at the ends of the
Double range, on the Python ports of the VBA routes, in seconds and without
Excel. The properties are in _property_checks.py, the ports in
_property_models.py; model_properties.json fixes the seed and the size.

A port says something about the library only while it is the library's:

  source     the VBA code each route can reach is the code the port was last
             compared with (comments and layout do not count);
  fidelity   on the main grid the port stays within the route's max_ulps of
             every committed Excel observation it covers, and still covers as
             many of them as recorded;
  coverage   the port answers at least four sampled values in five: the rest
             reach branches it does not hold.

After a change to the VBA of a route, bring the port in line, export the grid,
and record the new source with --rebind, which writes only when everything
else passes.

A failure is a finding about the model, not yet about Excel. The check prints
a reproducer with the shortest arguments that still fail, as a module that
promote_grid_rows.py takes with --generator; Excel then confirms or refutes
that row. A confirmed or pending finding with an open issue may be listed in
open_findings, with its domain, a limit and its points. It is reported on
every run, a larger error still fails, and so does an entry whose points no
longer fail.

    python check_model_properties.py [--route NAME ...] [--seed N]
        [--scale K] [--jobs N] [--reproducer FILE] [--rebind]
"""
import argparse
import csv
import json
import math
import os
import re
import sys
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor

import _property_checks as P
import _property_models as M

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG = os.path.join(HERE, "model_properties.json")
GRID = os.path.join(HERE, "probability_accuracy_grid.csv")
ROUTE_FIELDS = {"source_sha256", "observations", "cases", "references"}
FINDING_FIELDS = {"issue", "check", "functions", "regimes", "domain", "limit", "points"}
DOMAINS = {                                             # what a finding may be confined by
    "parameter_sum": lambda args: math.fsum(args[1:]),
    "distance_to_half": lambda args: abs(args[0] - 0.5),
    "distance_to_one": lambda args: 1.0 - args[0],
}
MIN_CASES = 50
MAX_UNMODELLED = 0.2          # share of the sampled values a port may leave unanswered


def load(path=CONFIG):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def config_problems(config, routes=M.ROUTES):
    """Why the configuration cannot be used, as messages."""
    out = []
    if config.get("schema_version") != 1 or not isinstance(config.get("seed"), int):
        out.append("schema_version must be 1 and seed an integer")
    recorded = config.get("routes", {})
    names = {r.name for r in routes}
    for name in sorted(names ^ set(recorded)):
        out.append(f"route {name}: " + ("not in model_properties.json" if name in names else "has no port"))
    for name in sorted(names & set(recorded)):
        entry = recorded[name]
        if set(entry) != ROUTE_FIELDS:
            out.append(f"route {name}: fields must be {sorted(ROUTE_FIELDS)}")
        elif not (entry["cases"] >= MIN_CASES and entry["observations"] > 0
                  and 0 <= entry["references"] <= entry["cases"]):
            out.append(f"route {name}: needs {MIN_CASES} cases or more, an observation, "
                       "and no more references than cases")
    known = {f for r in routes for f in r.functions}
    for n, finding in enumerate(config.get("open_findings", ())):
        if set(finding) != FINDING_FIELDS:
            out.append(f"open finding {n}: fields must be {sorted(FINDING_FIELDS)}")
        elif not (isinstance(finding["issue"], int) and finding["functions"]
                  and set(finding["points"]) == set(finding["functions"]) and all(finding["points"].values())
                  and set(finding["functions"]) <= known and finding["check"] in ("reference", "round trip")
                  and finding["regimes"] and finding["domain"] and set(finding["domain"]) <= set(DOMAINS)
                  and len(finding["limit"]) == 1 and set(finding["limit"]) <= {"relative", "absolute"}
                  and _bounds(*finding["limit"].values())
                  and all(len(ends) == 2 and _bounds(*ends) for ends in finding["domain"].values())):
            out.append(f"open finding {n}: needs an issue number, modelled functions with a point each, "
                       "the check 'reference' or 'round trip', regimes, a finite domain and one finite limit")
    return out


_ERROR = re.compile(r"relative error (?P<relative>\S+), guarantee \S+, absolute error (?P<absolute>\S+)$")


def covered(finding, route, failure):
    """Whether an open finding accounts for a failure."""
    if failure.check != finding["check"] or failure.function not in finding["functions"]:
        return False
    args = failure.points[0]
    error = _ERROR.match(failure.detail)                    # a silent wrong value never matches
    return (route.regime(failure.function, args) in finding["regimes"]
            and all(low <= DOMAINS[name](args) <= high for name, (low, high) in finding["domain"].items())
            and error is not None
            and all(float(error[kind]) <= limit for kind, limit in finding["limit"].items()))


def witness_problems(finding, contracts, functions=None):
    """The listed points that say the entry is out of date: the port no longer
    fails there, or fails in a way the entry does not cover, such as an error
    beyond its limit. They are asked at every run, whatever the seed samples."""
    out = []
    for function in finding["functions"]:
        route = M.route_of(function)
        checker = P.Checker(route, contracts, functions)
        for point in map(tuple, finding["points"][function]):
            detail = checker.fails(finding["check"], function, [point])
            if not detail:
                out.append((function, point, "no longer fails: remove the point or the entry"))
            elif not covered(finding, route, P.Failure(finding["check"], function, (point,), detail)):
                out.append((function, point, f"not covered by the entry: {detail}"))
    return out


def _bounds(*values):
    return all(isinstance(v, (int, float)) and math.isfinite(v) for v in values)


def examine(job):
    """Everything about one route; runs in a worker process."""
    name, entry, seed, scale, findings, rows = job
    started = time.perf_counter()
    route, contracts = M.by_name(name), P.Contracts()
    digest, units = M.source_digest(route.roots, M.read_sources())
    fidelity = P.fidelity(route, rows)
    cases = max(1, int(entry["cases"] * scale))
    checker, failures, _ = P.run_route(route, contracts, seed, cases, int(entry["references"] * scale),
                                       limit=10 ** 6 if findings else 5)
    known = [f for f in failures if any(covered(k, route, f) for k in findings)]
    new = [f for f in failures if f not in known][:5]
    shrunk = [checker.shrink(f) for f in new]
    return {"name": name, "digest": digest, "units": units, "fidelity": fidelity,
            "counts": checker.counts, "unmodelled": checker.unmodelled, "known": known, "new": new,
            "shrunk": shrunk, "rows": P.reproducer_rows(checker, shrunk),
            "seconds": time.perf_counter() - started}


def source_and_fidelity(result, entry):
    """What disqualifies the port, as messages; the first field marks the source."""
    route, f, out = M.by_name(result["name"]), result["fidelity"], []
    if result["digest"] != entry["source_sha256"]:
        out.append(("source", "the VBA code it stands for changed since the port was compared with it"))
    if f.worst > route.max_ulps:
        out.append(("fidelity", f"{f.worst} units in the last place from Excel at {f.worst_at}, "
                                f"limit {route.max_ulps}"))
    if f.rows < entry["observations"]:
        out.append(("fidelity", f"covers {f.rows} committed observations, {entry['observations']} recorded"))
    unanswered = sum(result["unmodelled"].values())
    if unanswered > MAX_UNMODELLED * result["counts"]["values"]:
        out.append(("coverage", f"answers only {result['counts']['values'] - unanswered} of "
                                f"{result['counts']['values']} sampled values"))
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[1])
    ap.add_argument("--route", action="append", default=[], help="only this route; repeatable")
    ap.add_argument("--seed", type=int, help="another seed than the recorded one")
    ap.add_argument("--scale", type=float, default=1.0, help="multiply the recorded number of cases")
    ap.add_argument("--jobs", type=int, default=os.cpu_count() or 1)
    ap.add_argument("--reproducer", metavar="FILE", help="write the reproducer of new findings here")
    ap.add_argument("--rebind", action="store_true",
                    help="record the current VBA source and coverage, if everything else passes")
    a = ap.parse_args(argv)

    config = load()
    problems = config_problems(config)
    if problems:
        print("FAIL: model_properties.json")
        for p in problems:
            print("  - " + p)
        return 1
    names = [r.name for r in M.ROUTES if not a.route or r.name in a.route]
    if set(a.route) - set(names):
        print(f"FAIL: unknown route {sorted(set(a.route) - set(names))}")
        return 1
    if a.rebind and (a.route or a.seed is not None or a.scale != 1.0):
        print("FAIL: --rebind needs the whole recorded run")
        return 1
    with open(GRID, newline="", encoding="utf-8") as f:
        grid = list(csv.DictReader(f))
    findings, contracts = config["open_findings"], P.Contracts()
    seed = config["seed"] if a.seed is None else a.seed
    started = time.perf_counter()
    jobs = [(n, config["routes"][n], seed, a.scale, findings,
             [r for r in grid if r["function"] in M.by_name(n).functions]) for n in names]
    jobs.sort(key=lambda j: -j[1]["cases"] * (j[0] in SLOW))
    with ProcessPoolExecutor(max(1, a.jobs)) as pool:
        results = {r["name"]: r for r in pool.map(examine, jobs)}

    failed, moved, rows, notes, totals = False, False, [], [], Counter()
    print(f"{'route':31} {'Excel rows':>10} {'equal':>6} {'max ulp':>7} {'cases':>6} {'values':>7} "
          f"{'no port':>7} {'reversals':>9} {'time':>6}")
    for name in names:
        r = results[name]
        f = r["fidelity"]
        totals += r["counts"]
        print(f"{name:31} {f.rows:10} {f.exact:6} {f.worst:7} {r['counts']['cases']:6} "
              f"{r['counts']['values']:7} {sum(r['unmodelled'].values()):7} {r['counts']['reversals']:9} "
              f"{r['seconds']:5.1f}s")
        for kind, message in source_and_fidelity(r, config["routes"][name]):
            if kind == "source" and a.rebind:
                moved = True
                continue
            failed = True
            print(f"  FAIL {kind}: {message}")
        for before, after in zip(r["new"], r["shrunk"]):
            failed = True
            note = f"{after.check}: {after.function} at {', '.join(map(str, after.points))}: {after.detail}"
            notes.append(note)
            print(f"  FAIL {note}")
            print(f"       first seen at {', '.join(map(str, before.points))}")
        rows += r["rows"]
    for finding in findings:
        if not {M.route_of(f).name for f in finding["functions"]} & set(names):
            continue
        hits = sum(1 for n in names for k in results[n]["known"] if covered(finding, M.by_name(n), k))
        print(f"OPEN FINDING #{finding['issue']}: {', '.join(finding['functions'])}, "
              + ", ".join(f"{name} in {limits}" for name, limits in finding["domain"].items())
              + f": {hits} value(s) of this run beyond the guarantee and within "
              + ", ".join(f"{limit} {kind}" for kind, limit in finding["limit"].items()))
        for function, point, message in witness_problems(finding, contracts):
            failed = True
            print(f"  FAIL open finding #{finding['issue']}: {function}{point} {message}")
    if rows:
        text = P.reproducer(rows, notes)
        if a.reproducer:
            with open(a.reproducer, "w", encoding="utf-8", newline="\n") as f:
                f.write(text)
            print(f"\nreproducer: {a.reproducer}")
        else:
            print("\nreproducer (save it, or pass --reproducer FILE):\n\n" + text)
    if a.rebind and not failed:
        for name in names:
            config["routes"][name]["source_sha256"] = results[name]["digest"]
            config["routes"][name]["observations"] = results[name]["fidelity"].rows
        with open(CONFIG, "w", encoding="utf-8", newline="\n") as f:
            f.write(json.dumps(config, indent=2) + "\n")
        print("model_properties.json: " + ("new source recorded" if moved else "source unchanged"))
    print(f"{'FAIL' if failed else 'PASS'}: model properties, seed {seed}: {totals['values']} values, "
          f"{totals['steps']} steps, {totals['sums']} sums, {totals['round trips']} round trips, "
          f"{totals['references']} references in {time.perf_counter() - started:.0f}s")
    return 1 if failed else 0


SLOW = {"beta", "f", "student_t", "gamma", "chi_square"}

if __name__ == "__main__":
    sys.exit(main())
