"""#603: the time per call of the incomplete beta before and after the Loader prefactor of #175.

The repair of #175 was accepted on accuracy alone; the time was not measured.
Since #626 the library takes another route from A + B = 100, so three routes
are timed in one Excel run, on copies of the library's own steps:

  literal  before #175: A Log X + B Log Y - LogBeta, and the fraction of then
  loader   from #175 to #626: the Loader factor, and the same fraction
  library  PROB_TryBetaRegularized as it is now

The grid is ../beta_fraction_study/beta_prefactor_cost_grid.csv, beside
M_STATS_PROBDIST_BFV.bas, which fills it as the study export bpc_cost. Every
point is measured twice, the second time in the opposite order of the routes,
so the difference between the two rounds says how far a time can be trusted.

    python prefactor_cost.py --write    write the grid, without measurements
    python prefactor_cost.py --check    the keys of the grid, then the report
    python prefactor_cost.py            the report
"""
import argparse
import csv
import io
import os
import statistics
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
STUDY = os.path.join(BENCH, "beta_fraction_study")
for folder in (os.path.join(BENCH, "beta_balanced_survival"), STUDY, BENCH):
    sys.path.insert(0, folder)
import beta_route_model as R  # noqa: E402
import bf_grids as G  # noqa: E402

GRID = os.path.join(STUDY, "beta_prefactor_cost_grid.csv")
FIELDS = ("point_id", "class", "kernel", "tail", "a", "b", "x", "calls", "us_per_call", "note",
          "value")
KEYS = 7
ROUTES = ("literal", "loader", "library")
# Balanced shapes below A + B = 1000, where #175 changed the factor; the
# library leaves that factor from A + B = 100.
SHAPES = ((0.5, 0.5), (1.5, 2.5), (2.5, 4.0), (8.0, 12.0), (19.0, 19.0), (30.0, 40.0),
          (45.0, 50.0), (60.0, 90.0), (100.0, 100.0), (150.0, 90.0), (300.0, 400.0), (450.0, 500.0))
PLACES = (-2.5, 0.0, 2.5)        # standard deviations from the mean
ROUNDS = ("first", "second")


def places(a, b):
    """The arguments of one pair of shapes, to three decimals inside (0, 1)."""
    mean = a / (a + b)
    sd = (mean * (1.0 - mean) / (a + b + 1.0)) ** 0.5
    return tuple(min(max(round(mean + k * sd, 3), 0.02), 0.98) for k in PLACES)


def points():
    return [(a, b, x) for a, b in SHAPES for x in places(a, b)]


def rows():
    out = []
    for which in ROUNDS:
        out.append((which, "empty", "", "", "", ""))
        order = ROUTES if which == "first" else ROUTES[::-1]
        for a, b, x in points():
            for route in order:
                out.append((which, route, "C", G.bits(a), G.bits(b), G.bits(x)))
    return [(f"p{i:03d}",) + row + ("",) * (len(FIELDS) - KEYS) for i, row in enumerate(out, 1)]


def text():
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(FIELDS)
    w.writerows(rows())
    return buf.getvalue()


def same_keys():
    with open(GRID, encoding="utf-8-sig", newline="") as f:
        committed = [row[:KEYS] for row in csv.reader(f)]
    return committed == [row[:KEYS] for row in csv.reader(io.StringIO(text()))]


def read(path=GRID):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def steps(route, a, b, x):
    """Steps of the continued fraction of a route, from the binary64 port of the source."""
    trace = {}
    if route == "library":
        R.beta_cumulative(x, a, b, trace)
    else:
        R.beta_cumulative(x, a, b, trace, pair=False,
                          prefactor="loader" if route == "loader" else "sum")
    return trace["iterations"]


def report(measured):
    """One record a point: the net time of each route in each round, its error and its steps."""
    empty, found = {}, {}
    for r in measured:
        if r["note"] != "ok=1":
            raise SystemExit(f"{r['point_id']}: no measurement ({r['note'] or 'blank'}); export bpc_cost")
        us = float(r["us_per_call"])
        if r["kernel"] == "empty":
            empty[r["class"]] = us
            continue
        at = tuple(G.from_bits(r[k]) for k in ("a", "b", "x"))
        slot = found.setdefault(at, {}).setdefault(r["kernel"], {"us": [], "values": set()})
        slot["us"].append(us - empty[r["class"]])
        slot["values"].add(r["value"])
    out = []
    for (a, b, x), routes in found.items():
        ref, point = G.reference("C", x, a, b), {"a": a, "b": b, "x": x, "routes": {}}
        for route in ROUTES:
            slot = routes[route]
            if len(slot["values"]) != 1:
                raise SystemExit(f"{route} at {(a, b, x)}: the two rounds differ in value")
            value = G.from_bits(next(iter(slot["values"])))
            point["routes"][route] = {"us": min(slot["us"]), "spread": max(slot["us"]) / min(slot["us"]) - 1.0,
                                      "error": float(abs((ref - value) / ref)),
                                      "steps": steps(route, a, b, x)}
        out.append(point)
    return out


def ratio(found, route, base, keep=lambda p: True):
    return [p["routes"][route]["us"] / p["routes"][base]["us"] for p in found if keep(p)]


def show(found):
    print("  a      b      x      | us per call             | steps          | relative error")
    print("                       | literal loader library  | before library | literal loader  library")
    for p in found:
        r = [p["routes"][k] for k in ROUTES]
        print(f"  {p['a']:<6g} {p['b']:<6g} {p['x']:<6g} | " + " ".join(f"{q['us']:7.2f}" for q in r)
              + f" | {r[0]['steps']:6d} {r[2]['steps']:6d}  | " + " ".join(f"{q['error']:.1e}" for q in r))
    small = ("A + B below 100", lambda p: p["a"] + p["b"] < 100)
    large = ("A + B from 100", lambda p: p["a"] + p["b"] >= 100)
    for name, keep in (small, large, ("all", lambda p: True)):
        for route, base in (("loader", "literal"), ("library", "literal"), ("library", "loader")):
            q = ratio(found, route, base, keep)
            print(f"  {name:<16} {route:<7} / {base:<7}  median {statistics.median(q):.2f}, "
                  f"from {min(q):.2f} to {max(q):.2f}")
        for route in ROUTES:
            print(f"  {name:<16} {route:<7} worst error "
                  f"{max(p['routes'][route]['error'] for p in found if keep(p)):.1e}")
    spread = [q["spread"] for p in found for q in p["routes"].values()]
    print(f"  the two rounds differ by {statistics.median(spread):.1%} in the median, "
          f"{max(spread):.1%} at most")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--write", action="store_true")
    mode.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    if a.write:
        with open(GRID, "w", encoding="utf-8", newline="") as f:
            f.write(text())
        print(f"wrote {len(rows())} rows to {os.path.relpath(GRID, BENCH)}")
        return 0
    if a.check and not same_keys():
        print("FAIL: the grid does not match its generator; run --write and export it again")
        return 1
    show(report(read()))
    return 0


if __name__ == "__main__":
    sys.exit(main())
