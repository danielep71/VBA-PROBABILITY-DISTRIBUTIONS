"""
#626 (PREREGISTRATION.md): the choice of the thresholds and the judge.

The first wave, on the source of before, fills the four grids of bf_grids.
--select reads from it, by the registered procedure and nothing else, the form
of the fraction, the size of the logarithm from which the factor is a pair and
the shape sum below which the route of before stays. --freeze-before keeps
what the library did. The second wave, on the candidate, is judged by --check:

  B1  beta        every Beta point of the variant grid and of the holdout is
                  within GUARANTEE of its reference;
  B2  callers     in each of the other forward classes of the holdout the
                  worst error is at most WORSE times the worst before;
  B3  excel       no holdout point is newly inferior to Excel with an error
                  above LOSS, and every row holds a number;
  B4  order       in the runs of adjacent Doubles no step goes backwards by
                  more than STEP, and P + Q is within COMPLEMENT of one;
  B5  elsewhere   in the floor grid and the earlier holdouts every observation
                  that changes is within GUARANTEE or no less accurate than
                  before, and no point is newly inferior to Excel above LOSS;
  B6  cost        every ordinary and inverse row takes at most SLOWER times
                  its time before plus GRACE, and every far row at most FAR.

    python bf_study.py --model           every candidate on the variant grid, in the model
    python bf_study.py --select          the registered choice, from the exported grids
    python bf_study.py --freeze-before   keep the library's values and times of before
    python bf_study.py --check           judge the exported grids; exit 0 when B1-B6 hold
"""
import argparse
import csv
import json
import os
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import bf_grids as G  # noqa: E402
import bf_model as M  # noqa: E402

S1, S10 = G.S1, G.S10
BEFORE = os.path.join(HERE, "bf_before.json")
DECISION = os.path.join(HERE, "decision.json")
GUARANTEE = 1e-13        # B1, B5: the published guarantee of the balanced Beta contracts
CHOICE = 5e-14           # --select: half the guarantee
WORSE = 1.1              # B2
LOSS = 3e-14             # B3, B5
STEP = 2e-14             # B4, relative
COMPLEMENT = 2e-15       # B4, absolute
SLOWER, GRACE = 1.25, 1.0          # B6, factor and microseconds
FAR = 250.0              # B6, microseconds
LOG_EDGES = (150.0, 100.0, 80.0, 60.0, 40.0)
SIZE_EDGES = (1000.0, 300.0, 100.0)
SAME_COST = 1.1          # --select: a new route this close in time replaces the old one
ELSEWHERE = S10.ELSEWHERE + (("holdout of #513", S10.GRID),)
FORWARD = ("fd", "st", "bn", "nb")


def read(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def _error(text, ref):
    if text in ("", "NONE", "CVERR", "ERROR"):
        return None
    with mp.workdps(40):
        return float(abs(mp.mpf(G.from_bits(text)) / mp.mpf(ref) - 1))


def measured(rows):
    """One dict a row of the variant grid: its keys and the error of every column."""
    out = []
    for r in rows:
        a, b, x = (G.from_bits(r[k]) for k in ("a", "b", "x"))
        out.append({"id": r["point_id"], "class": r["class"], "tail": r["tail"], "a": a, "b": b, "x": x,
                    "log": abs(G.log_factor(x, a, b)),
                    "error": {k: _error(r[k], r["reference"]) for k in ("library",) + G.KERNELS},
                    "value": None if r["library"] in ("", "NONE", "CVERR") else G.from_bits(r["library"])})
    return out


def from_model(rows):
    """The variant grid as the model fills it."""
    out = []
    for r in rows:
        a, b, x = (G.from_bits(r[k]) for k in ("a", "b", "x"))
        row = dict(r)
        for k in G.KERNELS:
            v = M.tail(k, r["tail"], x, a, b)
            row[k] = "NONE" if v is None else G.bits(v)
        row["library"] = row["old"]
        out.append(row)
    return out


def worst(points, kernel):
    return max((p["error"][kernel] for p in points if p["error"][kernel] is not None), default=0.0)


def report(points):
    print("  log of the factor   points  " + "  ".join(f"{k:>8s}" for k in G.KERNELS))
    for lo, hi in zip(G.LOGS, G.LOGS[1:] + (800.0,)):
        cell = [p for p in points if lo <= p["log"] < hi]
        if cell:
            print(f"  {lo:6.0f} to {hi:<6.0f}    {len(cell):6d}  "
                  + "  ".join(f"{worst(cell, k):8.1e}" for k in G.KERNELS))
    for cls in ("iss", "reg", "adj"):
        cell = [p for p in points if p["class"] == cls]
        print(f"  class {cls}           {len(cell):6d}  "
              + "  ".join(f"{worst(cell, k):8.1e}" for k in G.KERNELS))


def times(path, name):
    """{(name, arguments): net microseconds} of a cost grid, and the rows by id."""
    rows = read(path)
    empty = float(next(r for r in rows if r[name].lower() == "empty")["us_per_call"])
    return {r["point_id"]: float(r["us_per_call"]) - empty for r in rows if r[name].lower() != "empty"}, rows


def select(points, cost_rows, cost):
    """(form of the fraction, log threshold, size threshold, the figures they rest on)."""
    by_call = {}
    for r in cost_rows:
        if r["point_id"] in cost:
            by_call.setdefault((r["class"], r["tail"], r["a"], r["b"], r["x"]), {})[r["kernel"]] = cost[r["point_id"]]
    ordinary = [v for k, v in by_call.items() if k[0] == "ordinary"]

    def ratio(one, other):
        values = sorted(v[one] / v[other] for v in ordinary)
        return values[len(values) // 2]

    form = "both"
    if ratio("lentz", "both") < 0.95 and worst(points, "lentz") <= CHOICE and all(
            p["error"]["lentz"] <= 2 * max(p["error"]["both"], 1e-15) for p in points):
        form = "lentz"
    log_edge = next((e for e in LOG_EDGES if worst([p for p in points if p["log"] < e], form) <= CHOICE), 0.0)
    near = [p for p in points if p["log"] < log_edge]
    size_edge = next((e for e in SIZE_EDGES
                      if worst([p for p in near if p["a"] + p["b"] < e], "old") <= CHOICE), 0.0)
    if max(v[form] / v["old"] for v in ordinary) <= SAME_COST:
        size_edge = 0.0
    return form, log_edge, size_edge, {
        "ratio_to_before": ratio(form, "old"), "ratio_lentz": ratio("lentz", "both"),
        "ratio_pair": ratio("pair", "old"), "largest_ratio": max(v[form] / v["old"] for v in ordinary)}


def order(points):
    """(largest backward step, largest distance of P + Q from one) over the adjacent runs."""
    runs, tails = {}, {}
    for p in points:
        if p["class"] in ("adj", "reg") and p["value"] is not None:
            runs.setdefault((p["class"], p["tail"], p["a"], p["b"]), []).append((p["x"], p["value"]))
            tails.setdefault((p["a"], p["b"], p["x"]), {})[p["tail"]] = p["value"]
    back = 0.0
    for (_, which, _, _), values in runs.items():
        values.sort()
        for (_, one), (_, two) in zip(values, values[1:]):
            step = one - two if which == "C" else two - one
            back = max(back, step / max(one, two))
    off = max((abs((t["C"] - 1.0) + t["S"]) for t in tails.values() if len(t) == 2), default=0.0)
    return back, off


def inversions(points):
    """(id, id, value, value) of each pair of neighbours of a run whose values are in the wrong order."""
    runs = {}
    for p in points:
        if p["class"] in ("adj", "reg") and p["value"] is not None:
            runs.setdefault((p["class"], p["tail"], p["a"], p["b"]), []).append((p["x"], p["value"], p["id"]))
    out = []
    for (_, which, _, _), values in sorted(runs.items()):
        values.sort()
        out += [(i, j, one, two) for (_, one, i), (_, two, j) in zip(values, values[1:])
                if (one > two if which == "C" else two > one)]
    return out


def judge(points, holdout, elsewhere, cost, classes, before):
    """The findings against B1 to B6, each beginning with its rule."""
    out = []
    for p in points:
        e = p["error"]["library"]
        if e is None or e > GUARANTEE:
            out.append(f"B1 {p['id']} ({p['class']}, {p['tail']}, {p['x']!r}, {p['a']!r}, {p['b']!r}): {e}")
    top = {}
    for k, p in sorted(holdout.items()):
        cls, e, prior = k.split(":")[0], p.get("library_rel"), before["holdout"][k]
        if p["verdict"] == "library error" or p.get("library_missing") or e is None:
            out.append(f"B3 {p['kstats_call']}: no number from the library")
            continue
        if cls == "bt" and e > GUARANTEE:
            out.append(f"B1 {p['kstats_call']}: {e:.3g}")
        if p["verdict"] == "inferior" and prior["verdict"] != "inferior" and e > LOSS:
            out.append(f"B3 {p['kstats_call']}: newly inferior to Excel ({e:.3g})")
        now, then = top.get(cls, (0.0, 0.0))
        top[cls] = (max(now, e), max(then, prior["library_rel"] or 0.0))
    for cls in FORWARD:
        now, then = top.get(cls, (0.0, 0.0))
        if now > WORSE * max(then, LOSS):
            out.append(f"B2 class {cls}: worst {now:.3g}, before {then:.3g}")
    back, off = order(points)
    if back > STEP:
        out.append(f"B4 a step goes backwards by {back:.3g}")
    if off > COMPLEMENT:
        out.append(f"B4 P + Q is off one by {off:.3g}")
    for name, after in elsewhere.items():
        prior = before["elsewhere"][name]
        for k, p in after.items():
            if k not in prior:                  # a main-grid row added after the first wave
                continue
            e, was = p.get("library_rel"), prior[k]["library_rel"]
            if e == was:
                continue
            if e is None or e > max(GUARANTEE, was or 0.0):
                out.append(f"B5 {p['kstats_call']}: changed from {was} to {e} in the {name}")
            elif p["verdict"] == "inferior" and prior[k]["verdict"] != "inferior" and e > LOSS:
                out.append(f"B5 {p['kstats_call']}: newly inferior to Excel in the {name} ({e:.3g})")
    for k, now in sorted(cost.items()):
        was, cls = before["cost_us"][k], classes[k]
        if cls in ("ordinary", "inverse") and now > SLOWER * was + GRACE:
            out.append(f"B6 {k}: {now:.1f} us, before {was:.1f}")
        if cls == "far" and now > max(FAR, SLOWER * was + GRACE):
            out.append(f"B6 {k}: {now:.1f} us on a far argument")
    return out, top, (back, off)


def decide(failures, decision):
    """(findings no exception names, exceptions no finding answers to). An exception is the whole
    text of its finding, figures included: a worse or a better figure is a new finding."""
    named = {e["finding"] for e in decision["exceptions"]}
    return [f for f in failures if f not in named], sorted(named - set(failures))


def _exported():
    points = measured(read(G.VARIANT))
    if any(p["value"] is None for p in points):
        raise SystemExit("FAIL: the variant grid holds rows without a value: export it first")
    cost, rows = times(G.PUBLIC, "function")
    return points, cost, {r["point_id"]: r["class"] for r in rows}


def first_wave(before):
    """What --select reads: the keys of the grids and the errors and times kept from the
    first wave. The second wave changes the library, and with it the column "old"."""
    points = [p for p in measured(read(G.VARIANT)) if p["id"] in before["candidates"]]
    for p in points:
        p["error"] = before["candidates"][p["id"]]
    return points, read(G.KERNEL), before["kernel_us"]


def freeze_before():
    points, cost, _ = _exported()
    kernel, _ = times(G.KERNEL, "kernel")
    back, off = order(points)
    data = {"issue": "#626", "holdout": S1._slim(S1.verdicts(G.HOLDOUT)),
            "elsewhere": {name: S1._slim(S1.verdicts(path)) for name, path in ELSEWHERE},
            "variant_library": {p["id"]: p["error"]["library"] for p in points},
            "candidates": {p["id"]: p["error"] for p in points}, "kernel_us": kernel,
            "backward_step": back, "complement": off, "cost_us": cost}
    with open(BEFORE, "w", encoding="utf-8", newline="\n") as f:
        json.dump(data, f, indent=1)
        f.write("\n")
    print(f"kept {len(data['holdout'])} holdout verdicts, {len(data['variant_library'])} Beta errors, "
          f"{len(ELSEWHERE)} other grids and {len(cost)} times")
    return 0


def check():
    with open(BEFORE, encoding="utf-8") as f:
        before = json.load(f)
    points, cost, classes = _exported()
    elsewhere = {n: S1.verdicts(p) for n, p in ELSEWHERE}
    failures, top, (back, off) = judge(points, S1.verdicts(G.HOLDOUT), elsewhere, cost, classes, before)
    with open(DECISION, encoding="utf-8") as f:
        decision = json.load(f)
    common = [p for p in points if p["id"] in before["candidates"]]
    added = [p for p in points if p["id"] not in before["candidates"]]

    def over(errors):
        return sum(e > GUARANTEE for e in errors)

    was = [before["variant_library"][p["id"]] for p in common]
    print(f"  Beta, {len(common)} points of both waves: worst {worst(common, 'library'):.3g} (before {max(was):.3g}); "
          f"above 1E-13 {over(p['error']['library'] for p in common)} (before {over(was)})")
    print(f"  Beta, {len(added)} points of the second wave only: worst {worst(added, 'library'):.3g}; "
          f"above 1E-13 {over(p['error']['library'] for p in added)}")
    prior, now = {(q["from"], q["to"]): q["values"] for q in decision["inversions_before"]}, inversions(points)
    print(f"  neighbours in the wrong order: {len(now)} (before {len(prior)}); "
          f"{sum(prior.get((i, j)) == [one, two] for i, j, one, two in now)} of them with the values of before")
    for cls, (now, then) in sorted(top.items()):
        print(f"  holdout {cls}: worst {now:.3g} (before {then:.3g})")
    print(f"  backward step {back:.3g} (before {before['backward_step']:.3g}); "
          f"P + Q off one by {off:.3g} (before {before['complement']:.3g})")
    for name, after in elsewhere.items():
        prior = before["elsewhere"][name]
        new = [p for k, p in after.items() if k not in prior]
        moved = [(prior[k]["library_rel"] or 0.0, p.get("library_rel") or 0.0) for k, p in after.items()
                 if k in prior and prior[k]["library_rel"] != p.get("library_rel")]
        print(f"  {name}: {len(moved)} of {len(after) - len(new)} points changed, worst of them "
              f"{max((n for _, n in moved), default=0.0):.3g} (before {max((w for w, _ in moved), default=0.0):.3g})"
              + (f"; {len(new)} new points, not judged by B5: worst "
                 f"{max(p.get('library_rel') or 0.0 for p in new):.3g}, inferior to Excel "
                 f"{sum(p['verdict'] == 'inferior' for p in new)}" if new else ""))
    for k, now in cost.items():
        print(f"  cost {k} {classes[k]:9s} {before['cost_us'][k]:9.2f} -> {now:9.2f} us")
    for text in failures:
        print(f"FAIL: {text}")
    if not failures:
        print("ACCEPTED: B1 to B6 hold")
    else:
        print(f"REJECTED by the registered rules: {len(failures)} finding(s)")
    open_, gone = decide(failures, decision)
    for text in open_:
        print(f"OPEN: no documented exception names it: {text}")
    for text in gone:
        print(f"OPEN: the exception no longer describes a finding: {text}")
    if open_ or gone:
        return 1
    if failures:
        print(f"{decision['decision']}: {len(failures)}, see decision.json")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    for name in ("--model", "--select", "--freeze-before", "--check"):
        ap.add_argument(name, action="store_true")
    a = ap.parse_args(argv)
    if a.model:
        points = measured(from_model(read(G.VARIANT)))
        report(points)
        print("  backward step %.3g, P + Q off one by %.3g (route of before)" % order(points))
        return 0
    if a.select:
        with open(BEFORE, encoding="utf-8") as f:
            points, rows, cost = first_wave(json.load(f))
        report(points)
        form, log_edge, size_edge, figures = select(points, rows, cost)
        print(f"  form {form}; pair factor from abs(log) = {log_edge:g}; "
              f"route of before below A + B = {size_edge:g}; {figures}")
        return 0
    if a.freeze_before:
        return freeze_before()
    if a.check:
        return check()
    ap.print_help()
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
