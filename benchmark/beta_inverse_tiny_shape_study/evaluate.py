"""#518: evaluate S, C1 and C2 (PLAN.md) on the development and holdout points.

C3 is exploratory, added after the holdout was first evaluated and not part of
the plan: C1 with the residual's matched tail computed directly, never as the
complement of the other tail. NEAREST is the Double nearest the reference,
the best any variant can return.

    python evaluate.py            write results.json and print the summary
    python evaluate.py --check    recompute and fail if results.json differs

The development points carry the Excel observations of the floor grid (Excel
run 46955687925): the library's value and BETA.INV's. The holdout has none: its
Excel side is still to be measured.
"""
import argparse
import csv
import json
import math
import os
import statistics
import struct
import sys

import mpmath as mp

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import reference as R  # noqa: E402
import source_model as M  # noqa: E402

RESULTS = os.path.join(HERE, "results.json")
FLOOR = os.path.join(HERE, "..", "excel_function_map", "excel_floor_grid.csv")
C2_GATE = 1e-14          # sensitivity per unit of p above which C2 polishes
C2_STEPS = 3
C2_DPS = 40              # stands in for the pair fraction


def read(name):
    with open(os.path.join(HERE, name), encoding="utf-8") as f:
        return list(csv.DictReader(f))


def excel_observations():
    """{floor kind: (library, BETA.INV)} for the development points."""
    def d(h):
        return struct.unpack(">d", bytes.fromhex(h))[0] if len(h) == 16 else None
    out = {}
    with open(FLOOR, encoding="utf-8-sig") as f:
        for r in csv.DictReader(f):
            if r["kind"].endswith("Beta_InverseCumulative") and r["point_id"].endswith("a"):
                out[":".join(r["kind"].split(":")[:2])] = (d(r["observed_kstats"]),
                                                          d(r["observed_excel"]))
    return out


def exact_cf(a, b, x):
    """The continued fraction of the incomplete beta, at C2_DPS digits."""
    with mp.workdps(C2_DPS):
        A, B, X = mp.mpf(a), mp.mpf(b), mp.mpf(x)
        full = mp.betainc(A, B, 0, X, regularized=True)
        factor = X ** A * (1 - X) ** B / (A * mp.beta(A, B))
        return float(full / factor)


def c2(p, a, b):
    """C1, then up to C2_STEPS Newton steps on an exact fraction where ill-conditioned."""
    x = M.inverse(p, a, b, small_factor=True)
    lb = M.log_beta(a, b)
    dens = math.exp((a - 1.0) * math.log(x) + (b - 1.0) * math.log(1.0 - x) - lb)
    if dens <= 0 or math.ulp(p) / (x * dens) <= C2_GATE:
        return x, False
    for _ in range(C2_STEPS):
        y = 1.0 - x
        lower = x < (a + 1.0) / (a + b + 2.0)
        part = math.exp(a * math.log(x) + b * math.log(y) + M.log_gamma1p(a + b)
                        - M.log_gamma1p(a) - M.log_gamma1p(b))
        if lower:
            value = part * (b / (a + b)) * exact_cf(a, b, x)
        else:
            value = 1.0 - part * (a / (a + b)) * exact_cf(b, a, y)
        dens = math.exp((a - 1.0) * math.log(x) + (b - 1.0) * math.log(y) - lb)
        new = x - (value - p) / dens
        if not 0.0 < new < 1.0 or new == x:
            break
        x = new
    return x, True


def measure(x, q, p, a, b):
    if x is None:
        return None
    with mp.workdps(R.DPS):
        rel = float(abs(mp.mpf(x) / q - 1))
        e = float(abs(mp.mpf(x) - q) * R.density(q, a, b) / mp.mpf(math.ulp(p)))
    return {"x": repr(x), "rel": rel, "E": e}


def run_variant(name, p, a, b):
    try:
        if name == "S":
            return M.inverse(p, a, b), None
        if name == "C1":
            return M.inverse(p, a, b, small_factor=True), None
        if name == "C3":
            return M.inverse(p, a, b, small_factor=True, direct_matched_tail=True), None
        return c2(p, a, b)[0], None
    except M.NotModelled as exc:
        return None, f"not modelled: {exc}"
    except M.Failed as exc:
        return None, f"#NUM!: {exc}"


def evaluate():
    excel = excel_observations()
    out = {"development": [], "holdout": [], "c2_gate": C2_GATE, "c2_steps": C2_STEPS}
    for group in ("development", "holdout"):
        for r in read(f"{group}.csv"):
            p, a, b = float(r["p"]), float(r["a"]), float(r["b"])
            with mp.workdps(R.DPS):
                q = mp.mpf(r["q"])
            point = {"point": r["point"], "p": r["p"], "a": r["a"], "b": r["b"],
                     "sensitivity_per_ulp": float(r["sensitivity_per_ulp"])}
            for name in ("S", "C1", "C2", "C3"):
                x, note = run_variant(name, p, a, b)
                point[name] = measure(x, q, p, a, b) if x is not None else {"note": note}
            with mp.workdps(R.DPS):
                point["NEAREST"] = measure(float(q), q, p, a, b)
            if group == "development":
                lib, xl = excel[r["point"]]
                point["library_excel"] = measure(lib, q, p, a, b)
                point["BETA.INV"] = measure(xl, q, p, a, b) if xl is not None else {"note": "ERROR"}
            out[group].append(point)
    return out


def summary(res):
    lines = []
    for group in ("development", "holdout"):
        pts = res[group]
        names = ["S", "C1", "C2", "C3", "NEAREST"] + (["library_excel", "BETA.INV"]
                                                      if group == "development" else [])
        lines.append(f"{group}: {len(pts)} points")
        for n in names:
            ok = [p[n] for p in pts if "E" in p.get(n, {})]
            if not ok:
                continue
            es = [m["E"] for m in ok]
            rels = [m["rel"] for m in ok]
            lines.append(f"  {n:13s} answered {len(ok):3d}  E median {statistics.median(es):7.2f}"
                         f"  E max {max(es):8.2f}  E>2 {sum(e > 2 for e in es):3d}"
                         f"  rel max {max(rels):.2e}")
        small = [p for p in pts if float(p["a"]) + float(p["b"]) <= 0.01]
        for n in ("S", "C1", "C2", "C3"):
            es = [p[n]["E"] for p in small if "E" in p[n]]
            if es:
                lines.append(f"  a + b <= 0.01 ({len(es)} points)  {n:3s} E median {statistics.median(es):6.2f}"
                             f"  max {max(es):7.2f}")
    return "\n".join(lines)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args(argv)
    res = evaluate()
    text = json.dumps(res, indent=1) + "\n"
    if a.check:
        with open(RESULTS, encoding="utf-8") as f:
            if f.read() != text:
                print("FAIL: results.json differs from evaluate.py")
                return 1
    else:
        with open(RESULTS, "w", encoding="utf-8", newline="") as f:
            f.write(text)
    print(summary(res))
    return 0


if __name__ == "__main__":
    sys.exit(main())
