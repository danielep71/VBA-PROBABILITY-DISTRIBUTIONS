"""#518, third attempt: judge the candidate's export against rules K1 to K4 and K6.

Run on the artifact of the Excel wave of the candidate, before it is applied,
against the committed grids (the source of before):

    python judge.py --artifact DIR

K1: the fresh holdout (beta_inverse_one_step_polish_grid.csv), all 200 points
    answered on both sides, none where the library is behind BETA.INV above 1E-12.
K2: at every point of the fresh holdout the library's value is the Double
    nearest the reference or one of its two neighbours.
K3: the 560 development points (the study holdout and the holdouts of the
    first and second attempts), all answered, none behind BETA.INV above 1E-12.
K4: every other grid of the artifact, as in the first attempt
    (../beta_inverse_small_shape_fix/judge.py).
K6: the cost grid: the median over its 20 points of the time per call after
    over before, each net of the timing loop alone, at most 10; the largest
    at most 50. Before is the committed beta_inverse_cost_grid.csv (the
    second attempt's cost grid, its source of before measured in Excel run
    47527312038).
K5 (regression, strict gate) is read from the run and from refresh_evidence.py.
"""
import argparse
import importlib.util
import os
import statistics
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BENCH = os.path.dirname(HERE)
STUDY = os.path.join(BENCH, "beta_inverse_tiny_shape_study")
FIX = os.path.join(BENCH, "beta_inverse_small_shape_fix")
POLISH = os.path.join(BENCH, "beta_inverse_pair_polish")


def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


FIRST = _load("first_judge", os.path.join(FIX, "judge.py"))

SECOND = _load("second_judge", os.path.join(POLISH, "judge.py"))

FRESH = "excel_function_map/beta_inverse_one_step_polish_grid.csv"
COST = "pair_route_cost/beta_inverse_cost_grid.csv"
DEVELOPMENT = (
    (os.path.join(STUDY, "holdout.csv"), FIRST.STUDY_GRID, "b", 160),
    (os.path.join(FIX, "holdout.csv"), FIRST.FRESH, "x", 200),
    (os.path.join(POLISH, "holdout.csv"), SECOND.FRESH, "y", 200),
)
FLOOR = 1e-12
MEDIAN_LIMIT = 10.0
MAX_LIMIT = 50.0


judge_holdout = SECOND.judge_holdout
cost_ratios = SECOND.cost_ratios


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("--artifact", required=True)
    a = ap.parse_args(argv)
    grids = os.path.join(a.artifact, "grids", "benchmark")
    verdict = True

    fresh = judge_holdout(os.path.join(HERE, "holdout.csv"), os.path.join(grids, FRESH), "z")
    missing = FIRST.unanswered(fresh, 200)
    behind = [r for r in fresh if r["inferior"]]
    far = [r for r in fresh if r["steps"] is None or r["steps"] > 1]
    for p in missing:
        print(f"K1, K2 fresh holdout incomplete: {p}")
    print(f"K1 fresh holdout behind BETA.INV above {FLOOR:g}: {len(behind)} -> "
          + ("held" if not behind and not missing else "FAILED"))
    lib = [r["library"] for r in fresh if r["library"] is not None]
    spread = (f"E median {statistics.median(m['E'] for m in lib):.3f}, max "
              f"{max(m['E'] for m in lib):.3f}") if lib else "no number"
    print(f"K2 fresh holdout more than one Double from the nearest: {len(far)} ({spread}) -> "
          + ("held" if not far and not missing else "FAILED"))
    verdict &= not behind and not far and not missing

    dev_problems, dev_behind = [], 0
    for holdout, rel, prefix, count in DEVELOPMENT:
        res = judge_holdout(holdout, os.path.join(grids, rel), prefix)
        dev_problems += FIRST.unanswered(res, count)
        dev_behind += sum(r["inferior"] for r in res)
    for p in dev_problems:
        print(f"K3 development holdouts incomplete: {p}")
    print(f"K3 development holdouts behind BETA.INV above {FLOOR:g}: {dev_behind} -> "
          + ("held" if not dev_behind and not dev_problems else "FAILED"))
    verdict &= not dev_behind and not dev_problems

    changed, problems = FIRST.k4(a.artifact, skip=(FRESH, SECOND.FRESH, FIRST.FRESH, FIRST.STUDY_GRID))
    print(f"K4 other grids: {changed} observation(s) changed, {len(problems)} problem(s) -> "
          + ("held" if not problems else "FAILED"))
    for p in problems[:20]:
        print("   ", p)
    verdict &= not problems

    try:
        ratios = cost_ratios(os.path.join(BENCH, COST), os.path.join(grids, COST))
        med, worst = statistics.median(ratios.values()), max(ratios.values())
        ok = med <= MEDIAN_LIMIT and worst <= MAX_LIMIT
        print(f"K6 cost after / before: median {med:.2f} (limit {MEDIAN_LIMIT:g}), max {worst:.2f} "
              f"(limit {MAX_LIMIT:g}) -> " + ("held" if ok else "FAILED"))
    except (OSError, ValueError, KeyError, StopIteration) as exc:
        ok = False
        print(f"K6 cost: cannot be judged ({exc}) -> FAILED")
    verdict &= ok

    print("ACCEPTED: K1 to K4 and K6 hold (K5: read the regression and the strict gate)"
          if verdict else "REJECTED")
    return 0 if verdict else 1


if __name__ == "__main__":
    sys.exit(main())
