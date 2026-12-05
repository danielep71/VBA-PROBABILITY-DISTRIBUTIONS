# #518, second attempt: the pair polish — result, 2026-12-05

**The rule is rejected, on cost alone.** Judged against `PREREGISTRATION.md`
(`50cb6c8`), written before any VBA of the rule. The registration rejects on
any failure of K1 to K6 and forbids retuning; the VBA was reverted (`cb06755`)
and `src/` is the source of `release/1.0.1` again.

## The run

Excel run 47530723432, candidate `cf9e15c` (R1, R2 and R3; layout in
`2588b2f`), every grid and study export of the release wave plus `xbi_tiny`,
`xbi_fix`, `xbi_pol` and `xbc_cost`. The export was not applied: no committed
observation comes from the candidate. Its observations of the three holdouts
and its cost grid are kept in `rejected_candidate_47530723432/`, so that K1 to
K3 and K6 can be judged again:

    python judge.py --artifact rejected_candidate_47530723432

That record holds no floor grid, so K4 reports itself not judged there; K4
below was judged on the full artifact.

## Rules

| Id | Outcome | Measured |
| --- | --- | --- |
| K1 | held | 0 of 200 fresh-holdout points behind `BETA.INV` above 1E-12 (63 before, `before.json`) |
| K2 | held | every value the Double nearest the reference or a neighbour; E median 0.000, max 0.486 (before: 4.03 and 6255) |
| K3 | held | 0 of the 360 development points behind `BETA.INV` above 1E-12 |
| K4 | held | 25 observations changed, 0 problems |
| K5 | regression passed; strict gate not run | ALL TESTS PASSED, 13005/13005 study assertions; with K6 failed the export was not applied |
| K6 | **failed** | time per call after over before, net of the timing loop: median 24.5 (limit 10), max 45.7 (limit 50) |

The accuracy is the one predicted: `predictions.json` gave C4 an E max of
0.486 and no point above 1; the candidate measured exactly that, so the VBA
and `pair_model.py` agree on these points.

## The cost

Before, the call took 51 to 109 us net (median 73); after, 1024 to 4291 us
(median 1847). Each call evaluates the pair residual five times, and each
evaluation runs the continued fraction in pair arithmetic to 2^-100, besides
the pair exponential and logarithms. The registered limit was chosen before
the run (2026-12-05) and is not revisited here.

## What this leaves

The accuracy problem of #518 stands as measured in `before.json`. A further
attempt would need a new registration and a new holdout; this result does not
choose one. What it shows is that the accuracy is reachable, and that the
cost of a pair fraction to 2^-100 at five evaluations per call is what breaks
the limit.
