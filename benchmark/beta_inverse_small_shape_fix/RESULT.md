# #518: the Beta inverse at small shapes — result, 2026-12-04

**The rule is rejected.** Judged against `PREREGISTRATION.md` (`bc031f6`),
written before any VBA of the rule. The registration rejects on any failure of
K1 to K5 and forbids retuning; the VBA was reverted (`8fb03be`) and `src/` is
the source of `release/1.0.1` again.

## The run

Excel run 47396998424, candidate `9801c5d` (R1 and R2), Excel 16.0 64-bit,
every grid and study export of the release wave plus `xbi_tiny` and `xbi_fix`.
The export was not applied: no committed observation comes from the candidate.
Its observations of the two holdouts are kept in
`rejected_candidate_47396998424/`, so that K1 to K3 can be judged again:

    python judge.py --artifact rejected_candidate_47396998424

That record holds no floor grid, so K4 reports itself not judged there; K4
below was judged on the full artifact.

## Rules

| Id | Outcome | Measured |
| --- | --- | --- |
| K1 | **failed** | 5 of 200 fresh-holdout points behind `BETA.INV` above 1E-12 |
| K2 | held | E max 21.6, median 0.65 (limit 50) |
| K3 | **failed** | 4 of 160 study-holdout points behind `BETA.INV` above 1E-12 (44 before) |
| K4 | held | 24 observations changed, all Beta or F inverse rows with shape sum at most 0.25, each within 1E-12 of its reference or nearer than before; no newly inferior floor point |
| K5 | regression passed; strict gate not run | the regression reported ALL TESTS PASSED; with K1 and K3 failed the export was not applied |

The points behind `BETA.INV`:

| Point | Library | `BETA.INV` | E of the library |
| --- | ---: | ---: | ---: |
| f011 | 6.7E-12 | 4.3E-12 | 1.8 |
| f070 | 1.4E-12 | 1.1E-12 | 11.2 |
| f074 | 1.4E-11 | 8.0E-12 | 1.8 |
| f084 | 4.8E-12 | 1.8E-12 | 4.4 |
| f100 | 2.5E-12 | 9.5E-13 | 0.2 |
| h025 | 1.2E-11 | 5.5E-12 | 10.1 |
| h039 | 9.2E-12 | 6.1E-12 | 1.0 |
| h107 | 4.9E-12 | 3.9E-12 | 5.9 |
| h131 | 1.1E-12 | 7.5E-13 | 1.5 |

All nine have E at most 11.2: the noise of the binary64 continued fraction,
which the registration left out of scope (*What this does not address*), not
the bias or the complement the rule removes. K1 and K3 asked for no point
behind `BETA.INV` at all, which that noise alone can break.

## Predictions

| # | Prediction | Outcome |
| --- | --- | --- |
| 1 | K1 to K5 hold | **wrong**: K1 and K3 failed |
| 2 | Fresh holdout: E median below 1, E max below 50 | held: 0.65 and 21.6 |
| 3 | Relative error at most 3E-11 | held: 1.6E-11 |
| 4 | Study holdout: no point behind `BETA.INV` (the model: none of the 44) | **wrong**: 4 |
| 5 | Outside a + b <= 0.25 no observation changes | held |
| 6 | Cost | not measured in Excel |

## What the candidate did (recorded, not adopted)

| | E median | E max | Relative error max |
| --- | ---: | ---: | ---: |
| Study holdout, library before (run 47311634223) | 3.39 | 5145 | 9.9E-11 |
| Study holdout, candidate | 0.84 | 13.8 | 1.2E-11 |
| Study holdout, `BETA.INV` | 1.30 | 27.3 | 2.7E-11 |
| Fresh holdout, library as committed (run 47410156784) | 5.64 | 19548 | 1.6E-10 |
| Fresh holdout, candidate | 0.64 | 21.6 | 1.6E-11 |
| Fresh holdout, `BETA.INV` | 1.59 | 29.0 | 6.9E-11 |

On the fresh holdout the library as committed is behind `BETA.INV` above
1E-12 at 73 of the 200 points, and 29 have E above 50; the candidate, at 5 and 0.
The model's figures for the source (S in `predictions.json`: E median 6.48,
E max 24343, 29 points above 50) match that measurement.

The point of #518 (floor grid `holdout:L553`) went from 6.4E-12 to 5.4E-13.
These figures describe the rejected candidate; they are not a property of the
library, whose source is unchanged.

## The judge, corrected after the run

`judge.py` as committed in `bc031f6` reported K4 as failed for two defects of
its own, not of the candidate: it read the function and the shapes from the
columns `function` and `argN`, which the floor grid does not have (it has
`kind` and `kstats_call`), and it counted a stale disposition of
`floor_check.py` (a point no longer inferior) as a newly inferior point. Both
were corrected after the run; the corrected K4 holds. K1 and K3, which reject
the rule, were judged by code unchanged since `bc031f6`.

Later, on review, K1 to K3 gained a completeness check: a holdout with a
missing row, or an observation that is `ERROR` or blank on either side, now
fails (`test_judge.py`). Both holdouts of run 47396998424 are complete, so the
outcome is the same.

## What is left for #518

The defect stays open. A further attempt needs its own registration and a
fresh holdout; one written after this result knows it, and must say so. The
study's C2 (a pair-fraction polish on ill-conditioned points) addresses the
remaining noise; its cost in Excel is not known.
