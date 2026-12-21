# #513: the pair routes taken only where they are needed — result, 2026-12-01

Registration `PREREGISTRATION.md` (`eeeeafa`). The verdicts and the times of
before were frozen from Excel exports (`6830951`, `bc0fad6`). The candidate
is `ff0a50c`. Excel run 46702659424 (Excel 16.0 build 20723, 64-bit)
compiled it and passed the regression, 3,088 of 3,088 assertions. The export
was judged on the run's artifact before it was applied, then applied as
`ccab997`.

**Verdict: ACCEPTED.** G1 to G5 hold, the floor check passes at 1E-12 and
the strict accuracy gate passes with no contract changed. Two records of
other studies were brought up to date after the wave; they are listed under
*Departures*.

    python gate_study.py --check

## The rules

| Id | Rule | Outcome |
| --- | --- | --- |
| G1 | Every `fs` point within 1E-13 and not inferior to Excel | held: worst 5.4E-14 (9.4E-16 before, on the pair route); none inferior; 58 of 62 changed |
| G2 | No `pr` observation changes | held: none of 110 |
| G2b | No `ht` point inferior; a changed `ht` observation within 1E-13 or no worse | held: 8 of 24 changed, worst 4.6E-14; none inferior |
| G3 | Every row an observation, no library error | held |
| G4 | In the floor grid and the eight earlier holdouts, every change within 1E-13, nothing newly inferior | held: 374 rows changed, worst 4.3E-14; no point newly inferior |
| G5 | Cost: rows sent to the route in one Double within 2× their time before the pair rules; rows sent to the pair route within 1.5× their time before this rule | held: 0.93 to 1.09×, and 0.98 to 1.07× |

## The predictions

| | Prediction | Outcome |
| --- | --- | --- |
| 1 | G1 to G5 hold | held |
| 2 | Worst `fs` error below 7E-14 | held: 5.4E-14 |
| 3 | Every `ht` point within 1E-13 | held: 4.6E-14 |
| 4 | Cost within 1.3× (route in one Double) and 1.2× (pair route) | held: 1.09× and 1.07× at worst |
| 5 | Outside the nine functions and the Hypergeometric tails nothing changes; among them only rows sent to the route in one Double | held: every changed row is one of the nine or a Hypergeometric tail; the model sends each of the 337 changed rows it can evaluate to the route in one Double (26 `Beta_Density` rows and the 11 tail rows are outside it) |
| 6 | The regression keeps every assertion | held: 3,088 of 3,088 |

## What it costs and what it gives back

On the cost grid the rows the rule returns to the route in one Double take
0.93 to 1.09 times their time before the pair rules, that is 3 to 13 per
cent of the time of the pair route they took until now. The rows that keep
the pair route take 0.98 to 1.07 times their time before this rule: the
route in one Double evaluated first adds no measurable cost there. Rows of
other functions: 0.94 to 1.02.

The price is accuracy below the floor: on the `fs` points the worst error
goes from 9.4E-16 to 5.4E-14. Excel is closer than the library at 27 of the
62 points, the library's error there at most 5.4E-14; no point is inferior
at the floor of 1E-12. Of the 172 `fs` and `pr` points with an Excel value,
Excel is above 1E-13 at 32 (8.1E-13 at worst) and the library is closer at
141.

## What changed, grid by grid

| Grid | Rows changed |
| --- | ---: |
| holdout of #513 | 66 (`fs` 58, `ht` 8, `pr` 0) |
| floor grid of #493 | 172 |
| holdouts of #175 (two) | 27, 35 |
| holdout of #498 | 54 |
| holdout of #501 | 43 |
| holdout of #496 | 18 |
| holdout of #504 | 25 |
| holdouts of #365 and #495 | 0 |
| main grid | 145 |
| consolidated holdout | 44 |
| older holdout | 3 |

Every changed row is a `Poisson_PMF`, `Binomial_PMF`,
`NegativeBinomial_PMF`, `Geometric_PMF`, `Hypergeometric_PMF`,
`Gamma_Density`, `ChiSquare_Density`, `Beta_Density`, `F_Density` or
`StudentT_Density` row, or a Hypergeometric cumulative or survival row,
which sums the mass. Every change is within 1E-13 of the reference.

## Departures

1. `../beta_balanced_survival/beta_route_model.py` binds the text of the
   procedures it models (#163), `K_STATS_Beta_Density` among them, and failed
   on the candidate. It was ported after the wave: the log-density first, the
   pair route where the rule asks. Measured again on the export, it returns
   Excel's Double at 240 of 246 observations and is within one unit at the
   others; `Beta_Density` 57 of 57.
2. The live cost grid is exported again by every wave that names `prc_cost`,
   so the measure of the source with the pair routes at every argument
   (evidence `82f2756`) is kept in
   `../pair_route_cost/pair_route_cost_pairs.csv`, and `analyze.py` reads it.
   No figure of `../pair_route_cost/RESULT.md` changed.

The thresholds are those of the registration; they are stricter than those
first proposed to the maintainer, as the registration records.

## Not done here

- The routes of #365 and #495 are not gated.
- The pair arithmetic is not made faster.
- The LogPMF and log-density functions are as they were.
- No contract was tightened.
