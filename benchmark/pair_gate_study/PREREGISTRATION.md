# #513: the pair routes taken only where they are needed — registration, 2026-12-01

Written before any VBA of the rule. No file under `src/` changes in the
commit that holds this text.

## The defect

The mass functions and densities of #498, #501, #496 and #504 take the pair
route at every argument. Measured in Excel (`../pair_route_cost/RESULT.md`),
it costs 7 to 32 times the route in one Double, the smallest arguments
included: `Binomial_PMF(4; 10; 0.3)` goes from 7 µs to 150 µs, where the
route in one Double was already accurate.

Since 2026-12-01 the release rule calls a point inferior only where Excel is
closer and the library's error is above 1E-12 (`CONTRIBUTING.md`, changed
under this issue). Issue #513 asks the route in one Double to stay within
1E-13 where it answers: a margin of ten.

## The map

In the binary64 model the error of the route in one Double grows with the
size of the logarithm of the result and, for some functions, with the size
of the shapes. On random arguments (about 6,000 per function family):

- the Poisson mass grows by about 1.5E-15 per unit of `abs(log f)` and
  reaches 1.2E-13 near 80, at any mean;
- the Binomial, Negative Binomial and Hypergeometric masses and the Beta
  density pass 1E-13 from shapes of about 1E4, even at the mode;
- the F density passes 1E-13 from `(d1 + d2) / 2` of about 1E3;
- the Gamma density with a scale other than one passes 1E-13 from a shape
  of about 1E3 (7.5E-13 at 1E5); with scale one it does not;
- the Student t density and the Geometric mass stay within 3E-14 below an
  `abs(log f)` of 80.

## The rule

**R1.** The route in one Double is evaluated first; it gives the logarithm
`L` of the result. The pair route answers when `abs(L) >= 60`, or when the
shape is at or above the function's gate:

| Function | Shape | Gate |
| --- | --- | ---: |
| `Binomial_PMF` | n | 1E4 |
| `NegativeBinomial_PMF` | r + x | 1E4 |
| `Hypergeometric_PMF` | the population N | 1E4 |
| `Beta_Density` | A + B | 1E4 |
| `F_Density` | (d1 + d2) / 2 | 1E3 |
| `Gamma_Density` | the shape | 1E3 |
| `ChiSquare_Density` | df / 2 (it takes the Gamma route) | 1E3 |
| `Poisson_PMF`, `Geometric_PMF`, `StudentT_Density` | none | |

Elsewhere the route in one Double answers, as before the pair rules.

**R2.** Where the pair route returns FALSE, the route in one Double answers,
as today.

The thresholds are decisions taken on the map. They are stricter than those
first proposed to the maintainer (`abs(L) >= 80`; no shape gate for the Gamma
density), because the model put the Poisson mass at 1.2E-13 near 80 and the
Gamma density with a scale at 7.5E-13: the margin of ten asks for 60 and for
a gate on the Gamma shape.

## What calls the changed procedures

Found by scanning every procedure of every module for the names:

| Procedure | Called by |
| --- | --- |
| `PROB_DS_TryPoissonPMF`, `PROB_DS_TryBinomialPMF`, `PROB_DS_TryNegativeBinomialPMF`, `PROB_DS_TryGeometricPMF` | their public mass function only |
| `PROB_DS_TryHypergeometricPMF` | `K_STATS_Hypergeometric_PMF`, `PROB_DS_TryHypergeometricLowerTail`, `PROB_DS_TryHypergeometricUpperTail` |
| `K_STATS_Gamma_Density`, `K_STATS_ChiSquare_Density`, `K_STATS_Beta_Density`, `K_STATS_F_Density`, `K_STATS_StudentT_Density` | nothing in `src/` |

So the rule changes the nine functions above, and the Hypergeometric
cumulative and survival, which take the mass at their anchor from
`PROB_DS_TryHypergeometricPMF` and sum by recurrence. The pair procedures
keep their code; the route in one Double keeps its code.

## Development evidence

`gate_model.py` evaluates the rule in plain binary64 on the models of the
four earlier studies. It is not bit-faithful to Excel: the earlier studies
found it about twice as pessimistic as Excel for the route in one Double. Its
figures bound the rule without predicting observations.

On 3,944 random arguments the rule sends to the route in one Double, the
model puts the worst at 7.6E-14 (`Binomial_PMF(2854; 7476; 0.338)`); on the
holdout points, at 5.5E-14.

On the cost grid of `../pair_route_cost` the rule sends 19 rows to the route
in one Double and 7 to the pair route; the 24 other rows are of functions
it does not touch.

## The rows

`gate_study.py --build` writes 196 points, 196 rows, in the format of the
Excel floor grid. Each point is placed above the mode where
`abs(log f)` reaches 2, 30, 50, 70 or 150, at shapes on both sides of each
shape gate; its class is the route the model gives it.

| Points | Class | What they hold |
| ---: | --- | --- |
| 62 | `fs` | the nine functions where the rule takes the route in one Double |
| 110 | `pr` | the nine functions where it takes the pair route |
| 24 | `ht` | `Hypergeometric_Cumulative` below the mode and `_Survival` above it, at four populations from 3000 to 30000 |

Every discrete argument and every degree of freedom is an integer. No point
is in an earlier holdout. References are 50-digit values from the
definitions; the Hypergeometric tails are summed term by term.

Before the candidate is written, the grid is exported once from the source
of today. `gate_study.py --freeze-before` keeps those verdicts, the verdicts
of the floor grid and of the eight earlier holdouts as committed, and the
times of the cost grid as measured on the source of today.

## Acceptance rules

`gate_study.py --check` implements them on the exported grids. "Inferior"
is the verdict of `floor_check.py`, at the floor of 1E-12.

| Id | Rule |
| --- | --- |
| G1 | Every `fs` point is within **1E-13** of the reference and is not inferior to Excel |
| G2 | No `pr` observation changes |
| G2b | No `ht` point is inferior to Excel; an `ht` observation that changes is within 1E-13 of its reference or no less accurate than before |
| G3 | Every row holds an observation and no library value is an error |
| G4 | In the floor grid of #493 and in the holdouts of #175 (two), #498, #501, #496, #504, #365 and #495, every observation that changes is within **1E-13** of its reference, and no point is newly inferior to Excel |
| G5 | On the cost grid, every row the rule sends to the route in one Double is within **twice** its time before the pair rules, and every row it sends to the pair route is within **1.5 times** its time before this rule |

Also required in the same wave: the full Excel regression, the strict
accuracy gate with no contract loosened, the floor check, the study export
`prc_cost` and the whole evidence suite, run before the wave is dispatched.

## Predictions

1. G1 to G5 hold.
2. The worst `fs` error is below 7E-14.
3. Every `ht` point is within 1E-13 after the rule.
4. The rows of the cost grid the rule sends to the route in one Double are
   within 1.3 times their time before the pair rules; those it sends to the
   pair route within 1.2 times their time today.
5. Outside the nine functions and the Hypergeometric tails no observation of
   any exported grid changes; among them only rows the rule sends to the
   route in one Double.
6. The regression keeps every assertion: none of the nine functions has an
   assertion tighter than 1E-13 other than exact zeros at the support
   edges, which the rule does not reach.

## Rejection policy

A failure of G1 to G5, of the regression, of the gate or of the floor check
rejects the rule. The thresholds are not retuned and the result is recorded.

## What this does not address

- The Student t tail beyond 16 (#365) and the incomplete beta from
  `A + B` = 1E5 (#495): their routes are not changed here.
- A faster pair arithmetic.
- The LogPMF and log-density functions, which do not take the pair routes.
